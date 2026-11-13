"""Builds model/Asset_Management_MI_Controls.xlsx with live Excel formulas.

Inputs (blue font): Inputs, Fee Schedules, Returns, Clients (A-H), Flows, Onboarding (A-I), CRM Extract,
Billing Extract, Role Matrix, Entitlements (A-G) and Expenses (A-K). Everything else is a formula.
Run from tools/:  ../.venv/bin/python build_workbook.py
"""
from pathlib import Path
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as L
from openpyxl.formatting.rule import CellIsRule
from openpyxl.chart import BarChart, Reference

from assumptions import (COMPANY, AS_OF, MONTHS, QUARTERS, LINES, INPUTS, FEE_SCHEDULES, STRATEGIES, RETURNS,
                         STAGES, AUTOMATION, SYSTEMS, ROLES, LEVEL_NAMES, EXPENSES, clients, flows, crm, billing,
                         onboarding, grants)

OUT = Path(__file__).resolve().parents[1] / "model" / "Asset_Management_MI_Controls.xlsx"
NAVY = "1F3864"
HDR, HDR_FILL = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=NAVY)
INPUT, BOLD = Font(color="0000FF"), Font(bold=True)
TITLE = Font(bold=True, size=14, color=NAVY)
M1 = '#,##0.0;(#,##0.0);"-"'     # $M or $000s with one decimal
M0 = '#,##0;(#,##0);"-"'
PCT = '0.0%;(0.0%);"0.0%"'
DATE = "yyyy-mm-dd"
RED, AMBER, GREEN = (PatternFill("solid", fgColor=c) for c in ("F8CBAD", "FFE699", "C6EFCE"))

CL, FL, ONB, CRM, BIL, GR = clients(), flows(), onboarding(), crm(), billing(), grants()
R1 = 4
NC = R1 + len(CL) - 1


def title(ws, text, sub):
    ws["A1"], ws["A2"] = text, sub
    ws["A1"].font, ws["A2"].font = TITLE, Font(italic=True, color="666666")


def header(ws, row, labels, start=1):
    for i, t in enumerate(labels, start=start):
        c = ws.cell(row, i, t)
        c.font, c.fill = HDR, HDR_FILL
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 32


def put(ws, r, c, v, fmt=None, font=None):
    cell = ws.cell(r, c, v)
    if fmt:
        cell.number_format = fmt
    if font:
        cell.font = font
    return cell


def widths(ws, w):
    for i, x in enumerate(w, 1):
        ws.column_dimensions[L(i)].width = x


def flag(ws, ref, words):
    for word, fill in words:
        ws.conditional_formatting.add(ref, CellIsRule(operator="equal", formula=[f'"{word}"'], fill=fill))


def col(sheet, c, r1, r2):
    return f"'{sheet}'!${c}${r1}:${c}${r2}"


wb = Workbook()
cover = wb.active
cover.title = "Cover"
names = ["Dashboard", "Business MI", "Inputs", "Fee Schedules", "Returns", "Clients", "Flows", "AUM",
         "Onboarding", "CRM Extract", "Billing Extract", "Metadata Recon", "Role Matrix", "Entitlements",
         "Expenses", "Checks"]
WS = {n: wb.create_sheet(n) for n in names}


def name(n, ref):
    wb.defined_names[n] = DefinedName(n, attr_text=ref)


# ============================================================ Inputs
inp = WS["Inputs"]
title(inp, "Inputs", "Reporting date and thresholds (named ranges). Blue = input.")
header(inp, 3, ["Name", "Value", "Description"])
desc = {"AsOf": "Reporting date", "OnboardTarget": "Target days from mandate signed to funded",
        "DormantDays": "Access unused for longer than this is dormant", "ExpenseTolerance": "Expense variance flag (+/-)",
        "MarketShock": "Market move for the revenue sensitivity", "FYMonthsClosed": "Months closed in FY2026 (expenses)"}
for k, (n, v) in enumerate([("AsOf", AS_OF)] + list(INPUTS.items())):
    r = R1 + k
    put(inp, r, 1, n), put(inp, r, 3, desc[n])
    put(inp, r, 2, v, DATE if n == "AsOf" else (PCT if isinstance(v, float) else None), INPUT)
    name(n, f"Inputs!$B${r}")
m0 = R1 + 8
put(inp, m0 - 1, 1, "Months (trailing 12)", font=BOLD)
for k, m in enumerate(MONTHS):
    put(inp, m0 + k, 1, m)
name("MonthList", f"Inputs!$A${m0}:$A${m0 + 11}")
s0 = m0 + 14
put(inp, s0 - 1, 1, "Onboarding automation scenario", font=BOLD)
header(inp, s0, ["Stage", "Reduction in days", "Change proposed"])
change = {"Legal docs (IMA)": "Standard IMA templates and e-signature", "Custody account": "Digital account opening with custodians",
          "KYC / AML": "Pre-populated KYC from the CRM record", "Systems & entitlements": "Automated system set-up and role-based entitlements",
          "Funding": "No change"}
for k, s in enumerate(STAGES):
    put(inp, s0 + 1 + k, 1, s), put(inp, s0 + 1 + k, 2, AUTOMATION[s], PCT, INPUT), put(inp, s0 + 1 + k, 3, change[s])
name("StageList", f"Inputs!$A${s0 + 1}:$A${s0 + 5}")
name("AutoReduction", f"Inputs!$B${s0 + 1}:$B${s0 + 5}")
put(inp, s0 + 8, 1, "Access levels", font=BOLD)
for k, lv in enumerate(LEVEL_NAMES):
    put(inp, s0 + 9 + k, 1, lv)
name("LevelList", f"Inputs!$A${s0 + 9}:$A${s0 + 11}")
widths(inp, [26, 16, 60])

# ============================================================ Fee Schedules / Returns
fs = WS["Fee Schedules"]
title(fs, "Fee Schedules", "Tiered annual management fees: AUM up to Breakpoint 1 at Tier 1 bps, up to Breakpoint 2 at Tier 2, above at Tier 3. AUM in $M.")
header(fs, 3, ["Schedule", "Breakpoint 1 ($M)", "Breakpoint 2 ($M)", "Tier 1 (bps)", "Tier 2 (bps)", "Tier 3 (bps)"])
for k, s in enumerate(FEE_SCHEDULES):
    for c, v in enumerate(s, 1):
        put(fs, R1 + k, c, v, M0 if c in (2, 3) else None, INPUT)
FN = R1 + len(FEE_SCHEDULES) - 1
widths(fs, [12, 14, 14, 11, 11, 11])

rt = WS["Returns"]
title(rt, "Returns", "Monthly market returns (%) by strategy.")
header(rt, 3, ["Strategy"] + MONTHS)
for k, s in enumerate(STRATEGIES):
    put(rt, R1 + k, 1, s)
    for m, v in enumerate(RETURNS[s]):
        put(rt, R1 + k, 2 + m, v, "0.0", INPUT)
widths(rt, [18] + [8] * 12)

# ============================================================ Clients / Flows
cs = WS["Clients"]
title(cs, "Clients", "Client and mandate master (contract / IMA record). Columns A-H are inputs; I-N look up the contracted fee schedule.")
header(cs, 3, ["Client ID", "Client", "Business line", "Client type", "Strategy", "Fee schedule (contract)",
               "AUM Sep-25 ($M)", "Termination month", "Termination month #", "Breakpoint 1", "Breakpoint 2",
               "Tier 1 bps", "Tier 2 bps", "Tier 3 bps"])
FSC = lambda c: col("Fee Schedules", c, R1, FN)
for k, c in enumerate(CL):
    r = R1 + k
    for j, v in enumerate([c["id"], c["name"], c["line"], c["type"], c["strategy"], c["schedule"], c["aum"], c["term"]], 1):
        put(cs, r, j, v, M0 if j == 7 else None, INPUT)
    put(cs, r, 9, f"=IFERROR(MATCH(H{r},MonthList,0),0)")
    for j, src in enumerate("BCDEF"):
        put(cs, r, 10 + j, f"=INDEX({FSC(src)},MATCH(F{r},{FSC('A')},0))", M0 if j < 2 else None)
widths(cs, [8, 34, 22, 17, 16, 12, 11, 11, 11, 10, 10, 8, 8, 8])
cs.freeze_panes = "C4"

fw = WS["Flows"]
title(fw, "Flows", "Monthly net client flows ($M): contributions positive, withdrawals negative. Termination redemptions are calculated on the AUM sheet.")
header(fw, 3, ["Client ID"] + MONTHS)
for k, c in enumerate(CL):
    put(fw, R1 + k, 1, c["id"], None, INPUT)
    for m, v in enumerate(FL[c["id"]]):
        put(fw, R1 + k, 2 + m, v, M1, INPUT)
widths(fw, [9] + [9] * 12)
fw.freeze_panes = "B4"

# ============================================================ AUM roll-forward and revenue
au = WS["AUM"]
title(au, "AUM", "Roll-forward by client and month: ending AUM = prior AUM + market + net flows ($M). "
      "Revenue = tiered annual fee on average monthly AUM / 12 ($000s).")
END = lambda m: L(3 + m)           # D..O
MKT = lambda m: L(16 + m)          # Q..AB
FLW = lambda m: L(29 + m)          # AD..AO
REV = lambda m: L(42 + m)          # AQ..BB
put(au, 2, 4, "Ending AUM ($M)", font=BOLD), put(au, 2, 17, "Market impact ($M)", font=BOLD)
put(au, 2, 30, "Net flows ($M)", font=BOLD), put(au, 2, 43, "Fee revenue ($000s)", font=BOLD)
header(au, 3, ["Client ID", "Business line", "AUM Sep-25"] + MONTHS)
header(au, 3, MONTHS, start=17)
header(au, 3, MONTHS, start=30)
header(au, 3, MONTHS, start=43)
SUMMARY = ["Revenue, 12m", "Net flows", "Inflows", "Outflows", "Market impact", "Average AUM",
           "Run-rate fee (Sep-26 AUM)", "Run-rate fee, markets up", "Run-rate fee, markets down",
           "New mandate funding", "Lost mandate AUM"]
header(au, 3, SUMMARY, start=56)        # BD..BN


def fee(aum_expr, r, sheet="Clients"):
    s = f"{sheet}!"
    return (f"({s}L{r}*MIN({aum_expr},{s}J{r})+{s}M{r}*MAX(0,MIN({aum_expr},{s}K{r})-{s}J{r})"
            f"+{s}N{r}*MAX(0,{aum_expr}-{s}K{r}))/10")


for k in range(len(CL)):
    r = R1 + k
    put(au, r, 1, f"=Clients!A{r}"), put(au, r, 2, f"=Clients!C{r}"), put(au, r, 3, f"=Clients!G{r}", M1)
    for m in range(1, 13):
        prev = f"C{r}" if m == 1 else f"{END(m - 1)}{r}"
        ret = f"(INDEX(Returns!${L(1 + m)}${R1}:${L(1 + m)}${R1 + 3},MATCH(Clients!E{r},Returns!$A${R1}:$A${R1 + 3},0))/100)"
        put(au, r, 16 + m, f"={prev}*{ret}", M1)
        put(au, r, 29 + m, f"=IF(Clients!I{r}={m},-({prev}*(1+{ret})),Flows!{L(1 + m)}{r})", M1)
        put(au, r, 3 + m, f"={prev}+{MKT(m)}{r}+{FLW(m)}{r}", M1)
        avg = f"(({prev}+{END(m)}{r})/2)"
        put(au, r, 42 + m, f"={fee(avg, r)}/12", M1)
    f = {
        56: f"=SUM(AQ{r}:BB{r})", 57: f"=SUM(AD{r}:AO{r})", 58: f'=SUMIF(AD{r}:AO{r},">0")',
        59: f'=SUMIF(AD{r}:AO{r},"<0")', 60: f"=SUM(Q{r}:AB{r})", 61: f"=(C{r}+SUM(D{r}:O{r}))/13",
        62: f"={fee(f'O{r}', r)}", 63: f"={fee(f'(O{r}*(1+MarketShock))', r)}", 64: f"={fee(f'(O{r}*(1-MarketShock))', r)}",
        65: f"=(C{r}=0)*SUMPRODUCT((C{r}:N{r}=0)*(AD{r}:AO{r}>0)*AD{r}:AO{r})",
        66: f"=IF(Clients!I{r}>0,-INDEX(AD{r}:AO{r},Clients!I{r}),0)",
    }
    for c, v in f.items():
        put(au, r, c, v, M1)
widths(au, [8, 22, 9] + [8] * 52 + [10] * 11)
au.freeze_panes = "D4"
AUC = lambda c: col("AUM", c, R1, NC)

# ============================================================ Business MI
mi = WS["Business MI"]
title(mi, "Business MI", "AUM, flows, revenue and yield by business line (trailing 12 months to Sep-26). AUM and flows $M; revenue $000s.")
header(mi, 3, ["Business line", "AUM Sep-25", "Inflows", "Outflows", "Net flows", "Market impact", "AUM Sep-26",
               "Organic growth", "AUM growth", "Fee revenue (12m)", "Average AUM", "Revenue yield (bps)",
               "Run-rate revenue", "New mandates", "New mandate AUM", "Mandates lost", "Lost AUM", "Active clients",
               "Roll-forward check"])
for k, ln in enumerate(LINES + ["Total"]):
    r = R1 + k
    put(mi, r, 1, ln, font=BOLD if ln == "Total" else None)
    if ln == "Total":
        for c in range(2, 8):
            put(mi, r, c, f"=SUM({L(c)}{R1}:{L(c)}{r - 1})", M1, BOLD)
        for c in (10, 11, 13, 14, 15, 16, 17, 18):
            put(mi, r, c, f"=SUM({L(c)}{R1}:{L(c)}{r - 1})", M1 if c not in (14, 16, 18) else None, BOLD)
    else:
        sumif = lambda c: f"=SUMIF({AUC('B')},$A{r},{AUC(c)})"
        put(mi, r, 2, sumif("C"), M1), put(mi, r, 3, sumif("BF"), M1), put(mi, r, 4, sumif("BG"), M1)
        put(mi, r, 6, sumif("BH"), M1), put(mi, r, 7, sumif("O"), M1)
        put(mi, r, 10, sumif("BD"), M1), put(mi, r, 11, sumif("BI"), M1), put(mi, r, 13, sumif("BJ"), M1)
        put(mi, r, 14, f'=COUNTIFS({col("Clients", "C", R1, NC)},$A{r},{col("Clients", "G", R1, NC)},0)')
        put(mi, r, 15, sumif("BM"), M1)
        put(mi, r, 16, f'=COUNTIFS({col("Clients", "C", R1, NC)},$A{r},{col("Clients", "I", R1, NC)},">0")')
        put(mi, r, 17, sumif("BN"), M1)
        put(mi, r, 18, f'=COUNTIFS({AUC("B")},$A{r},{AUC("O")},">0.0001")')
        put(mi, r, 5, f"=C{r}+D{r}", M1)
    put(mi, r, 8, f"=E{r}/B{r}", PCT), put(mi, r, 9, f"=G{r}/B{r}-1", PCT)
    put(mi, r, 12, f"=J{r}*10/K{r}", "0.0"), put(mi, r, 19, f"=ROUND(B{r}+E{r}+F{r}-G{r},6)", "0.000000")
TOT = R1 + 3
q0 = TOT + 3
put(mi, q0 - 1, 1, "Quarterly trend", font=BOLD)
header(mi, q0, ["Quarter"] + [f"AUM: {ln}" for ln in LINES] + ["AUM: Total", "Net flows", "Market impact",
                                                                   "Fee revenue", "Revenue vs prior quarter"])
for k, (q, a, b) in enumerate(QUARTERS):
    r = q0 + 1 + k
    put(mi, r, 1, q)
    for j, ln in enumerate(LINES):
        put(mi, r, 2 + j, f'=SUMIF({AUC("B")},"{ln}",{AUC(END(b))})', M1)
    put(mi, r, 5, f"=SUM(B{r}:D{r})", M1)
    put(mi, r, 6, f"=SUM(AUM!${FLW(a + 1)}${R1}:${FLW(b)}${NC})", M1)
    put(mi, r, 7, f"=SUM(AUM!${MKT(a + 1)}${R1}:${MKT(b)}${NC})", M1)
    put(mi, r, 8, f"=SUM(AUM!${REV(a + 1)}${R1}:${REV(b)}${NC})", M1)
    put(mi, r, 9, "" if k == 0 else f"=H{r}/H{r - 1}-1", PCT)
QR = q0 + 1
t0 = q0 + 7
put(mi, t0 - 1, 1, "Revenue by client type", font=BOLD)
header(mi, t0, ["Client type", "Fee revenue (12m)", "Share"])
TYPES = sorted({c["type"] for c in CL})
for k, t in enumerate(TYPES):
    r = t0 + 1 + k
    put(mi, r, 1, t)
    put(mi, r, 2, f'=SUMIF({col("Clients", "D", R1, NC)},A{r},{AUC("BD")})', M1)
    put(mi, r, 3, f"=B{r}/$J${TOT}", PCT)
TN = t0 + len(TYPES)
x0 = TN + 3
put(mi, x0 - 1, 1, "Revenue concentration and sensitivity", font=BOLD)
extra = [
    ("Top-10 client share of revenue", f"=SUMPRODUCT(LARGE({AUC('BD')},{{1,2,3,4,5,6,7,8,9,10}}))/SUM({AUC('BD')})", PCT),
    ("Run-rate revenue at Sep-26 AUM ($000s)", f"=SUM({AUC('BJ')})", M1),
    ("Run-rate revenue if markets rise ($000s)", f"=SUM({AUC('BK')})", M1),
    ("Run-rate revenue if markets fall ($000s)", f"=SUM({AUC('BL')})", M1),
    ("Revenue change if markets fall ($000s)", f"=B{x0 + 3}-B{x0 + 1}", M1),
]
for k, (lab, f, fmt) in enumerate(extra):
    put(mi, x0 + k, 1, lab), put(mi, x0 + k, 2, f, fmt, BOLD)
widths(mi, [36, 12, 11, 11, 11, 11, 12, 10, 10, 12, 12, 10, 12, 9, 11, 9, 11, 9, 10])
MI_X = x0

# ============================================================ Onboarding
ob = WS["Onboarding"]
title(ob, "Onboarding", "Portfolio onboarding: completion date of each sequential stage (inputs A-I). Days per stage, cycle time, "
      "bottleneck and an automation scenario are calculated.")
SD = [L(10 + k) for k in range(5)]   # J..N stage days
header(ob, 3, ["Case ID", "Portfolio", "Business line", "Mandate signed"] + [f"{s} complete" for s in STAGES]
       + [f"{s} (days)" for s in STAGES] + ["Funded?", "Cycle (days)", "Within target?", "Current stage", "Age (days)",
                                             "Projected cycle after automation", "Projected within target?"])
ON = R1 + len(ONB) - 1
for k, o in enumerate(ONB):
    r = R1 + k
    for j, v in enumerate([o["id"], o["portfolio"], o["line"], o["signed"]] + o["stages"], 1):
        put(ob, r, j, v, DATE if j >= 4 else None, INPUT)
    for j in range(5):
        cur, prv = L(5 + j), L(4 + j)
        put(ob, r, 10 + j, f'=IF({cur}{r}="","",{cur}{r}-{prv}{r})')
    put(ob, r, 15, f'=IF(I{r}<>"","Yes","No")')
    put(ob, r, 16, f'=IF(O{r}="Yes",I{r}-D{r},"")')
    put(ob, r, 17, f'=IF(O{r}="Yes",IF(P{r}<=OnboardTarget,"Yes","No"),"")')
    nest = '"Funded"'
    for j in range(4, -1, -1):
        nest = f'IF({L(5 + j)}{r}="",INDEX(StageList,{j + 1}),{nest})'
    put(ob, r, 18, f"={nest}")
    put(ob, r, 19, f"=AsOf-D{r}")
    proj = "+".join(f"{SD[j]}{r}*(1-INDEX(AutoReduction,{j + 1}))" for j in range(5))
    put(ob, r, 20, f'=IF(O{r}="Yes",{proj},"")', "0.0")
    put(ob, r, 21, f'=IF(O{r}="Yes",IF(T{r}<=OnboardTarget,"Yes","No"),"")')
flag(ob, f"Q{R1}:Q{ON}", [("No", RED)])
flag(ob, f"U{R1}:U{ON}", [("No", RED)])
# stage summary
put(ob, 3, 23, "Stage", font=HDR).fill = HDR_FILL
header(ob, 3, ["Stage", "Average days", "Share of cycle", "Automation reduction", "Projected days"], start=23)
for j, s in enumerate(STAGES):
    r = R1 + j
    put(ob, r, 23, s)
    put(ob, r, 24, f"=AVERAGE({SD[j]}{R1}:{SD[j]}{ON})", "0.0")
    put(ob, r, 25, f"=X{r}/SUM($X${R1}:$X${R1 + 4})", PCT)
    put(ob, r, 26, f"=INDEX(AutoReduction,{j + 1})", PCT)
    put(ob, r, 27, f"=X{r}*(1-Z{r})", "0.0")
put(ob, R1 + 5, 23, "Total", font=BOLD)
put(ob, R1 + 5, 24, f"=SUM(X{R1}:X{R1 + 4})", "0.0", BOLD)
put(ob, R1 + 5, 27, f"=SUM(AA{R1}:AA{R1 + 4})", "0.0", BOLD)
k0 = R1 + 8
OBK = [
    ("Cases", f"=COUNTA(A{R1}:A{ON})", None),
    ("Funded", f'=COUNTIF(O{R1}:O{ON},"Yes")', None),
    ("In progress", f'=COUNTIF(O{R1}:O{ON},"No")', None),
    ("Average cycle, funded cases (days)", f"=AVERAGE(P{R1}:P{ON})", "0.0"),
    ("Funded within target", f'=COUNTIF(Q{R1}:Q{ON},"Yes")/X{k0 + 1}', PCT),
    ("Bottleneck stage", f"=INDEX(W{R1}:W{R1 + 4},MATCH(MAX(X{R1}:X{R1 + 4}),X{R1}:X{R1 + 4},0))", None),
    ("Bottleneck share of cycle", f"=MAX(Y{R1}:Y{R1 + 4})", PCT),
    ("Projected average cycle after automation (days)", f"=AA{R1 + 5}", "0.0"),
    ("Days saved per onboarding", f"=X{R1 + 5}-AA{R1 + 5}", "0.0"),
    ("Projected within target", f'=COUNTIF(U{R1}:U{ON},"Yes")/X{k0 + 1}', PCT),
    ("Oldest open case (days)", f'=SUMPRODUCT(MAX((O{R1}:O{ON}="No")*S{R1}:S{ON}))', None),
] + [(f"Average cycle: {ln}", f'=AVERAGEIFS(P{R1}:P{ON},C{R1}:C{ON},"{ln}",O{R1}:O{ON},"Yes")', "0.0") for ln in LINES]
for k, (lab, f, fmt) in enumerate(OBK):
    put(ob, k0 + k, 23, lab), put(ob, k0 + k, 24, f, fmt, BOLD)
OB_ROW = {lab: k0 + k for k, (lab, _, _) in enumerate(OBK)}
widths(ob, [8, 20, 22, 11] + [11] * 5 + [9] * 5 + [8, 8, 9, 20, 8, 11, 11, 2, 44, 12, 10, 11, 10])
ob.freeze_panes = "C4"

# ============================================================ CRM / Billing extracts and reconciliation
cr = WS["CRM Extract"]
title(cr, "CRM Extract", "Client records as held in the CRM / pipeline system (input).")
header(cr, 3, ["Client ID", "Business line", "Status"])
for k, x in enumerate(CRM):
    for j, v in enumerate([x["id"], x["line"], x["status"]], 1):
        put(cr, R1 + k, j, v, None, INPUT)
CRN = R1 + len(CRM) - 1
widths(cr, [10, 24, 12])
bl = WS["Billing Extract"]
title(bl, "Billing Extract", "Client records as held in the billing / profitability system (input).")
header(bl, 3, ["Client ID", "Fee schedule", "Status"])
for k, x in enumerate(BIL):
    for j, v in enumerate([x["id"], x["schedule"], x["status"]], 1):
        put(bl, R1 + k, j, v, None, INPUT)
BLN = R1 + len(BIL) - 1
widths(bl, [10, 12, 12])

rc = WS["Metadata Recon"]
title(rc, "Metadata Recon", "Contract record (Clients) vs CRM vs billing. Fee impact = contracted fee minus billed fee on Sep-26 AUM "
      "($000s a year); positive = under-billed, negative = over-billed.")
header(rc, 3, ["Client ID", "Contract business line", "Contract fee schedule", "Expected status", "CRM business line",
               "CRM line check", "CRM status", "CRM status check", "In billing?", "Billing fee schedule",
               "Fee schedule check", "Billing status", "Billing status check", "Exceptions", "Contracted fee (annual)",
               "Billed fee (annual)", "Fee impact"])
CRC = lambda c: col("CRM Extract", c, R1, CRN)
BLC = lambda c: col("Billing Extract", c, R1, BLN)
for k in range(len(CL)):
    r = R1 + k
    bsched = lambda c: f"INDEX({FSC(c)},MATCH(J{r},{FSC('A')},0))"
    bfee = (f"({bsched('D')}*MIN(AUM!O{r},{bsched('B')})+{bsched('E')}*MAX(0,MIN(AUM!O{r},{bsched('C')})-{bsched('B')})"
            f"+{bsched('F')}*MAX(0,AUM!O{r}-{bsched('C')}))/10")
    f = {
        1: f"=Clients!A{r}", 2: f"=Clients!C{r}", 3: f"=Clients!F{r}",
        4: f'=IF(Clients!H{r}<>"","Terminated","Active")',
        5: f'=IFERROR(INDEX({CRC("B")},MATCH(A{r},{CRC("A")},0)),"Missing")',
        6: f'=IF(E{r}=B{r},"Match","Mismatch")',
        7: f'=IFERROR(INDEX({CRC("C")},MATCH(A{r},{CRC("A")},0)),"Missing")',
        8: f'=IF(G{r}=D{r},"Match","Mismatch")',
        9: f'=IF(ISNUMBER(MATCH(A{r},{BLC("A")},0)),"Yes","No")',
        10: f'=IF(I{r}="Yes",INDEX({BLC("B")},MATCH(A{r},{BLC("A")},0)),"")',
        11: f'=IF(I{r}="No","Missing",IF(J{r}=C{r},"Match","Mismatch"))',
        12: f'=IF(I{r}="Yes",INDEX({BLC("C")},MATCH(A{r},{BLC("A")},0)),"")',
        13: f'=IF(I{r}="No","Missing",IF(L{r}=D{r},"Match","Mismatch"))',
        14: f'=(F{r}<>"Match")+(H{r}<>"Match")+(I{r}="No")+AND(I{r}="Yes",K{r}<>"Match")+AND(I{r}="Yes",M{r}<>"Match")',
        15: f"=AUM!BJ{r}",
        16: f'=IF(I{r}="No",0,{bfee})',
        17: f"=O{r}-P{r}",
    }
    for c, v in f.items():
        put(rc, r, c, v, M1 if c >= 15 else None)
flag(rc, f"F{R1}:M{NC}", [("Mismatch", RED), ("Missing", RED), ("No", RED)])
rc.conditional_formatting.add(f"N{R1}:N{NC}", CellIsRule(operator="greaterThan", formula=["0"], fill=RED))
RCS = NC + 2
RCK = [
    ("Clients with exceptions", f"=COUNTIF(N{R1}:N{NC},\">0\")", None),
    ("Total exceptions", f"=SUM(N{R1}:N{NC})", None),
    ("Client metadata integrity rate", f"=COUNTIF(N{R1}:N{NC},0)/COUNTA(A{R1}:A{NC})", PCT),
    ("Annual revenue under-billed ($000s)", f'=SUMIF(Q{R1}:Q{NC},">0.0001")', M1),
    ("Annual revenue over-billed ($000s)", f'=-SUMIF(Q{R1}:Q{NC},"<-0.0001")', M1),
]
for k, (lab, f, fmt) in enumerate(RCK):
    put(rc, RCS + k, 1, lab, font=BOLD), put(rc, RCS + k, 5, f, fmt, BOLD)
widths(rc, [9, 22, 11, 11, 22, 10, 11, 10, 8, 11, 10, 11, 10, 9, 11, 11, 10])
rc.freeze_panes = "B4"

# ============================================================ Role matrix and entitlements
rm = WS["Role Matrix"]
title(rm, "Role Matrix", "Maximum access each role should have to each system (input).")
header(rm, 3, ["Role"] + SYSTEMS)
for k, (role, lv) in enumerate(ROLES.items()):
    put(rm, R1 + k, 1, role)
    for j, v in enumerate(lv):
        put(rm, R1 + k, 2 + j, LEVEL_NAMES[v], None, INPUT)
RMN = R1 + len(ROLES) - 1
widths(rm, [20, 24, 18, 14, 14])

en = WS["Entitlements"]
title(en, "Entitlements", "Quarterly entitlement review: every system grant (inputs A-G) tested against the role matrix, last use, "
      "leaver status and segregation of duties (trading write + billing write).")
header(en, 3, ["Grant ID", "User", "Role", "Employment status", "System", "Access granted", "Last used", "Allowed for role",
               "Excess access?", "Days since use", "Dormant?", "Leaver?", "SoD conflict?", "Exception?", "Recommended action"])
EN = R1 + len(GR) - 1
B_, E_, F_ = (f"$B${R1}:$B${EN}", f"$E${R1}:$E${EN}", f"$F${R1}:$F${EN}")
for k, g in enumerate(GR):
    r = R1 + k
    for j, v in enumerate([f"G{k + 1:02d}", g["user"], g["role"], g["status"], g["system"], g["level"], g["last_login"]], 1):
        put(en, r, j, v, DATE if j == 7 else None, INPUT)
    f = {
        8: f"=INDEX(\'Role Matrix\'!$B${R1}:${L(1 + len(SYSTEMS))}${RMN},MATCH(C{r},\'Role Matrix\'!$A${R1}:$A${RMN},0),"
           f"MATCH(E{r},\'Role Matrix\'!$B$3:${L(1 + len(SYSTEMS))}$3,0))",
        9: f'=IF(MATCH(F{r},LevelList,0)>MATCH(H{r},LevelList,0),"Yes","No")',
        10: f"=AsOf-G{r}",
        11: f'=IF(J{r}>DormantDays,"Yes","No")',
        12: f'=IF(D{r}="Leaver","Yes","No")',
        13: (f'=IF(AND(OR(E{r}="{SYSTEMS[0]}",E{r}="{SYSTEMS[2]}"),COUNTIFS({B_},B{r},{E_},"{SYSTEMS[0]}",{F_},"Write")>0,'
             f'COUNTIFS({B_},B{r},{E_},"{SYSTEMS[2]}",{F_},"Write")>0),"Yes","No")'),
        14: f'=IF(OR(I{r}="Yes",K{r}="Yes",L{r}="Yes",M{r}="Yes"),"Yes","No")',
        15: f'=IF(L{r}="Yes","Remove (leaver)",IF(M{r}="Yes","Separate duties",IF(I{r}="Yes","Reduce to "&H{r},IF(K{r}="Yes","Revoke (dormant)",""))))',
    }
    for c, v in f.items():
        put(en, r, c, v)
flag(en, f"I{R1}:N{EN}", [("Yes", RED)])
ES = EN + 2
N_ = f"N{R1}:N{EN}"
ENK = [
    ("Grants reviewed", f"=COUNTA(A{R1}:A{EN})"),
    ("Entitlement exceptions", f'=COUNTIF({N_},"Yes")'),
    ("Excess access", f'=COUNTIF(I{R1}:I{EN},"Yes")'),
    ("Dormant access", f'=COUNTIF(K{R1}:K{EN},"Yes")'),
    ("Leaver access", f'=COUNTIF(L{R1}:L{EN},"Yes")'),
    ("Users with SoD conflict", f'=SUMPRODUCT((M{R1}:M{EN}="Yes")/COUNTIFS({B_},B{R1}:B{EN},$M${R1}:$M${EN},M{R1}:M{EN}))'),
    ("Users affected", f'=SUMPRODUCT(({N_}="Yes")/COUNTIFS({B_},B{R1}:B{EN},$N${R1}:$N${EN},{N_}))'),
]
for k, (lab, f) in enumerate(ENK):
    put(en, ES + k, 1, lab, font=BOLD), put(en, ES + k, 5, f, "0", BOLD)
widths(en, [8, 7, 18, 11, 26, 9, 11, 10, 8, 8, 8, 8, 8, 9, 18])
en.freeze_panes = "C4"

# ============================================================ Expenses
ex = WS["Expenses"]
title(ex, "Expenses", "FY2026 non-compensation expense governance ($000s): budget vs actual and full-year forecast "
      "(YTD + last-3-month run rate).")
EM = ["Jan-26", "Feb-26", "Mar-26", "Apr-26", "May-26", "Jun-26", "Jul-26", "Aug-26", "Sep-26"]
header(ex, 3, ["Category", "FY budget"] + EM + ["YTD actual", "YTD budget", "Variance", "Variance %", "Status",
                                                 "FY forecast", "Forecast vs budget"])
XN = R1 + len(EXPENSES) - 1
for k, (cat, bud, act) in enumerate(EXPENSES):
    r = R1 + k
    put(ex, r, 1, cat, None, INPUT), put(ex, r, 2, bud, M0, INPUT)
    for m, v in enumerate(act):
        put(ex, r, 3 + m, v, M0, INPUT)
    f = {12: f"=SUM(C{r}:K{r})", 13: f"=B{r}*FYMonthsClosed/12", 14: f"=L{r}-M{r}", 15: f"=N{r}/M{r}",
         16: f'=IF(O{r}>ExpenseTolerance,"Over",IF(O{r}<-ExpenseTolerance,"Under","On track"))',
         17: f"=L{r}+AVERAGE(I{r}:K{r})*(12-FYMonthsClosed)", 18: f"=Q{r}-B{r}"}
    for c, v in f.items():
        put(ex, r, c, v, PCT if c == 15 else (None if c == 16 else M1))
r = XN + 1
put(ex, r, 1, "Total", font=BOLD)
for c in [2] + list(range(3, 15)) + [17, 18]:
    put(ex, r, c, f"=SUM({L(c)}{R1}:{L(c)}{XN})", M1, BOLD)
put(ex, r, 15, f"=N{r}/M{r}", PCT, BOLD)
flag(ex, f"P{R1}:P{XN}", [("Over", RED), ("Under", AMBER), ("On track", GREEN)])
XT = r
widths(ex, [30, 9] + [7] * 9 + [10, 10, 9, 9, 9, 10, 11])

# ============================================================ Dashboard
da = WS["Dashboard"]
title(da, f"{COMPANY}: Business Unit Dashboard", "Trailing 12 months to the reporting date. AUM and flows $M; revenue and expenses $000s.")
header(da, 4, ["KPI", "Value"])
MIC = lambda c, r=TOT: f"='Business MI'!{c}{r}"
KPI = [
    ("AUM, Sep-26 ($M)", MIC("G"), M1), ("AUM, Sep-25 ($M)", MIC("B"), M1), ("AUM growth, 12 months", MIC("I"), PCT),
    ("Net flows, 12 months ($M)", MIC("E"), M1), ("Organic growth rate", MIC("H"), PCT),
    ("Market impact, 12 months ($M)", MIC("F"), M1), ("New mandates funded", MIC("N"), "0"),
    ("New mandate AUM ($M)", MIC("O"), M1), ("Mandates lost", MIC("P"), "0"), ("Lost mandate AUM ($M)", MIC("Q"), M1),
    ("Fee revenue, 12 months ($000s)", MIC("J"), M1), ("Revenue yield (bps)", MIC("L"), "0.0"),
    ("Run-rate revenue at Sep-26 AUM ($000s)", f"='Business MI'!B{MI_X + 1}", M1),
    ("Revenue change if markets -10% ($000s)", f"='Business MI'!B{MI_X + 4}", M1),
    ("Q3-26 revenue vs Q2-26", f"='Business MI'!I{QR + 3}", PCT),
    ("Top-10 client share of revenue", f"='Business MI'!B{MI_X}", PCT),
    ("Onboarding cases funded", f"=Onboarding!X{OB_ROW['Funded']}", "0"),
    ("Average onboarding cycle (days)", f"=Onboarding!X{OB_ROW['Average cycle, funded cases (days)']}", "0.0"),
    ("Funded within 45-day target", f"=Onboarding!X{OB_ROW['Funded within target']}", PCT),
    ("Projected cycle after automation (days)", f"=Onboarding!X{OB_ROW['Projected average cycle after automation (days)']}", "0.0"),
    ("Clients with metadata exceptions", f"='Metadata Recon'!E{RCS}", "0"),
    ("Client metadata integrity rate", f"='Metadata Recon'!E{RCS + 2}", PCT),
    ("Annual revenue under-billed ($000s)", f"='Metadata Recon'!E{RCS + 3}", M1),
    ("Annual revenue over-billed ($000s)", f"='Metadata Recon'!E{RCS + 4}", M1),
    ("Entitlement exceptions", f"=Entitlements!E{ES + 1}", "0"),
    ("Expense variance YTD ($000s)", f"=Expenses!N{XT}", M1),
    ("Full-year expense forecast vs budget ($000s)", f"=Expenses!R{XT}", M1),
]
for k, (lab, f, fmt) in enumerate(KPI):
    put(da, 5 + k, 1, lab), put(da, 5 + k, 2, f, fmt, BOLD)
CK = 5 + len(KPI) + 1


def chart(kind, title_, data_ref, cats_ref, anchor, stacked=False, titles=False):
    ch = BarChart()
    ch.type = kind
    ch.title, ch.height, ch.width = title_, 7.5, 14
    if stacked:
        ch.grouping, ch.overlap = "stacked", 100
    else:
        ch.legend = None
    ch.add_data(data_ref, titles_from_data=titles)
    ch.set_categories(cats_ref)
    if not stacked:
        ch.series[0].graphicalProperties.solidFill = NAVY
    da.add_chart(ch, anchor)


bm = WS["Business MI"]
chart("col", "AUM by business line ($M)", Reference(bm, min_col=2, max_col=4, min_row=q0, max_row=q0 + 4),
      Reference(bm, min_col=1, min_row=q0 + 1, max_row=q0 + 4), "D4", stacked=True, titles=True)
chart("col", "Fee revenue by quarter ($000s)", Reference(bm, min_col=8, min_row=q0 + 1, max_row=q0 + 4),
      Reference(bm, min_col=1, min_row=q0 + 1, max_row=q0 + 4), "L4")
chart("bar", "Onboarding: average days by stage", Reference(ob, min_col=24, min_row=R1, max_row=R1 + 4),
      Reference(ob, min_col=23, min_row=R1, max_row=R1 + 4), "D20")
widths(da, [44, 14])

# ============================================================ Checks
ck = WS["Checks"]
title(ck, "Checks", "Integrity checks. Every check must show PASS.")
header(ck, 3, ["#", "Check", "Result"])
CHECKS = [
    ("AUM roll-forward ties for every business line (begin + flows + market = end)",
     f"=SUMPRODUCT(ABS('Business MI'!S{R1}:S{TOT}))<0.001"),
    ("Business line AUM ties to the client total", f"=ABS('Business MI'!G{TOT}-SUM({AUC('O')}))<0.001"),
    ("Every client strategy has returns and every fee schedule exists",
     f"=SUMPRODUCT(--(COUNTIF(Returns!$A${R1}:$A${R1 + 3},{col('Clients', 'E', R1, NC)})=0))"
     f"+SUMPRODUCT(--(COUNTIF({FSC('A')},{col('Clients', 'F', R1, NC)})=0))=0"),
    ("Flows sheet covers every client in the same order",
     f"=SUMPRODUCT(--({col('Flows', 'A', R1, NC)}<>{col('Clients', 'A', R1, NC)}))=0"),
    ("Terminated mandates hold no AUM at Sep-26", f"=SUMPRODUCT(({col('Clients', 'I', R1, NC)}>0)*ABS({AUC('O')}))<0.001"),
    ("No client has negative AUM", f"=MIN(AUM!$D${R1}:$O${NC})>-0.001"),
    ("Quarterly revenue sums to 12-month revenue", f"=ABS(SUM('Business MI'!H{QR}:H{QR + 3})-'Business MI'!J{TOT})<0.001"),
    ("Revenue by client type sums to total revenue", f"=ABS(SUM('Business MI'!B{t0 + 1}:B{TN})-'Business MI'!J{TOT})<0.001"),
    ("Every CRM and billing record maps to a client",
     f"=SUMPRODUCT(--(COUNTIF({col('Clients', 'A', R1, NC)},{CRC('A')})=0))+SUMPRODUCT(--(COUNTIF({col('Clients', 'A', R1, NC)},{BLC('A')})=0))=0"),
    ("Onboarding stage dates are in sequence", f"=MIN(Onboarding!J{R1}:N{ON})>=0"),
    ("Every entitlement role and system is in the role matrix",
     f"=SUMPRODUCT(--(COUNTIF('Role Matrix'!$A${R1}:$A${RMN},Entitlements!C{R1}:C{EN})=0))"
     f"+SUMPRODUCT(--(COUNTIF('Role Matrix'!$B$3:${L(1 + len(SYSTEMS))}$3,Entitlements!E{R1}:E{EN})=0))=0"),
    ("Expense YTD ties to the monthly actuals", f"=ABS(Expenses!L{XT}-SUM(Expenses!C{R1}:K{XN}))<0.001"),
]
for k, (lab, f) in enumerate(CHECKS):
    r = R1 + k
    put(ck, r, 1, k + 1), put(ck, r, 2, lab), put(ck, r, 3, f'=IF({f[1:]},"PASS","FAIL")')
ra = R1 + len(CHECKS) + 1
put(ck, ra, 2, "Overall", font=BOLD)
put(ck, ra, 3, f'=IF(COUNTIF(C{R1}:C{ra - 2},"PASS")={len(CHECKS)},"ALL CHECKS PASS","CHECK FAILURES")', font=BOLD)
flag(ck, f"C{R1}:C{ra}", [("PASS", GREEN), ("ALL CHECKS PASS", GREEN), ("FAIL", RED)])
widths(ck, [5, 80, 18])
put(da, CK, 1, "Integrity checks", font=BOLD), put(da, CK, 2, f"=Checks!C{ra}", font=BOLD)

# ============================================================ Cover
title(cover, "Asset Management Business MI & Operating Controls",
      f"{COMPANY} (fictional): a multi-asset / OCIO platform. Illustrative data.")
lines = [
    ("Purpose", "The monthly toolkit of a business unit COO team: AUM, flows and fee revenue reporting by business line; "
                "a tiered fee model with market sensitivity; onboarding bottlenecks and an automation case; client metadata "
                "integrity across systems; a quarterly entitlement review; and expense governance."),
    ("How to update", "Add the new month on Returns and Flows, update Onboarding, the CRM and Billing extracts, Entitlements and "
                      "Expenses, then move AsOf on Inputs. Everything else recalculates."),
    ("Units", "AUM and flows in $ millions; revenue and expenses in $ thousands; fees in basis points a year."),
    ("Conventions", "Blue font = input. Black = formula. Red/Amber/Green fills are conditional formats."),
    ("", ""),
    ("Dashboard", "27 KPIs for leadership and three charts"),
    ("Business MI", "AUM roll-forward, flows, organic growth, revenue and yield by business line; quarterly trend; revenue "
                    "by client type; concentration and market sensitivity"),
    ("Inputs", "Reporting date, thresholds, month list, automation scenario, access levels"),
    ("Fee Schedules / Returns", "Tiered fee schedules; monthly returns by strategy"),
    ("Clients / Flows", "Client and mandate master (contract record); monthly net flows"),
    ("AUM", "Client-level roll-forward, market impact, flows, monthly fee revenue and run-rate fees"),
    ("Onboarding", "Stage-by-stage cycle time for 24 portfolio onboardings, bottleneck and automation scenario"),
    ("CRM / Billing Extract, Metadata Recon", "Three-way client metadata reconciliation and fee impact of billing errors"),
    ("Role Matrix / Entitlements", "Access review: excess, dormant, leaver and segregation-of-duties exceptions"),
    ("Expenses", "Budget vs actual, variance flags and full-year forecast"),
    ("Checks", f"{len(CHECKS)} integrity checks rolled up to one result"),
]
for k, (a, b) in enumerate(lines):
    put(cover, 4 + k, 1, a, font=BOLD)
    put(cover, 4 + k, 2, b).alignment = Alignment(wrap_text=True, vertical="top")
widths(cover, [34, 110])
for ws in wb.worksheets:
    ws.sheet_view.showGridLines = False
OUT.parent.mkdir(exist_ok=True)
wb.save(OUT)
print("wrote", OUT)
