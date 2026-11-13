"""Compares a recalculated workbook against the Python reference model.

Usage (from tools/):  ../.venv/bin/python verify_workbook.py <recalculated.xlsx>
"""
import sys
from openpyxl import load_workbook

from assumptions import LINES, STAGES, MONTHS
from reference_model import run

fails = n = 0


def check(label, got, want, tol=0.01):
    global fails, n
    n += 1
    if want is None or want == "" or (isinstance(want, float) and want != want):
        ok = got in (None, "")
    elif isinstance(want, (str, bool)):
        ok = got == want
    else:
        ok = got is not None and not isinstance(got, str) and abs(got - float(want)) <= tol
    if not ok:
        fails += 1
        print(f"MISMATCH {label}: workbook {got!r} reference {want!r}")


def headers(ws, row=3):
    return {ws.cell(row, c).value: c for c in range(1, ws.max_column + 1) if ws.cell(row, c).value}


def main(path):
    wb = load_workbook(path, data_only=True)
    o = run()

    au = wb["AUM"]
    cols = {"Revenue, 12m": "revenue", "Net flows": "net", "Inflows": "inflow", "Outflows": "outflow",
            "Market impact": "market", "Average AUM": "avg_aum", "Run-rate fee (Sep-26 AUM)": "run_rate",
            "Run-rate fee, markets up": "rr_up", "Run-rate fee, markets down": "rr_down"}
    h = {au.cell(3, c).value: c for c in range(56, 67)}
    for k, r in enumerate(o["aum"].itertuples()):
        row = 4 + k
        for m in range(12):
            check(f"AUM {r.id} end {MONTHS[m]}", au.cell(row, 4 + m).value, r.ends[m], 0.001)
            check(f"AUM {r.id} rev {MONTHS[m]}", au.cell(row, 43 + m).value, r.revs[m], 0.001)
        for lab, attr in cols.items():
            check(f"AUM {r.id} {lab}", au.cell(row, h[lab]).value, getattr(r, attr), 0.001)

    mi = wb["Business MI"]
    keys = {"AUM Sep-25": "begin", "Inflows": "inflow", "Outflows": "outflow", "Net flows": "net",
            "Market impact": "market", "AUM Sep-26": "end", "Organic growth": "organic", "Fee revenue (12m)": "revenue",
            "Average AUM": "avg_aum", "Revenue yield (bps)": "yield_bps", "Run-rate revenue": "run_rate",
            "New mandates": "won_n", "New mandate AUM": "won_aum", "Mandates lost": "lost_n", "Lost AUM": "lost_aum",
            "Active clients": "clients"}
    hm = headers(mi)
    for k, ln in enumerate(LINES + ["Total"]):
        for lab, key in keys.items():
            check(f"MI {ln} {lab}", mi.cell(4 + k, hm[lab]).value, o["mi"][ln][key], 1e-4)
    q0 = next(r for r in range(1, 40) if mi.cell(r, 1).value == "Quarter")
    for k, q in enumerate(o["quarters"]):
        r = q0 + 1 + k
        for j, ln in enumerate(LINES):
            check(f"Q {q['q']} {ln}", mi.cell(r, 2 + j).value, q["end"][ln], 1e-4)
        check(f"Q {q['q']} net", mi.cell(r, 6).value, q["net"], 1e-4)
        check(f"Q {q['q']} market", mi.cell(r, 7).value, q["market"], 1e-4)
        check(f"Q {q['q']} revenue", mi.cell(r, 8).value, q["revenue"], 1e-4)
    for r in range(q0 + 6, mi.max_row + 1):
        t = mi.cell(r, 1).value
        if t in o["by_type"]:
            check(f"type {t}", mi.cell(r, 2).value, o["by_type"][t], 1e-4)

    ob = wb["Onboarding"]
    for k, r in enumerate(o["onb"].itertuples()):
        row = 4 + k
        for j in range(5):
            check(f"ONB {r.id} stage {j + 1}", ob.cell(row, 10 + j).value, r.durs[j])
        check(f"ONB {r.id} funded", ob.cell(row, 15).value, "Yes" if r.done else "No")
        check(f"ONB {r.id} cycle", ob.cell(row, 16).value, r.total)
        check(f"ONB {r.id} within", ob.cell(row, 17).value, ("Yes" if r.within else "No") if r.done else "")
        check(f"ONB {r.id} stage", ob.cell(row, 18).value, r.current)
        check(f"ONB {r.id} age", ob.cell(row, 19).value, r.age)
        check(f"ONB {r.id} proj", ob.cell(row, 20).value, r.proj, 1e-6)
    for j, s in enumerate(STAGES):
        check(f"stage avg {s}", ob.cell(4 + j, 24).value, o["onb_kpi"]["stage_avg"][s], 1e-6)
    lab = {ob.cell(r, 23).value: ob.cell(r, 24).value for r in range(10, 40)}
    k = o["onb_kpi"]
    for name, want in [("Funded", k["completed"]), ("In progress", k["in_progress"]),
                       ("Average cycle, funded cases (days)", k["avg_cycle"]), ("Funded within target", k["within"]),
                       ("Bottleneck stage", k["bottleneck"]), ("Bottleneck share of cycle", k["bottleneck_share"]),
                       ("Projected average cycle after automation (days)", k["proj_avg"]),
                       ("Days saved per onboarding", k["days_saved"]), ("Projected within target", k["proj_within"]),
                       ("Oldest open case (days)", k["oldest_open"])] + \
            [(f"Average cycle: {ln}", v) for ln, v in k["by_line"].items()]:
        check(f"ONB KPI {name}", lab.get(name), want, 1e-6)

    rc = wb["Metadata Recon"]
    hr = headers(rc)
    for k, r in enumerate(o["rec"].itertuples()):
        row = 4 + k
        for lab, attr in [("CRM line check", "crm_line"), ("CRM status check", "crm_status"), ("In billing?", "in_billing"),
                          ("Fee schedule check", "sched"), ("Billing status check", "bill_status"),
                          ("Exceptions", "exceptions"), ("Billed fee (annual)", "billed"), ("Fee impact", "impact")]:
            check(f"REC {r.id} {lab}", rc.cell(row, hr[lab]).value, getattr(r, attr), 0.001)

    en = wb["Entitlements"]
    he = headers(en)
    for k, r in enumerate(o["ent"].itertuples()):
        row = 4 + k
        for lab, attr in [("Allowed for role", "allowed"), ("Excess access?", "excess"), ("Days since use", "days"),
                          ("Dormant?", "dormant"), ("Leaver?", "leaver"), ("SoD conflict?", "sod"),
                          ("Exception?", "exception"), ("Recommended action", "action")]:
            check(f"ENT {r.user} {r.system} {lab}", en.cell(row, he[lab]).value, getattr(r, attr))
    enk = {en.cell(r, 1).value: en.cell(r, 5).value for r in range(4, en.max_row + 1)}
    ek = o["ent_kpi"]
    for name, want in [("Entitlement exceptions", ek["exceptions"]), ("Excess access", ek["excess"]),
                       ("Dormant access", ek["dormant"]), ("Leaver access", ek["leaver"]),
                       ("Users with SoD conflict", ek["sod_users"]), ("Users affected", ek["users_affected"])]:
        check(f"ENT KPI {name}", enk.get(name), want, 1e-6)

    ex = wb["Expenses"]
    hx = headers(ex)
    for k, r in enumerate(o["exp"].itertuples()):
        for lab, attr in [("YTD actual", "ytd"), ("YTD budget", "budget_ytd"), ("Variance", "variance"),
                          ("Variance %", "pct"), ("Status", "flag"), ("FY forecast", "forecast"),
                          ("Forecast vs budget", "fc_var")]:
            check(f"EXP {r.category} {lab}", ex.cell(4 + k, hx[lab]).value, getattr(r, attr), 1e-6)

    da = wb["Dashboard"]
    kp = {da.cell(r, 1).value: da.cell(r, 2).value for r in range(5, 45)}
    for key, want in o["kpi"].items():
        check(f"KPI {key}", kp.get(key), want, 1e-4)

    ck = wb["Checks"]
    res = [ck.cell(r, 3).value for r in range(4, ck.max_row + 1) if ck.cell(r, 3).value]
    for r in range(4, ck.max_row + 1):
        if ck.cell(r, 3).value == "FAIL":
            print("CHECK FAILED:", ck.cell(r, 2).value)
    print(f"Values compared: {n}  Checks sheet: {res[-1]}")
    print("ALL MATCH" if fails == 0 and res[-1] == "ALL CHECKS PASS" else f"{fails} MISMATCHES")
    sys.exit(1 if fails or res[-1] != "ALL CHECKS PASS" else 0)


if __name__ == "__main__":
    main(sys.argv[1])
