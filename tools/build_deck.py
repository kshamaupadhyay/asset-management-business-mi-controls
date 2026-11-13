"""Builds docs/MAS_Business_Review_Q3-26.pptx: a 7-slide leadership review generated from the reference model.
Run from tools/:  ../.venv/bin/python build_deck.py
"""
from pathlib import Path
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION, XL_LABEL_POSITION
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from assumptions import COMPANY, LINES, STAGES, AUTOMATION
from reference_model import run

OUT = Path(__file__).resolve().parents[1] / "docs" / "MAS_Business_Review_Q3-26.pptx"
NAVY, GREY, RED, TEAL, LIGHT = (RGBColor(0x1F, 0x38, 0x64), RGBColor(0x59, 0x59, 0x59), RGBColor(0xC0, 0x39, 0x2B),
                               RGBColor(0x2E, 0x75, 0xB6), RGBColor(0xEE, 0xF2, 0xF7))
SERIES = [RGBColor(0x1F, 0x38, 0x64), RGBColor(0x2E, 0x75, 0xB6), RGBColor(0x9D, 0xC3, 0xE6)]

o = run()
mi, q, k, ok, rk, ek, xk = o["mi"], o["quarters"], o["kpi"], o["onb_kpi"], o["rec_kpi"], o["ent_kpi"], o["exp_kpi"]
T = mi["Total"]
prs = Presentation()
prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
BLANK = prs.slide_layouts[6]


def text(slide, x, y, w, h, s, size=14, bold=False, color=GREY, align=None):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    lines = s if isinstance(s, list) else [s]
    for i, line in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = line
        p.font.size, p.font.bold, p.font.color.rgb, p.font.name = Pt(size), bold, color, "Calibri"
        p.space_after = Pt(6)
        if align:
            p.alignment = align
    return tb


def slide(title, n):
    s = prs.slides.add_slide(BLANK)
    bar = s.shapes.add_shape(1, 0, 0, prs.slide_width, Inches(0.12))
    bar.fill.solid(), setattr(bar.fill, "fore_color", None) if False else None
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()
    text(s, 0.6, 0.35, 12.1, 1.0, title, 24, True, NAVY)
    text(s, 0.6, 7.0, 9, 0.3, f"{COMPANY} (fictional) · Business review, Q3-26 · Illustrative data", 9)
    text(s, 12.2, 7.0, 0.6, 0.3, str(n), 9, align=PP_ALIGN.RIGHT)
    return s


def kpi(s, x, y, value, label, color=NAVY, w=2.9):
    box = s.shapes.add_shape(1, Inches(x), Inches(y), Inches(w), Inches(1.25))
    box.fill.solid()
    box.fill.fore_color.rgb = LIGHT
    box.line.fill.background()
    text(s, x + 0.15, y + 0.1, w - 0.3, 0.6, value, 24, True, color)
    text(s, x + 0.15, y + 0.72, w - 0.3, 0.5, label, 11)


def style_chart(ch, legend=False, fmt='#,##0'):
    ch.font.size, ch.font.name = Pt(11), "Calibri"
    ch.has_legend = legend
    if legend:
        ch.legend.position, ch.legend.include_in_layout = XL_LEGEND_POSITION.BOTTOM, False
    ch.value_axis.has_major_gridlines = False
    ch.value_axis.tick_labels.number_format, ch.value_axis.tick_labels.number_format_is_linked = fmt, False


def table(s, x, y, w, rows, col_w=None, size=12):
    shp = s.shapes.add_table(len(rows), len(rows[0]), Inches(x), Inches(y), Inches(w), Inches(0.4 * len(rows)))
    tb = shp.table
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = tb.cell(i, j)
            c.text = str(v)
            p = c.text_frame.paragraphs[0]
            p.font.size, p.font.name = Pt(size), "Calibri"
            p.font.bold = i == 0
            p.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF) if i == 0 else GREY
            c.fill.solid()
            c.fill.fore_color.rgb = NAVY if i == 0 else (LIGHT if i % 2 else RGBColor(0xFF, 0xFF, 0xFF))
            if j and str(row[j] if i else rows[1][j])[:1] in "0123456789$+-(":
                p.alignment = PP_ALIGN.RIGHT
    if col_w:
        for j, cw in enumerate(col_w):
            tb.columns[j].width = Inches(cw)


B = lambda x: f"${x / 1000:,.1f}B"          # $M -> $B
MK = lambda x: f"${x / 1000:,.1f}M"         # $000s -> $M

# 1. Title
s = prs.slides.add_slide(BLANK)
bg = s.shapes.add_shape(1, 0, 0, prs.slide_width, prs.slide_height)
bg.fill.solid()
bg.fill.fore_color.rgb = NAVY
bg.line.fill.background()
text(s, 0.9, 2.4, 11, 1.0, "Multi-Asset Solutions: Q3-26 Business Review", 36, True, RGBColor(0xFF, 0xFF, 0xFF))
text(s, 0.9, 3.5, 11, 0.6, "AUM and flows · fee revenue · onboarding efficiency · controls and data integrity · expenses",
     16, False, RGBColor(0xDD, 0xE6, 0xF0))
text(s, 0.9, 6.3, 11, 0.5, f"{COMPANY} (fictional) · BU COO team · data as of September 30, 2026 · illustrative", 12,
     False, RGBColor(0xDD, 0xE6, 0xF0))

# 2. Executive summary
s = slide("Executive summary: AUM up 10%, but $7.3M of contracted fees is not being billed", 2)
kpi(s, 0.6, 1.4, B(T["end"]), f"AUM, up {k['AUM growth, 12 months']:.0%} in 12 months")
kpi(s, 3.7, 1.4, B(T["net"]), f"net flows, {T['organic']:.1%} organic growth")
kpi(s, 6.8, 1.4, MK(T["revenue"]), f"fee revenue (12m), {T['yield_bps']:.1f} bps yield")
kpi(s, 9.9, 1.4, MK(rk["under"]), "a year of contracted fees not billed", RED)
text(s, 0.6, 3.0, 12.1, 3.8, [
    f"• Growth: {T['won_n']} new mandates added {B(T['won_aum'])}; {T['lost_n']} terminations cost {B(T['lost_aum'])}. "
    f"Wealth Model Portfolios grew {mi['Wealth Model Portfolios']['organic']:.0%} organically; Institutional Mandates had net outflows "
    f"of {B(-mi['Institutional Mandates']['net'])}.",
    f"• Revenue: Q3-26 fee revenue rose {k['Q3-26 revenue vs Q2-26']:.1%} on Q2. A 10% market fall would cut run-rate revenue by "
    f"{MK(-k['Revenue change if markets -10% ($000s)'])}. The top 10 clients generate {o['top10']:.0%} of revenue.",
    f"• Onboarding: portfolios take {ok['avg_cycle']:.0f} days to fund on average and {1 - ok['within']:.0%} miss the 45-day target. "
    f"Custody account opening is the bottleneck ({ok['bottleneck_share']:.0%} of cycle time).",
    f"• Controls: {rk['clients_with_exceptions']} of 40 client records disagree across systems. A new OCIO client was never set up "
    f"in billing, and fee schedules are mis-coded for 4 clients. {ek['exceptions']} entitlement exceptions include leavers with "
    f"live access and one segregation-of-duties conflict.",
    f"• Expenses: {MK(xk['var'])} over budget YTD, driven by consultants and market data. Full-year forecast "
    f"{MK(xk['fc_var'])} over budget.",
], 15)

# 3. AUM and flows
s = slide(f"AUM reached {B(T['end'])}; growth came from wealth platforms and new OCIO mandates", 3)
cd = CategoryChartData()
cd.categories = [x["q"] for x in q]
for ln in LINES:
    cd.add_series(ln, [round(x["end"][ln]) for x in q])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_STACKED, Inches(0.6), Inches(1.4), Inches(6.6), Inches(5.3), cd)
style_chart(gf.chart, legend=True)
for i, ser in enumerate(gf.chart.series):
    ser.format.fill.solid()
    ser.format.fill.fore_color.rgb = SERIES[i]
gf.chart.has_title = True
gf.chart.chart_title.text_frame.text = "Ending AUM by business line ($M)"
rows = [["$M", "Begin", "Net flows", "Market", "End", "Organic"]]
for ln in LINES + ["Total"]:
    m = mi[ln]
    rows.append([ln, f"{m['begin']:,.0f}", f"{m['net']:,.0f}", f"{m['market']:,.0f}", f"{m['end']:,.0f}", f"{m['organic']:.1%}"])
table(s, 7.5, 1.5, 5.3, rows, [1.9, 0.75, 0.8, 0.7, 0.75, 0.7], 11)
text(s, 7.5, 3.8, 5.3, 2.8, [
    f"• Net flows {B(T['net'])} and markets {B(T['market'])} added {k['AUM growth, 12 months']:.0%} to AUM.",
    f"• New mandates: {B(T['won_aum'])} across {T['won_n']} clients; lost {B(T['lost_aum'])} from 2 terminations "
    f"(an endowment in March, a public pension in July).",
    f"• Institutional Mandates are shrinking ({mi['Institutional Mandates']['organic']:.1%} organic): one sovereign client "
    f"withdrew $450M in June.",
], 13)

# 4. Revenue and fee model
s = slide(f"Fee revenue of {MK(T['revenue'])}; OCIO earns {mi['OCIO']['revenue'] / T['revenue']:.0%} of it at the highest yield", 4)
cd = CategoryChartData()
cd.categories = [x["q"] for x in q]
cd.add_series("Fee revenue ($000s)", [round(x["revenue"]) for x in q])
gf = s.shapes.add_chart(XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(0.6), Inches(1.4), Inches(6.2), Inches(5.3), cd)
style_chart(gf.chart)
gf.chart.series[0].format.fill.solid()
gf.chart.series[0].format.fill.fore_color.rgb = NAVY
pl = gf.chart.plots[0]
pl.has_data_labels = True
pl.data_labels.number_format, pl.data_labels.number_format_is_linked = '#,##0', False
pl.data_labels.position = XL_LABEL_POSITION.OUTSIDE_END
gf.chart.has_title = True
gf.chart.chart_title.text_frame.text = "Fee revenue by quarter ($000s)"
rows = [["", "Revenue (12m)", "Avg AUM", "Yield"]]
for ln in LINES + ["Total"]:
    m = mi[ln]
    rows.append([ln, MK(m["revenue"]), B(m["avg_aum"]), f"{m['yield_bps']:.1f} bps"])
table(s, 7.2, 1.5, 5.6, rows, [2.3, 1.2, 1.0, 1.1], 11)
sens = o["sens"]
text(s, 7.2, 3.8, 5.6, 2.8, [
    f"• Run-rate revenue at Sep-26 AUM is {MK(sens['base'])} a year.",
    f"• Sensitivity: markets -10% → {MK(sens['down'] - sens['base'])}; +10% → +{MK(sens['up'] - sens['base'])}. "
    f"Tiered fees make the impact less than proportional.",
    f"• Concentration: the top 10 clients are {o['top10']:.0%} of revenue; public pensions and corporate pensions are the "
    f"largest client types.",
], 13)

# 5. Onboarding
s = slide(f"Automating onboarding could cut time-to-fund from {ok['avg_cycle']:.0f} to about {ok['proj_avg']:.0f} days", 5)
cd = CategoryChartData()
cd.categories = STAGES
cd.add_series("Current", [round(ok["stage_avg"][st], 1) for st in STAGES])
cd.add_series("After automation", [round(ok["stage_avg"][st] * (1 - AUTOMATION[st]), 1) for st in STAGES])
gf = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(0.6), Inches(1.4), Inches(6.8), Inches(5.3), cd)
style_chart(gf.chart, legend=True, fmt="0")
for i, ser in enumerate(gf.chart.series):
    ser.format.fill.solid()
    ser.format.fill.fore_color.rgb = SERIES[i * 2]
gf.chart.category_axis.reverse_order = True
gf.chart.has_title = True
gf.chart.chart_title.text_frame.text = "Average days per onboarding stage"
kpi(s, 7.8, 1.5, f"{ok['avg_cycle']:.0f} days", "average time from mandate signed to funded", w=2.45)
kpi(s, 10.35, 1.5, f"{ok['within']:.0%}", "funded within the 45-day target", w=2.45)
text(s, 7.8, 3.0, 5.0, 3.8, [
    f"• {ok['completed']} portfolios funded in 12 months; {ok['in_progress']} in progress.",
    f"• Custody account opening is the bottleneck: {ok['stage_avg']['Custody account']:.0f} days on average, "
    f"{ok['bottleneck_share']:.0%} of cycle time. OCIO onboardings take longest ({ok['by_line']['OCIO']:.0f} days).",
    "• Proposal: digital custody account opening, KYC pre-filled from the CRM, and automated role-based system set-up.",
    f"• Impact: about {ok['days_saved']:.0f} days saved per onboarding, and {ok['proj_within']:.0%} within target.",
], 13)

# 6. Controls
s = slide("Controls: billing gaps, mis-coded fees and stale access need remediation this quarter", 6)
rec = o["rec"]
rows = [["Finding", "Count", "Impact", "Owner / action"],
        ["New OCIO client not set up in billing", "1", MK(rec[rec.in_billing == "No"].impact.sum()) + " a year unbilled",
         "Billing ops: set up, back-bill since Jul"],
        ["Fee schedule mis-coded in billing", str(int((rec.sched == "Mismatch").sum())),
         f"{MK(rec[(rec.sched == 'Mismatch') & (rec.impact > 0)].impact.sum())} under / {MK(rk['over'])} over",
         "Billing ops + Legal: correct, remediate clients"],
        ["CRM business line or status wrong", str(int(((rec.crm_line != 'Match') | (rec.crm_status != 'Match')).sum())),
         "MI and pipeline mis-stated", "Data owners: fix at source"],
        ["Terminated client still active in billing", str(int((rec.bill_status == "Mismatch").sum())), "Billing risk",
         "Billing ops: close account"],
        ["Leaver access still live", str(ek["leaver"]), "2 leavers", "Tech risk: remove within 24h"],
        ["Excess or dormant access", str(ek["excess"] + ek["dormant"]), "Role matrix breaches", "System owners: reduce / revoke"],
        ["Segregation of duties (trading + billing write)", str(ek["sod_users"]), "1 user", "COO: separate duties"]]
table(s, 0.6, 1.4, 12.1, rows, [4.3, 0.9, 3.3, 3.6], 12)
text(s, 0.6, 5.0, 12.1, 1.8, [
    f"• Client metadata integrity is {rk['integrity']:.1%} (records matching across contract, CRM and billing). "
    f"Target: 100% with a monthly three-way reconciliation.",
    f"• {ek['exceptions']} entitlement exceptions across {ek['users_affected']} users out of {ek['grants']} grants reviewed.",
], 13)

# 7. Expenses and next steps
s = slide(f"Expenses are {MK(xk['var'])} over budget YTD; four decisions requested", 7)
exp = o["exp"]
rows = [["$000s", "YTD actual", "YTD budget", "Variance", "FY forecast vs budget"]]
for r in exp.itertuples():
    rows.append([r.category, f"{r.ytd:,.0f}", f"{r.budget_ytd:,.0f}", f"{r.variance:+,.0f} ({r.pct:+.0%})", f"{r.fc_var:+,.0f}"])
rows.append(["Total", f"{xk['ytd']:,.0f}", f"{xk['budget_ytd']:,.0f}", f"{xk['var']:+,.0f} ({xk['pct']:+.1%})", f"{xk['fc_var']:+,.0f}"])
table(s, 0.6, 1.4, 7.4, rows, [2.9, 1.0, 1.0, 1.3, 1.2], 11)
text(s, 8.4, 1.4, 4.5, 0.5, "Decisions requested", 16, True, NAVY)
text(s, 8.4, 1.9, 4.5, 4.8, [
    f"1. Approve back-billing and set-up of the unbilled OCIO mandate ({MK(rec[rec.in_billing == 'No'].impact.sum())} a year).",
    "2. Approve client remediation for the 2 over-billed accounts and fix all 4 fee codes.",
    "3. Fund the onboarding automation pilot (custody, KYC and system set-up) for Q1-27.",
    "4. Cap consultant spend for Q4 and renegotiate market data contracts at renewal.",
], 14)
prs.save(OUT)
print("wrote", OUT)
