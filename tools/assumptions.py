"""Inputs for the Asset Management Business MI & Operating Controls model.

Crestmark Multi-Asset Solutions is a fictional multi-asset / OCIO platform. Clients, people,
systems and every figure are illustrative. Flows, onboarding dates and logins are generated from
a fixed seed around designed events (new mandates, terminations, data errors, access exceptions)
so the findings are realistic and repeatable.
Units: AUM and flows in $ millions; revenue and expenses in $ thousands; fees in basis points.
"""
import random
from datetime import date, timedelta

COMPANY = "Crestmark Multi-Asset Solutions"
AS_OF = date(2026, 9, 30)
MONTHS = ["Oct-25", "Nov-25", "Dec-25", "Jan-26", "Feb-26", "Mar-26",
          "Apr-26", "May-26", "Jun-26", "Jul-26", "Aug-26", "Sep-26"]
QUARTERS = [("Q4-25", 0, 3), ("Q1-26", 3, 6), ("Q2-26", 6, 9), ("Q3-26", 9, 12)]
LINES = ["OCIO", "Wealth Model Portfolios", "Institutional Mandates"]

INPUTS = {
    "OnboardTarget": 45,          # target days from mandate signed to funded
    "DormantDays": 90,            # entitlement unused for longer than this is dormant
    "ExpenseTolerance": 0.05,     # expense variance flag
    "MarketShock": 0.10,          # +/- market move for the revenue sensitivity
    "FYMonthsClosed": 9,          # expense fiscal year = calendar 2026
}

# Fee schedules: up to b1 at bps1, b1-b2 at bps2, above b2 at bps3 (AUM in $M, fees in bps a year)
FEE_SCHEDULES = [
    ("OCIO-A", 1000, 3000, 30, 22, 15),
    ("OCIO-B", 500, 2000, 35, 25, 18),
    ("INST-A", 500, 2000, 20, 15, 10),
    ("INST-LDI", 1000, 3000, 12, 9, 7),
    ("WMP-8", 1e6, 1e6, 8, 8, 8),
    ("WMP-12", 1e6, 1e6, 12, 12, 12),
]

STRATEGIES = ["Growth", "Balanced", "Conservative", "Liability-hedging"]
# Monthly market returns (%) by strategy, Oct-25 .. Sep-26
RETURNS = {
    "Growth":            [1.8, 1.2, 0.9, -1.5, 2.1, -2.8, 1.6, 0.7, 1.9, 1.1, -0.6, 1.4],
    "Balanced":          [1.1, 0.8, 0.6, -0.8, 1.3, -1.6, 1.0, 0.5, 1.2, 0.7, -0.3, 0.9],
    "Conservative":      [0.6, 0.5, 0.4, -0.3, 0.7, -0.7, 0.6, 0.3, 0.6, 0.4, -0.1, 0.5],
    "Liability-hedging": [-0.8, 1.2, 0.5, 0.9, -0.4, 1.1, -0.6, 0.3, 0.8, -0.5, 0.9, 0.4],
}

# id, client, business line, client type, strategy, fee schedule (contract / IMA), AUM at Sep-30-2025 ($M),
# termination month (or None)
CLIENTS = [
    ("C01", "Riverbend Teachers' Pension", "OCIO", "Public pension", "Liability-hedging", "OCIO-A", 4200, None),
    ("C02", "Northgate University Endowment", "OCIO", "Endowment", "Growth", "OCIO-A", 3100, None),
    ("C03", "Lakeshore Health System", "OCIO", "Healthcare", "Balanced", "OCIO-B", 2400, None),
    ("C04", "Cedar Valley Foundation", "OCIO", "Foundation", "Growth", "OCIO-B", 950, None),
    ("C05", "Ironwood Manufacturing DB Plan", "OCIO", "Corporate pension", "Liability-hedging", "OCIO-A", 2800, None),
    ("C06", "Bayview College Endowment", "OCIO", "Endowment", "Growth", "OCIO-B", 1800, "Mar-26"),
    ("C07", "Summit County Retirement System", "OCIO", "Public pension", "Balanced", "OCIO-A", 3600, None),
    ("C08", "Westbrook Children's Hospital", "OCIO", "Healthcare", "Balanced", "OCIO-B", 1250, None),
    ("C09", "Harlow Family Foundation", "OCIO", "Foundation", "Growth", "OCIO-B", 620, None),
    ("C10", "Pinecrest Utilities Pension", "OCIO", "Corporate pension", "Liability-hedging", "OCIO-A", 2150, None),
    ("C11", "St. Aldric University", "OCIO", "Endowment", "Growth", "OCIO-A", 1900, None),
    ("C12", "Meadowlark Community Foundation", "OCIO", "Foundation", "Balanced", "OCIO-B", 480, None),
    ("C13", "Granite State Firefighters Fund", "OCIO", "Public pension", "Balanced", "OCIO-A", 0, None),
    ("C14", "Oakmont Healthcare Partners", "OCIO", "Healthcare", "Balanced", "OCIO-B", 0, None),
    ("C15", "Coastal Electric Cooperative Plan", "OCIO", "Corporate pension", "Liability-hedging", "OCIO-A", 1350, None),
    ("C16", "Redfield Arts Endowment", "OCIO", "Endowment", "Growth", "OCIO-B", 390, None),
    ("C17", "Harbor Point Advisors", "Wealth Model Portfolios", "Wealth platform", "Growth", "WMP-8", 1800, None),
    ("C18", "Sterling Ridge Wealth", "Wealth Model Portfolios", "Wealth platform", "Balanced", "WMP-8", 1500, None),
    ("C19", "Evergreen Private Clients", "Wealth Model Portfolios", "Wealth platform", "Balanced", "WMP-12", 650, None),
    ("C20", "Lighthouse Financial Network", "Wealth Model Portfolios", "Wealth platform", "Growth", "WMP-8", 2100, None),
    ("C21", "Fairhaven Trust Company", "Wealth Model Portfolios", "Trust company", "Conservative", "WMP-12", 540, None),
    ("C22", "Meridian Bank Wealth", "Wealth Model Portfolios", "Bank wealth", "Balanced", "WMP-8", 980, None),
    ("C23", "Copperline Advisors", "Wealth Model Portfolios", "Wealth platform", "Growth", "WMP-12", 420, None),
    ("C24", "Bluewater RIA Collective", "Wealth Model Portfolios", "Wealth platform", "Balanced", "WMP-8", 760, None),
    ("C25", "Silverleaf Family Office", "Wealth Model Portfolios", "Family office", "Conservative", "WMP-12", 310, None),
    ("C26", "Northstar Broker Network", "Wealth Model Portfolios", "Wealth platform", "Growth", "WMP-8", 1250, None),
    ("C27", "Ashford Private Bank", "Wealth Model Portfolios", "Bank wealth", "Balanced", "WMP-12", 0, None),
    ("C28", "Kestrel Wealth Partners", "Wealth Model Portfolios", "Wealth platform", "Growth", "WMP-8", 590, None),
    ("C29", "Atlantic Mutual Insurance", "Institutional Mandates", "Insurance", "Conservative", "INST-A", 2600, None),
    ("C30", "Province Workers' Compensation Fund", "Institutional Mandates", "Public fund", "Liability-hedging", "INST-LDI", 3400, None),
    ("C31", "Granary Agricultural Cooperative", "Institutional Mandates", "Corporate", "Balanced", "INST-A", 820, None),
    ("C32", "Halcyon Life & Annuity", "Institutional Mandates", "Insurance", "Liability-hedging", "INST-LDI", 4100, None),
    ("C33", "Tri-Cities Transit Pension", "Institutional Mandates", "Public pension", "Balanced", "INST-A", 1450, "Jul-26"),
    ("C34", "Vireo Sovereign Reserve Fund", "Institutional Mandates", "Sovereign", "Conservative", "INST-A", 2900, None),
    ("C35", "Marston Steel Pension", "Institutional Mandates", "Corporate pension", "Liability-hedging", "INST-LDI", 1700, None),
    ("C36", "Quarry Hill Insurance Group", "Institutional Mandates", "Insurance", "Conservative", "INST-A", 1100, None),
    ("C37", "Elm Street Credit Union Reserve", "Institutional Mandates", "Corporate", "Conservative", "INST-A", 380, None),
    ("C38", "Brightwater Municipal Trust", "Institutional Mandates", "Public fund", "Balanced", "INST-A", 0, None),
    ("C39", "Solano Teachers' Supplemental Plan", "Institutional Mandates", "Public pension", "Balanced", "INST-A", 690, None),
    ("C40", "Highmark Reinsurance", "Institutional Mandates", "Insurance", "Liability-hedging", "INST-LDI", 1550, None),
]
# New mandates: client -> (funding month index, initial funding $M)
FUNDINGS = {"C13": (4, 1450), "C14": (9, 2200), "C27": (6, 300), "C38": (7, 900)}
# Large one-off flows: (client, month index, $M)
EVENTS = [("C03", 3, 600), ("C34", 8, -450), ("C29", 5, -320), ("C07", 9, 400), ("C40", 2, 350)]
FLOW_PROFILE = {  # monthly drift and noise as % of AUM, by business line
    "OCIO": (-0.0015, 0.004), "Wealth Model Portfolios": (0.012, 0.005), "Institutional Mandates": (-0.001, 0.005),
}

# System extracts used for the metadata reconciliation (differences from the contract record above)
CRM_OVERRIDES = {"C09": {"line": "Institutional Mandates"}, "C31": {"line": "OCIO"}, "C06": {"status": "Active"}}
BILLING_OVERRIDES = {"C04": {"schedule": "INST-A"}, "C11": {"schedule": "OCIO-B"}, "C30": {"schedule": "INST-A"},
                     "C21": {"schedule": "WMP-8"}, "C33": {"status": "Active"}}
BILLING_MISSING = ["C14"]          # funded in Jul-26 but never set up in the billing system

# Client onboarding stages (sequential), with designed duration ranges in days
STAGES = ["Legal docs (IMA)", "Custody account", "KYC / AML", "Systems & entitlements", "Funding"]
STAGE_DAYS = {
    "OCIO": [(6, 14), (12, 26), (4, 10), (4, 10), (1, 4)],
    "Institutional Mandates": [(5, 12), (10, 22), (4, 9), (3, 8), (1, 3)],
    "Wealth Model Portfolios": [(3, 8), (5, 11), (3, 7), (2, 6), (1, 3)],
}
AUTOMATION = {  # projected reduction in stage duration from the proposed workflow automation
    "Legal docs (IMA)": 0.20, "Custody account": 0.40, "KYC / AML": 0.25, "Systems & entitlements": 0.60, "Funding": 0.0,
}

# Entitlements: allowed access by role (0 none, 1 read, 2 write)
SYSTEMS = ["Order management (trading)", "Portfolio analytics", "Billing & fees", "Client reporting"]
ROLES = {
    "Portfolio Manager": [2, 2, 0, 1],
    "Trader": [2, 1, 0, 0],
    "Operations Analyst": [1, 1, 1, 2],
    "Client Service": [0, 1, 0, 2],
    "Billing Analyst": [0, 1, 2, 1],
    "COO Analyst": [1, 1, 1, 1],
}
LEVEL_NAMES = ["None", "Read", "Write"]
USERS = [  # user, role, status
    ("U01", "Portfolio Manager", "Active"), ("U02", "Portfolio Manager", "Active"), ("U03", "Portfolio Manager", "Active"),
    ("U04", "Trader", "Active"), ("U05", "Trader", "Active"), ("U06", "Trader", "Leaver"),
    ("U07", "Operations Analyst", "Active"), ("U08", "Operations Analyst", "Active"), ("U09", "Operations Analyst", "Active"),
    ("U10", "Operations Analyst", "Active"), ("U11", "Client Service", "Active"), ("U12", "Client Service", "Active"),
    ("U13", "Client Service", "Leaver"), ("U14", "Billing Analyst", "Active"), ("U15", "Billing Analyst", "Active"),
    ("U16", "COO Analyst", "Active"), ("U17", "COO Analyst", "Active"), ("U18", "Portfolio Manager", "Active"),
]
# (user, system index, granted level) overrides / additions that create exceptions
GRANT_OVERRIDES = [("U08", 0, 2), ("U12", 2, 1), ("U17", 2, 2), ("U05", 2, 2)]
DORMANT_USERS = {("U03", 1): 140, ("U09", 2): 120, ("U11", 1): 200, ("U16", 0): 95}

# Non-compensation expenses: category, FY2026 budget ($000s), monthly actuals Jan-Sep 2026 ($000s)
EXPENSES = [
    ("Market data & research", 4800, [395, 402, 410, 418, 425, 431, 440, 446, 452]),
    ("Technology & platforms", 7200, [590, 600, 585, 610, 598, 605, 612, 596, 604]),
    ("Consultants & professional fees", 2400, [180, 195, 230, 240, 255, 248, 262, 270, 281]),
    ("Client events & marketing", 1500, [60, 85, 140, 95, 120, 260, 80, 70, 210]),
    ("Travel & entertainment", 1100, [70, 82, 88, 75, 90, 85, 60, 58, 80]),
    ("Recruiting & training", 650, [45, 40, 62, 55, 48, 50, 70, 58, 52]),
    ("Occupancy & administration", 1900, [158, 158, 158, 160, 160, 160, 162, 162, 162]),
]


def flows():
    """Monthly net flow inputs ($M) per client; termination months are left at 0 (the model redeems the balance)."""
    rng = random.Random(2026)
    out = {}
    for cid, _, line, _, _, _, aum, term in CLIENTS:
        drift, noise = FLOW_PROFILE[line]
        base = aum if aum else FUNDINGS[cid][1]
        start = FUNDINGS[cid][0] if cid in FUNDINGS else 0
        tidx = MONTHS.index(term) if term else 99
        row = []
        for m in range(12):
            if m < start or m >= tidx:
                row.append(0.0)
            elif cid in FUNDINGS and m == start:
                row.append(float(FUNDINGS[cid][1]))
            else:
                row.append(round(base * (drift + rng.gauss(0, noise)), 1))
        for c, m, v in EVENTS:
            if c == cid:
                row[m] = round(row[m] + v, 1)
        out[cid] = row
    return out


def clients():
    keys = ["id", "name", "line", "type", "strategy", "schedule", "aum", "term"]
    return [dict(zip(keys, c)) for c in CLIENTS]


def crm():
    rows = []
    for c in clients():
        r = dict(id=c["id"], line=c["line"], status="Terminated" if c["term"] else "Active")
        r.update(CRM_OVERRIDES.get(c["id"], {}))
        rows.append(r)
    return rows


def billing():
    rows = []
    for c in clients():
        if c["id"] in BILLING_MISSING:
            continue
        r = dict(id=c["id"], schedule=c["schedule"], status="Terminated" if c["term"] else "Active")
        r.update(BILLING_OVERRIDES.get(c["id"], {}))
        rows.append(r)
    return rows


def onboarding():
    rng = random.Random(7)
    lines = ["OCIO"] * 9 + ["Institutional Mandates"] * 6 + ["Wealth Model Portfolios"] * 9
    rng.shuffle(lines)
    out = []
    for i, line in enumerate(lines, 1):
        signed = date(2025, 10, 6) + timedelta(days=int(i * 14.2 + rng.randint(0, 5)))
        d, dates = signed, []
        for lo, hi in STAGE_DAYS[line]:
            d = d + timedelta(days=rng.randint(lo, hi))
            dates.append(d if d <= AS_OF else None)
        # a stage cannot complete after a later one is missing
        for k in range(1, 5):
            if dates[k - 1] is None:
                dates[k] = None
        out.append(dict(id=f"ONB-{i:02d}", portfolio=f"{line.split()[0]} portfolio {i:02d}", line=line,
                        signed=signed, stages=dates))
    return out


def grants():
    rng = random.Random(11)
    out = {}
    for uid, role, status in USERS:
        for s, lvl in enumerate(ROLES[role]):
            if lvl:
                out[(uid, s)] = lvl
    for uid, s, lvl in GRANT_OVERRIDES:
        out[(uid, s)] = lvl
    rows = []
    status = {u: st for u, _, st in USERS}
    role = {u: r for u, r, _ in USERS}
    for (uid, s), lvl in sorted(out.items()):
        days_since = DORMANT_USERS.get((uid, s), rng.randint(0, 45 if status[uid] == "Active" else 0) + (35 if status[uid] == "Leaver" else 0))
        rows.append(dict(user=uid, role=role[uid], status=status[uid], system=SYSTEMS[s], level=LEVEL_NAMES[lvl],
                         last_login=AS_OF - timedelta(days=days_since)))
    return rows
