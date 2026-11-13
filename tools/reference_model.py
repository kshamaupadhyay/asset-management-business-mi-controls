"""Independent pandas implementation of every calculation in the workbook.

Run from tools/:  ../.venv/bin/python reference_model.py
"""
import pandas as pd

from assumptions import (AS_OF, MONTHS, QUARTERS, LINES, INPUTS as P, FEE_SCHEDULES, RETURNS, FUNDINGS, STAGES,
                         AUTOMATION, ROLES, SYSTEMS, LEVEL_NAMES, EXPENSES, clients, flows, crm, billing,
                         onboarding, grants)

SCHED = {s[0]: s[1:] for s in FEE_SCHEDULES}


def annual_fee(aum, sched):
    """Annual fee in $000s on AUM in $M under a tiered schedule."""
    b1, b2, r1, r2, r3 = SCHED[sched]
    return (r1 * min(aum, b1) + r2 * max(0, min(aum, b2) - b1) + r3 * max(0, aum - b2)) / 10


def run():
    cl = clients()
    fl = flows()

    # ---------------- AUM roll-forward and fee revenue by client
    rows = []
    for c in cl:
        prev, ends, mkts, effs, revs = c["aum"], [], [], [], []
        tidx = MONTHS.index(c["term"]) if c["term"] else -1
        for m in range(12):
            ret = RETURNS[c["strategy"]][m] / 100
            flow = -(prev * (1 + ret)) if m == tidx else fl[c["id"]][m]
            mkt = prev * ret
            end = prev + mkt + flow
            revs.append(annual_fee((prev + end) / 2, c["schedule"]) / 12)
            ends.append(end), mkts.append(mkt), effs.append(flow)
            prev = end
        rows.append(dict(c, ends=ends, mkts=mkts, flows=effs, revs=revs, end=ends[-1], market=sum(mkts),
                         net=sum(effs), inflow=sum(f for f in effs if f > 0), outflow=sum(f for f in effs if f < 0),
                         revenue=sum(revs), run_rate=annual_fee(ends[-1], c["schedule"]),
                         rr_up=annual_fee(ends[-1] * (1 + P["MarketShock"]), c["schedule"]),
                         rr_down=annual_fee(ends[-1] * (1 - P["MarketShock"]), c["schedule"]),
                         avg_aum=(c["aum"] + sum(ends)) / 13))
    aum = pd.DataFrame(rows)

    def line_stats(df):
        begin, end, net = df.aum.sum(), df.end.sum(), df.net.sum()
        avg = df.avg_aum.sum()
        new = df[df.id.isin(FUNDINGS)]
        lost = df[df.term.notna()]
        return dict(begin=begin, inflow=df.inflow.sum(), outflow=df.outflow.sum(), net=net, market=df.market.sum(),
                    end=end, organic=net / begin, revenue=df.revenue.sum(), avg_aum=avg,
                    yield_bps=df.revenue.sum() * 10 / avg, run_rate=df.run_rate.sum(),
                    won_n=len(new), won_aum=sum(FUNDINGS[i][1] for i in new.id),
                    lost_n=len(lost), lost_aum=-sum(r.flows[MONTHS.index(r.term)] for r in lost.itertuples()),
                    clients=int((df.end > 0.0001).sum()))
    mi = {ln: line_stats(aum[aum.line == ln]) for ln in LINES}
    mi["Total"] = line_stats(aum)
    quarters = []
    for q, a, b in QUARTERS:
        d = dict(q=q, end={ln: sum(r.ends[b - 1] for r in aum[aum.line == ln].itertuples()) for ln in LINES},
                 net=sum(sum(r.flows[a:b]) for r in aum.itertuples()),
                 market=sum(sum(r.mkts[a:b]) for r in aum.itertuples()),
                 revenue=sum(sum(r.revs[a:b]) for r in aum.itertuples()))
        d["end_total"] = sum(d["end"].values())
        quarters.append(d)
    by_type = aum.groupby("type").revenue.sum().to_dict()
    top10 = aum.revenue.nlargest(10).sum() / aum.revenue.sum()
    sens = dict(base=aum.run_rate.sum(), up=aum.rr_up.sum(), down=aum.rr_down.sum())

    # ---------------- Onboarding cycle time
    rows = []
    for o in onboarding():
        prev, durs = o["signed"], []
        for d in o["stages"]:
            durs.append((d - prev).days if d else None)
            prev = d if d else prev
        done = o["stages"][-1] is not None
        current = "Funded" if done else STAGES[[d is None for d in o["stages"]].index(True)]
        total = (o["stages"][-1] - o["signed"]).days if done else None
        proj = sum(x * (1 - AUTOMATION[s]) for x, s in zip(durs, STAGES)) if done else None
        rows.append(dict(id=o["id"], line=o["line"], durs=durs, done=done, current=current, total=total,
                         age=(AS_OF - o["signed"]).days, within=(total <= P["OnboardTarget"]) if done else None,
                         proj=proj, proj_within=(proj <= P["OnboardTarget"]) if done else None))
    onb = pd.DataFrame(rows)
    comp = onb[onb.done]
    stage_avg = {s: pd.Series([r.durs[k] for r in onb.itertuples() if r.durs[k] is not None]).mean()
                 for k, s in enumerate(STAGES)}
    total_avg = sum(stage_avg.values())
    bottleneck = max(stage_avg, key=stage_avg.get)
    proj_avg = sum(v * (1 - AUTOMATION[s]) for s, v in stage_avg.items())
    onb_kpi = dict(cases=len(onb), completed=len(comp), in_progress=int((~onb.done).sum()),
                   avg_cycle=comp.total.mean(), within=comp.within.mean(), stage_avg=stage_avg,
                   bottleneck=bottleneck, bottleneck_share=stage_avg[bottleneck] / total_avg,
                   proj_avg=proj_avg, days_saved=total_avg - proj_avg, proj_within=comp.proj_within.mean(),
                   by_line={ln: comp[comp.line == ln].total.mean() for ln in LINES},
                   oldest_open=onb[~onb.done].age.max() if (~onb.done).any() else 0)

    # ---------------- Metadata reconciliation (contract record vs CRM vs billing)
    crm_d = {r["id"]: r for r in crm()}
    bil_d = {r["id"]: r for r in billing()}
    rows = []
    for r in aum.itertuples():
        expected = "Terminated" if pd.notna(r.term) else "Active"
        c, b = crm_d.get(r.id), bil_d.get(r.id)
        crm_line = "Match" if c and c["line"] == r.line else "Mismatch"
        crm_status = "Match" if c and c["status"] == expected else "Mismatch"
        in_bill = b is not None
        sched = ("Match" if b["schedule"] == r.schedule else "Mismatch") if in_bill else "Missing"
        bstat = ("Match" if b["status"] == expected else "Mismatch") if in_bill else "Missing"
        exceptions = (crm_line != "Match") + (crm_status != "Match") + (not in_bill) \
            + (in_bill and sched != "Match") + (in_bill and bstat != "Match")
        billed = annual_fee(r.end, b["schedule"]) if in_bill else 0
        impact = r.run_rate - billed
        rows.append(dict(id=r.id, crm_line=crm_line, crm_status=crm_status, in_billing="Yes" if in_bill else "No",
                         sched=sched, bill_status=bstat, exceptions=int(exceptions), billed=billed, impact=impact))
    rec = pd.DataFrame(rows)
    rec_kpi = dict(clients_with_exceptions=int((rec.exceptions > 0).sum()), exceptions=int(rec.exceptions.sum()),
                   integrity=(rec.exceptions == 0).mean(), under=rec.impact[rec.impact > 0.0001].sum(),
                   over=-rec.impact[rec.impact < -0.0001].sum())

    # ---------------- Entitlement review
    g = pd.DataFrame(grants())
    lvl = {n: i for i, n in enumerate(LEVEL_NAMES)}
    g["allowed"] = [LEVEL_NAMES[ROLES[r][SYSTEMS.index(s)]] for r, s in zip(g.role, g.system)]
    g["excess"] = ["Yes" if lvl[a] > lvl[b] else "No" for a, b in zip(g.level, g.allowed)]
    g["days"] = [(AS_OF - d).days for d in g.last_login]
    g["dormant"] = ["Yes" if d > P["DormantDays"] else "No" for d in g.days]
    g["leaver"] = ["Yes" if s == "Leaver" else "No" for s in g.status]
    oms_w = set(g[(g.system == SYSTEMS[0]) & (g.level == "Write")].user)
    bil_w = set(g[(g.system == SYSTEMS[2]) & (g.level == "Write")].user)
    g["sod"] = ["Yes" if u in oms_w and u in bil_w and s in (SYSTEMS[0], SYSTEMS[2]) else "No"
                for u, s in zip(g.user, g.system)]
    g["exception"] = ["Yes" if "Yes" in (a, b, c, d) else "No" for a, b, c, d in zip(g.excess, g.dormant, g.leaver, g.sod)]
    g["action"] = ["Remove (leaver)" if lv == "Yes" else "Separate duties" if sd == "Yes" else
                   f"Reduce to {al}" if ex == "Yes" else "Revoke (dormant)" if dm == "Yes" else ""
                   for lv, sd, ex, al, dm in zip(g.leaver, g.sod, g.excess, g.allowed, g.dormant)]
    ent_kpi = dict(grants=len(g), exceptions=int((g.exception == "Yes").sum()), excess=int((g.excess == "Yes").sum()),
                   dormant=int((g.dormant == "Yes").sum()), leaver=int((g.leaver == "Yes").sum()),
                   sod_users=len(oms_w & bil_w), users_affected=g[g.exception == "Yes"].user.nunique())

    # ---------------- Expense governance (FY2026, 9 months closed)
    rows = []
    mc = P["FYMonthsClosed"]
    for cat, bud, act in EXPENSES:
        ytd = sum(act[:mc])
        bytd = bud * mc / 12
        var = ytd - bytd
        fc = ytd + sum(act[mc - 3:mc]) / 3 * (12 - mc)
        pct = var / bytd
        rows.append(dict(category=cat, budget=bud, ytd=ytd, budget_ytd=bytd, variance=var, pct=pct,
                         flag="Over" if pct > P["ExpenseTolerance"] else "Under" if pct < -P["ExpenseTolerance"] else "On track",
                         forecast=fc, fc_var=fc - bud))
    exp = pd.DataFrame(rows)
    exp_kpi = dict(ytd=exp.ytd.sum(), budget_ytd=exp.budget_ytd.sum(), var=exp["variance"].sum(),
                   pct=exp["variance"].sum() / exp.budget_ytd.sum(), forecast=exp.forecast.sum(), budget=exp.budget.sum(),
                   fc_var=exp.forecast.sum() - exp.budget.sum(), over=int((exp.flag == "Over").sum()))

    t = mi["Total"]
    kpi = {
        "AUM, Sep-26 ($M)": t["end"],
        "AUM, Sep-25 ($M)": t["begin"],
        "AUM growth, 12 months": t["end"] / t["begin"] - 1,
        "Net flows, 12 months ($M)": t["net"],
        "Organic growth rate": t["organic"],
        "Market impact, 12 months ($M)": t["market"],
        "New mandates funded": t["won_n"],
        "New mandate AUM ($M)": t["won_aum"],
        "Mandates lost": t["lost_n"],
        "Lost mandate AUM ($M)": t["lost_aum"],
        "Fee revenue, 12 months ($000s)": t["revenue"],
        "Revenue yield (bps)": t["yield_bps"],
        "Run-rate revenue at Sep-26 AUM ($000s)": sens["base"],
        "Revenue change if markets -10% ($000s)": sens["down"] - sens["base"],
        "Q3-26 revenue vs Q2-26": quarters[3]["revenue"] / quarters[2]["revenue"] - 1,
        "Top-10 client share of revenue": top10,
        "Onboarding cases funded": onb_kpi["completed"],
        "Average onboarding cycle (days)": onb_kpi["avg_cycle"],
        "Funded within 45-day target": onb_kpi["within"],
        "Projected cycle after automation (days)": onb_kpi["proj_avg"],
        "Clients with metadata exceptions": rec_kpi["clients_with_exceptions"],
        "Client metadata integrity rate": rec_kpi["integrity"],
        "Annual revenue under-billed ($000s)": rec_kpi["under"],
        "Annual revenue over-billed ($000s)": rec_kpi["over"],
        "Entitlement exceptions": ent_kpi["exceptions"],
        "Expense variance YTD ($000s)": exp_kpi["var"],
        "Full-year expense forecast vs budget ($000s)": exp_kpi["fc_var"],
    }
    return dict(aum=aum, mi=mi, quarters=quarters, by_type=by_type, top10=top10, sens=sens, onb=onb, onb_kpi=onb_kpi,
                rec=rec, rec_kpi=rec_kpi, ent=g, ent_kpi=ent_kpi, exp=exp, exp_kpi=exp_kpi, kpi=kpi)


if __name__ == "__main__":
    pd.set_option("display.width", 220, "display.max_columns", 30)
    o = run()
    for k, v in o["kpi"].items():
        print(f"{k:45s} {v:,.3f}" if isinstance(v, float) else f"{k:45s} {v}")
    for ln, s in o["mi"].items():
        print(ln, {k: round(v, 1) if isinstance(v, float) else v for k, v in s.items()})
    for q in o["quarters"]:
        print(q["q"], round(q["end_total"]), round(q["net"]), round(q["market"]), round(q["revenue"]))
    print("stage avg", {k: round(v, 1) for k, v in o["onb_kpi"]["stage_avg"].items()}, o["onb_kpi"]["bottleneck"],
          round(o["onb_kpi"]["bottleneck_share"], 3), o["onb_kpi"]["in_progress"], o["onb_kpi"]["proj_within"],
          {k: round(v, 1) for k, v in o["onb_kpi"]["by_line"].items()})
    print(o["rec"][o["rec"].exceptions > 0].round(1).to_string())
    print(o["ent_kpi"])
    print(o["ent"][o["ent"].exception == "Yes"][["user", "role", "system", "level", "allowed", "days", "action"]])
    print(o["exp"].round(3).to_string())
    print(o["by_type"], o["sens"])
    print(o["aum"][["id", "aum", "end", "net", "revenue"]].round(1).to_string())
