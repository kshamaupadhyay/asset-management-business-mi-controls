# Asset Management Business MI & Operating Controls

**Portfolio project | Business management / COO analytics for an asset manager**

An Excel model and a leadership deck for the business unit COO team of **Crestmark Multi-Asset Solutions**, a fictional multi-asset and OCIO platform with $64B in AUM across three business lines: OCIO, Wealth Model Portfolios and Institutional Mandates. It covers the recurring work of a COO analyst:

- **Management information:** AUM roll-forward, gross and net flows, organic growth, market impact, new and lost mandates, by business line and quarter.
- **Fee and revenue model:** tiered management fee schedules applied to monthly average AUM, revenue yield in bps, run-rate revenue, sensitivity to a ±10% market move, and client concentration.
- **Operational efficiency:** stage-by-stage cycle time for 24 portfolio onboardings, the bottleneck stage, and the impact of a proposed automation programme.
- **Data integrity:** a three-way reconciliation of client metadata between the contract record, the CRM and the billing system, with the fee impact of every billing error.
- **Governance, risk and controls:** a quarterly entitlement review covering excess access against a role matrix, dormant access, leavers and segregation of duties.
- **Expense governance:** non-compensation budget vs actual, variance flags and a full-year forecast.
- **Leadership reporting:** a 27-KPI dashboard and a 7-slide business review deck with decisions requested.

Every number in the workbook is a live Excel formula driven by the input sheets. A separate Python implementation recalculates every output, and a script checks that the two agree.

> **Illustrative data.** Crestmark, its clients, people, systems and all figures are fictional. Flows, onboarding dates and access logs are generated from a fixed seed (`tools/assumptions.py`) around designed events. AUM and flows are in $ millions; revenue and expenses are in $ thousands.

📥 **[Download the workbook](model/Asset_Management_MI_Controls.xlsx)** · 📊 **[Leadership deck (PowerPoint)](docs/MAS_Business_Review_Q3-26.pptx)** · **[PDF](docs/MAS_Business_Review_Q3-26.pdf)**

---

## Findings (trailing 12 months to September 30, 2026)

| Business line | AUM Sep-25 | Net flows | Market | AUM Sep-26 | Organic growth | Fee revenue | Yield |
|---|---|---|---|---|---|---|---|
| OCIO | $27.0B | +$2.3B | +$1.5B | $30.7B | +8.4% | $71.9M | 25.4 bps |
| Wealth Model Portfolios | $10.9B | +$1.8B | +$0.8B | $13.5B | +17.0% | $10.7M | 8.7 bps |
| Institutional Mandates | $20.7B | −$1.4B | +$0.8B | $20.2B | −6.6% | $26.7M | 12.8 bps |
| **Total** | **$58.6B** | **+$2.7B** | **+$3.1B** | **$64.4B** | **+4.7%** | **$109.3M** | **17.8 bps** |

**Growth.** AUM rose 10%. Four new mandates added $4.85B, and two terminations (an endowment in March and a public pension in July) took out $3.3B. Wealth platforms are the fastest-growing line, but they earn under 9 bps. OCIO earns 66% of revenue. Institutional Mandates are in net outflow, including a $450M sovereign withdrawal.

**Revenue.** Q3-26 fee revenue was up 4.9% on Q2. Run-rate revenue at September AUM is $114.8M a year. A 10% market fall would cut it by $9.1M; tiered fees make the impact less than proportional. The top 10 clients generate 57% of revenue.

**Onboarding.** Portfolios take 35 days on average from mandate signature to funding, and 18% miss the 45-day target. OCIO onboardings average 45 days. Custody account opening is the bottleneck at 13 days, 37% of cycle time. The proposed changes would save about 12 days per onboarding and bring every case inside the target:

- digital custody account opening
- KYC pre-filled from the CRM
- e-signed standard IMAs
- automated role-based system set-up

**Data integrity: 9 of 40 client records (22.5%) disagree across systems.**

- A new OCIO client funded in July was **never set up in billing**: **$5.8M a year** of contracted fees is not being billed.
- **Four fee schedules are mis-coded** in billing. Two under-bill ($1.5M a year). Two over-bill ($1.7M a year), which creates a client remediation obligation.
- Two clients have the wrong business line in the CRM, which mis-states business line MI. Two terminated clients still show as active: one in the CRM and one in billing.

**Entitlements.** 13 exceptions in 56 grants, affecting 10 users:

- 2 leavers with live access (4 grants)
- 4 grants above the role matrix
- 4 dormant grants (unused for 90+ days)
- 1 trader with write access to both trading and billing, a segregation-of-duties conflict

**Expenses.** Non-compensation spend is $446K (3.0%) over budget YTD. The overrun comes from consultants (+20%) and market data (+6%). On the current run rate the full year finishes $745K over budget.

The deck closes with four decisions for leadership:
1. Set up and back-bill the unbilled mandate.
2. Remediate the over-billed clients and fix all 4 fee codes.
3. Fund an onboarding automation pilot.
4. Cap consultant spend and renegotiate market data contracts.

## Workbook structure

| Sheet | What it does |
|---|---|
| **Cover** | Purpose, how to update, units, conventions, sheet guide |
| **Dashboard** | 27 KPIs; charts of AUM by business line, quarterly revenue and onboarding days by stage |
| **Business MI** | AUM roll-forward, inflows and outflows, organic growth, revenue, average AUM, yield, run-rate revenue, new and lost mandates by business line; quarterly trend; revenue by client type; top-10 concentration; market sensitivity |
| **Inputs** | Reporting date, onboarding target, dormancy threshold, expense tolerance, market shock, month list, automation scenario, access levels (named ranges) |
| **Fee Schedules** | Six tiered fee schedules (breakpoints and bps) |
| **Returns** | Monthly returns for four strategies |
| **Clients** | 40-client contract master: business line, type, strategy, fee schedule, starting AUM, termination month |
| **Flows** | Monthly net flows by client |
| **AUM** | Client × month roll-forward (market impact, flows, termination redemptions), monthly tiered fee revenue, run-rate fees under ±10% markets |
| **Onboarding** | 24 onboardings: stage dates, days per stage, cycle time vs target, current stage, projected cycle after automation; stage summary and bottleneck |
| **CRM Extract / Billing Extract** | Client records as held in each system |
| **Metadata Recon** | Contract vs CRM vs billing checks for business line, status and fee schedule; billed vs contracted fee impact |
| **Role Matrix / Entitlements** | Allowed access by role; 56 grants tested for excess, dormant, leaver and SoD exceptions, with a recommended action |
| **Expenses** | FY2026 budget vs actual by category, variance status, full-year forecast |
| **Checks** | 12 integrity checks rolled up to one ALL CHECKS PASS cell |

## Methodology

- **AUM roll-forward:** ending AUM = prior AUM + market impact (prior AUM × strategy return) + net flows. A terminated mandate redeems its full balance in its termination month.
- **Organic growth:** net flows ÷ beginning AUM. **Revenue yield:** 12-month fee revenue ÷ average AUM (13-point average).
- **Fees:** tiered schedules are applied to average monthly AUM. For example, OCIO-A charges 30 bps on the first $1B, 22 bps from $1–3B, and 15 bps above $3B. Run-rate revenue applies the schedule to September AUM.
- **Onboarding:** five sequential stages (legal documents, custody account, KYC/AML, systems and entitlements, funding). The bottleneck is the stage with the highest average days. The automation scenario cuts each stage by the reduction set on Inputs.
- **Metadata reconciliation:** the contract record is the golden source. Each client is checked for CRM business line, CRM status, presence in billing, billing fee schedule and billing status. Fee impact = contracted fee minus billed fee on September AUM.
- **Entitlements:**
  - *Excess:* access granted is above the role matrix.
  - *Dormant:* not used for 90 days or more.
  - *Leaver:* access is still live for someone who has left.
  - *SoD conflict:* write access to both order management and billing.
- **Expenses:** YTD budget = annual budget × 9/12. Full-year forecast = YTD actual + last-3-month average × 3. Variances over ±5% are flagged.

## Verification

`tools/reference_model.py` is an independent pandas implementation of every calculation. `tools/recalc_and_verify.sh` recalculates the workbook headless in LibreOffice and compares 2,553 values:

- every client's monthly AUM and revenue
- business line and quarterly MI
- revenue by client type
- every onboarding case and stage
- every reconciliation and entitlement row
- expenses, dashboard KPIs and the Checks sheet

```
Values compared: 2553  Checks sheet: ALL CHECKS PASS
ALL MATCH
```

`tools/build_deck.py` builds the leadership deck from the same reference model, with native PowerPoint charts and tables.

## Reproduce

```bash
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
(cd tools && ../.venv/bin/python build_workbook.py)    # writes the workbook
(cd tools && ../.venv/bin/python reference_model.py)   # Python results
(cd tools && ../.venv/bin/python build_deck.py)        # writes the leadership deck
tools/recalc_and_verify.sh                             # needs LibreOffice
```

---

Built by [Kshama Upadhyay](https://github.com/kshamaupadhyay).
