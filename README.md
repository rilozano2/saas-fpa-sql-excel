# SaaS FP&A in SQL: ARR, retention, unit economics and budget vs actual

**A software company missed its bookings budget by 23% but beat its operating income budget by $2.9M. Why, and what should finance tell the CEO?**

This project answers that the way an FP&A team at a SaaS company would. It builds the full set of SaaS metrics from raw data in SQL, then explains every budget variance by its driver: the ARR waterfall, net and gross retention, cohorts, CAC payback, LTV, rep productivity, budget vs actual and commissions. A set of close checks ties everything back to a double-entry general ledger.

The company, **Fieldstone Software**, is made up. Public companies don't publish their general ledger, CRM, headcount or budget, and those are exactly what FP&A works with day to day. So the data is simulated from one causal chain, and the numbers reconcile the way a real company's books do (see [How the data is built](#how-the-data-is-built)).

## Fieldstone at a glance

| | FY2022 | FY2023 | FY2024 | FY2025 | FY2026 (Jan to Oct) |
|---|---|---|---|---|---|
| Ending ARR | $8.5M | $15.9M | $22.4M | $36.5M | $47.8M |
| Revenue | $6.4M | $12.2M | $19.3M | $29.6M | $36.1M |
| Gross margin | 73.8% | 78.4% | 80.2% | 81.4% | 81.6% |
| Operating margin | -107.7% | -54.2% | -31.6% | -22.1% | -13.3% |
| Customers | 283 | 456 | 637 | 927 | 1,211 |

A B2B software company selling to three segments (SMB, Mid-Market and Enterprise) through three channels (Inbound, Outbound and Partner). SMB pays monthly; Mid-Market and Enterprise sign annual contracts billed up front.

## What the analysis found

### FY2026 budget vs actual (January to October)

![Operating income bridge](docs/charts/opinc_bridge_fy2026.png)

- **Missed on growth, beat on profit.** Revenue came in $1.2M (3.3%) under budget. Every cost line came in under too, so the operating loss was $4.8M against a budgeted $7.7M: $2.9M better.
- **Most of the cost savings is headcount, not discipline.** Payroll ran $3.2M under budget: $2.4M from having fewer people than planned (R&D averaged 63 people against 69 budgeted after a July hiring freeze) and $0.9M from new hires costing less than the average employee the budget assumed. A beat built on unfilled roles isn't repeatable, and it slows the roadmap.

![Bookings bridge](docs/charts/bookings_bridge_fy2026.png)

- **Bookings missed by $3.3M (23%), and the miss has two different causes.**
  - **Capacity, $1.2M:** every 2026 sales hire started 2 to 4 months late. Measured in ramped AE-months, the late starts alone cost $1.1M of bookings. That's a recruiting problem.
  - **Productivity, $2.0M, almost all Enterprise:** Enterprise reps reached 124% of quota in 2025 and 49% in 2026. Enterprise closes only 10 to 36 deals a year (36 in 2025, 22 so far in 2026), so a few slipped deals swing the whole segment. The budget treated a record year as the new normal.
- **The budget double-counted a price increase.** The budget expected $472K of SMB expansion; actual was $199K. The budget took its expansion rate from 2025, and 2025 included the one-time January 2025 price increase. A rate that includes a one-off event shouldn't be rolled forward.
- **Q4 will miss too unless something changes.** Open pipeline for November and December is $16.9M, four times the remaining $4.2M of budgeted bookings. At each segment's trailing win rate, it's worth about $2.6M, or 62% of budget.

### Growth and retention

![ARR by segment](docs/charts/arr_by_segment.png)

![Net and gross revenue retention](docs/charts/retention.png)

- **Pricing, not product, moved net retention above 100%.** Net revenue retention sat around 96% through 2024 and crossed 100% after the January 2025 price increase. Gross retention never moved from about 90%. Customers didn't leave less; the ones who stayed paid more.
- **SMB is the weak segment.** SMB keeps 76% to 84% of its revenue a year (gross), against about 90% for Mid-Market and Enterprise. Its LTV to CAC is 2.5x, below the 3x rule of thumb.
- **One customer moves the Enterprise numbers.** Fieldstone's largest customer ($620K ARR) left at its August 2026 renewal, pulling company gross retention down to 88.5%.

![Cohort retention](docs/charts/cohort_retention.png)

### Unit economics

![Channel economics](docs/charts/channel_economics.png)

- **Inbound is the most expensive way to win a customer, and getting worse.** Its CAC payback stretched to 27 months in 2026. Annualized, Inbound acquisition cost is running about 50% above 2025 while Inbound bookings are up only about 8%. Outbound pays back in 15.
- **Partner customers are the best customers.** They keep 112% of their revenue a year, against 92% for Inbound. Partner referral fees (15% of first-year contract value) are worth it.

### SaaS scorecard

| | Q4 2024 | Q4 2025 | Q3 2026 |
|---|---|---|---|
| Net revenue retention (TTM) | 96.1% | 103.6% | 102.0% |
| Gross revenue retention (TTM) | 90.9% | 91.1% | 89.9% |
| CAC payback (months) | 12.0 | 9.8 | 17.6 |
| Magic number | 0.81 | 1.00 | 0.55 |
| Rule of 40 (revenue growth + FCF margin) | 36% | 61% | 37% |

The full quarterly scorecard is [`data/marts/saas_scorecard_quarterly.csv`](data/marts/saas_scorecard_quarterly.csv).

## The SQL

Each file answers one set of questions, and builds on the ones before it. DuckDB runs the whole set in a few seconds.

| File | Questions it answers |
|---|---|
| [`00_load.sql`](sql/00_load.sql) | Typed tables from the raw extracts; month calendar; AE ramp schedule |
| [`01_arr.sql`](sql/01_arr.sql) | MRR per customer per month; ARR waterfall (new, expansion, contraction, churn) by segment, monthly and yearly |
| [`02_retention.sql`](sql/02_retention.sql) | Trailing-12-month net and gross revenue retention and logo churn; acquisition cohorts |
| [`03_financials.sql`](sql/03_financials.sql) | P&L by account and by function from the general ledger; balance sheet; free cash flow |
| [`04_saas_metrics.sql`](sql/04_saas_metrics.sql) | Quarterly scorecard: growth, margins, NRR, GRR, CAC payback, magic number, burn multiple, Rule of 40, ARR per employee |
| [`05_sales.sql`](sql/05_sales.sql) | Bookings; quota attainment against ramped quota; team capacity; win rates and sales cycles; pipeline coverage |
| [`06_unit_economics.sql`](sql/06_unit_economics.sql) | CAC, payback, LTV and LTV to CAC by channel and segment, with the cost allocation spelled out |
| [`07_budget_vs_actual.sql`](sql/07_budget_vs_actual.sql) | Variance by account, department and function; bookings variance split into capacity, late hiring and productivity; payroll variance split into headcount and cost per head |
| [`08_commissions.sql`](sql/08_commissions.sql) | Every rep's commission recalculated from the plan (base rate plus a quarterly accelerator) and tied to the ledger |
| [`09_close_checks.sql`](sql/09_close_checks.sql) | Month-end tie-outs (below) |

Techniques used: window functions (running ARR, lags for year-over-year and payback), self-joins for trailing-12-month retention, `GROUPING SETS`, `FILTER` aggregates, macros, and variance decompositions that add up exactly.

### Close checks

The build stops if any of these fail. All twelve pass:

| Check | Result |
|---|---|
| Every journal entry balances | 0 unbalanced entries |
| Trial balance nets to zero | $0.00 |
| Balance sheet balances, every month | $0.00 |
| Ledger revenue = MRR schedule, every month | within $0.19 |
| Ledger billings = invoice register | $0.00 |
| Deferred revenue rolls forward (opening + invoiced - recognized = ledger) | within $3.29 |
| ARR waterfall bridges, every month and segment | $0.00 |
| Ending ARR = 12 x MRR, every month | $0.00 |
| Deals booked become new MRR the following month | within $0.44 |
| Recalculated commissions = ledger, every quarter | within $0.01 |
| October payroll = active employees x salary / 12 | $0.00 |
| Cash never goes negative | $0 shortfall |

The cent-level differences are rounding on 48,000 ledger lines.

## How the data is built

[`generate/generate_data.py`](generate/generate_data.py) simulates the company month by month from January 2022 through October 2026, using one chain of cause and effect:

1. **Sales reps** are hired on a plan, ramp over five months, close deals against quota and sometimes leave.
2. **Opportunities** are won or lost at each segment's win rate, with realistic deal sizes and sales cycles.
3. **Customers** start service the month after signing, then expand, contract, renew or churn.
4. **Billing** follows the contract: monthly for SMB, annual up front for Mid-Market and Enterprise, with mid-term upsells billed for the rest of the term.
5. **Every dollar is posted to a double-entry general ledger:** invoices, revenue recognition out of deferred revenue, collections, payroll, commission accruals with quarterly true-ups, vendor bills and payments, and a Series B round.
6. **The FY2026 budget** is built the way FP&A would build it in December 2025: the hiring plan on its planned dates, ramped quota at the team's historical 85% attainment, FY2025 retention rates, headcount from planning ratios, and the same cost drivers. Nothing from 2026 leaks in.

**What was built in, and what the analysis found on its own.** Six events were written into the simulation so the analysis has something real to find: the 2023 buyer slowdown, the 2025 price increase, late 2026 sales hires, the largest customer's churn, an R&D hiring freeze, and a marketing campaign that slipped from Q1 to Q2. The SQL never reads those settings; it has to find them in the data. Two findings were not planted. The Enterprise productivity collapse is random variation in a segment with few, large deals. The double-counted price increase is a genuine flaw in how the budget logic set its expansion rate, which is exactly the kind of mistake budget reviews exist to catch.

The data is seeded, so every run produces identical files.

## Run it

```bash
python3 -m venv .venv
.venv/bin/pip install -r requirements.txt
.venv/bin/python build.py      # generate the data, run all SQL, run the close checks, export data/marts/
.venv/bin/python charts.py     # redraw the charts in docs/charts/
```

The raw extracts are in [`data/raw/`](data/raw/) and every analysis table is in [`data/marts/`](data/marts/), so you can browse the results without running anything. Column definitions are in [`docs/data-dictionary.md`](docs/data-dictionary.md).

## Tools

SQL (DuckDB), Python (pandas and NumPy for the simulation, matplotlib for the charts).

Companion projects: [Power BI: Forecast vs Actual](https://github.com/rilozano2/powerbi-forecast-vs-actual), driver-based forecasts and rolling reforecasts for 15 public companies; and [Market Desk](https://github.com/rilozano2/market-desk), a live market dashboard.
