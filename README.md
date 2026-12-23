# SaaS FP&A in SQL and Excel

**A software company missed its bookings budget by 23% but beat its operating income budget by $2.9M. Why, where will the year land, what should finance tell the CEO, and what should next year's plan look like?**

This project answers that the way an FP&A team at a SaaS company would. It builds the full set of SaaS metrics from raw data in SQL, explains every budget variance by its driver, forecasts where the year will land, and ends with recommendations: the ARR waterfall, net and gross retention, cohorts, CAC payback, LTV, rep productivity, budget vs actual, a backtested full-year forecast and commissions. A set of close checks ties everything back to a double-entry general ledger. Then a driver-based **FY2027 operating plan in Excel** turns those lessons into next year's numbers, with Base, Downside and Upside scenarios and a monthly **three-statement model**: P&L, balance sheet and cash flow, opening from the general ledger.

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
  - **Productivity, $2.0M, almost all Enterprise:** Enterprise reps reached 124% of quota in 2025 and 49% in 2026, against a 2022 to 2025 average of 100%. The budget wasn't the problem: it assumed 85%, below that average. Enterprise closes only 10 to 36 deals a year (22 so far in 2026), so a handful of slipped deals swings the whole segment.
- **The budget double-counted a price increase.** The budget expected $472K of SMB expansion; actual was $199K. The budget took its expansion rate from 2025, and 2025 included the one-time January 2025 price increase. A rate that includes a one-off event shouldn't be rolled forward.

### FY2026 full-year outlook (10 months actual + 2 months forecast)

| | Budget | Latest estimate | Variance |
|---|---|---|---|
| Revenue | $46.5M | $44.4M | -$2.1M (-4.6%) |
| Gross profit | $37.9M | $36.3M | -$1.6M (-4.3%) |
| Operating expenses | $47.2M | $41.7M | -$5.5M (-11.7%) |
| Operating income | -$9.3M | -$5.4M | +$3.9M better |
| New ARR booked | $18.1M | $13.3M | -$4.9M (-26.9%) |
| Ending ARR (December) | $56.0M | $50.2M | -$5.7M (-10.3%) |

How the November and December forecast is built ([`10_forecast.sql`](sql/10_forecast.sql)): bookings are open pipeline times each segment's trailing win rate; ARR rolls forward from the October close with deals already signed starting in November, and expansion and churn at each segment's trailing monthly rates; costs run at October's rate, with hosting following revenue and commissions and partner fees following bookings. **Backtested** at the October 2025 close, the same method forecast November and December 2025 revenue within 0.4% and 0.6%.

**Q4 bookings will miss unless win rates jump.** Open pipeline for November and December is $16.9M, four times the $4.2M left in the budget. But closing the budget would take win rates 1.3 to 1.8 times the trailing year's:

| Segment | Open pipeline | Budget (Nov and Dec) | Expected at trailing win rate | Win rate needed | Trailing win rate |
|---|---|---|---|---|---|
| Mid-Market | $6.1M | $1.9M | $1.1M | 32% | 18% |
| Enterprise | $8.4M | $1.6M | $0.9M | 19% | 11% |
| SMB | $2.5M | $0.8M | $0.6M | 31% | 24% |

### Recommendations for the CEO

1. **Guide the board to the latest estimate, not the budget.** Revenue lands about $2.1M short and December ARR about $5.7M short. The operating income beat is real but mostly unfilled roles, so don't present it as efficiency.
2. **Fix recruiting before adding sales headcount.** Late starts alone cost $1.1M of bookings this year. In the FY2027 plan, cost capacity on realistic start dates (planned month plus the 2 to 4 month slip seen in 2026), and open requisitions a quarter earlier.
3. **Run a deal-by-deal review of Enterprise pipeline.** Enterprise needs a 19% win rate in Q4 against 11% over the past year, and a typical deal is $93K to $185K of ARR (the middle half of 2025 and 2026 wins), so each slipped deal is visible in the total. A segment this lumpy should be forecast deal by deal and planned as a range, not a single number.
4. **Move marketing dollars from Inbound toward Partner.** Inbound costs are up about 50% annualized while its bookings grew about 8%, and its CAC payback is 27 months. Partner customers pay back in 19 months and keep 112% of their revenue.
5. **Budget recurring rates without one-time events.** The 2026 budget carried the January 2025 price increase into its expansion rate, overstating SMB expansion by $273K. Strip one-offs (price increases, unusually large churns) out of trailing rates before planning.

### FY2027 operating plan (Excel)

![FY2027 plan dashboard](docs/screenshots/excel_dashboard.png)

[`excel/Fieldstone_FY2027_Plan.xlsx`](excel/Fieldstone_FY2027_Plan.xlsx) starts where the FY2026 latest estimate ends and builds the five recommendations into next year. Every number is a live formula, and 38 checks tie it back to the SQL outputs and the general ledger.

| | FY2026 latest estimate | FY2027 plan (Base) | Change |
|---|---|---|---|
| New ARR booked | $13.3M | $20.7M | +56% |
| Ending ARR (December) | $50.2M | $71.6M | +43% |
| Revenue | $44.4M | $61.2M | +38% |
| Operating income | -$5.4M | -$7.1M | margin -12.1% to -11.6% |
| Headcount (December) | 219 | 309 | +90 |
| Free cash flow | -$1.5M | +$0.4M | +$1.9M |
| Deferred revenue (December) | $20.6M | $30.0M | +$9.4M |
| Ending cash (December) | $59.9M | $60.3M | +$0.4M |

- **Bookings grow because the 2026 hires are now fully ramped.** The plan has 423 ramped AE-months, against 258 in the first ten months of 2026. Even the Downside, with Enterprise back at 50% of quota, books $17.3M.
- **Capacity is planned on realistic start dates.** Each of the eight 2027 hires starts 3 months after its planned date, the delay seen in 2026, so requisitions are planned a quarter early.
- **Enterprise is planned as a range.** Base assumes 84% of quota (the 2022 to 2026 average), Downside 50%, Upside 100%. Enterprise bookings range from $4.6M to $9.5M, and December ARR from $67.3M to $73.8M.
- **Churn rates exclude the one-off.** Removing the Halvorsen churn cuts Enterprise's monthly churn rate from 0.80% to 0.38%. The January 2025 price increase falls outside the trailing window, so there was nothing to strip on expansion.
- **Marketing shifts toward Partner.** Moving 15% of the Inbound programs budget to Partner moves about $1.1M of bookings to Partner. That costs about $0.16M more in referral fees and keeps an estimated $0.2M more ARR a year later (Partner customers keep 112% of revenue, Inbound 92%).
- **The 2026 cost savings aren't banked.** Headcount returns to the company's planning ratios (R&D 63 to 96 people), so the operating loss grows to $7.1M while the margin improves slightly.
- **Cash beats operating income, and the balance sheet shows why.** The plan loses $7.1M but generates $0.4M of free cash flow. Mid-Market and Enterprise contracts are billed 12 months up front, so deferred revenue grows $9.4M (to $30.0M), while growing receivables absorb $2.7M.
- **Cash is seasonal even though the P&L isn't.** October is the largest renewal month (16% of annual-contract ARR). Those renewals are billed in October and mostly collected in November, so October free cash flow is -$2.1M, November +$1.6M, and cash bottoms at $58.4M in October.
- **Hiring late helps the P&L, not cash.** Each month an AE hire starts late improves FY2027 operating income by $19K net (about $37K of lower costs, less $18K of lost revenue), but costs $47K of FY2027 bookings and $44K of December ARR: capacity the plan doesn't recover later in the year. Free cash flow barely moves: starting all eight hires on time instead of 3 months late changes it by only about $31K, because the annual contracts those reps sign are billed up front and pay for their salaries. Another reason to fix recruiting first (recommendation 2).

![Scenario comparison](docs/screenshots/excel_scenarios.png)

| | Downside | Base | Upside |
|---|---|---|---|
| Enterprise attainment | 50% | 84% | 100% |
| AE hiring slip | 4 months | 3 months | 2 months |
| Churn vs normalized rates | 1.25x | 1.00x | 0.90x |
| Inbound programs moved to Partner | 0% | 15% | 30% |
| New ARR booked | $17.3M | $20.7M | $22.6M |
| Ending ARR (December) | $67.3M | $71.6M | $73.8M |
| Operating income | -$7.3M | -$7.1M | -$7.3M |
| Free cash flow | -$1.3M | +$0.4M | +$1.1M |
| Ending cash (December) | $58.5M | $60.3M | $60.9M |

Operating income barely moves across scenarios because headcount follows ARR: when bookings fall, hiring slows with them. The scenarios differ in ARR and cash, which is where the plan's risk sits: the $2.4M cash swing from Downside to Upside comes from billings, not costs.

**How the balance sheet is built.** It opens on the October 2026 ledger, rolled forward to December with the 10+2 forecast, and every working-capital line follows a rule that reproduces the ledger:

| Account | Rule | October 2026: rebuilt vs ledger |
|---|---|---|
| Deferred revenue | 562 annual contracts by renewal month: ARR x months of service prepaid / 12 | within $0.80 (customer MRR is stored to the cent; the calendar is calibrated to the cent) |
| Accounts receivable | Annual invoices collected 70% next month, 25% the month after, 5% the third; SMB by card in the month | exact |
| Accounts payable | Vendor costs paid the following month | within $0.02 |
| Accrued commissions | Commissions paid the following month | within $0.01 |

Payroll is paid in the month. Prepaid expenses, fixed assets, debt and interest aren't in Fieldstone's ledger, so they aren't in the plan either: net income equals operating income, and free cash flow equals operating cash flow. The balance sheet balances every month, and the cash flow statement (indirect method) lands on the same cash as receipts minus payments (direct method).

### Growth and retention

![ARR by segment](docs/charts/arr_by_segment.png)

![Net and gross revenue retention](docs/charts/retention.png)

- **Pricing, not product, moved net retention above 100%.** Net revenue retention sat around 96% through 2024 and crossed 100% after the January 2025 price increase. Gross retention never moved from about 90%. Customers didn't leave less; the ones who stayed paid more.
- **SMB is the weak segment.** SMB keeps 76% to 84% of its revenue a year (gross), against about 90% for Mid-Market and Enterprise. Its LTV to CAC is 2.5x, below the 3x rule of thumb.
- **One customer moves the Enterprise numbers.** Fieldstone's largest customer ($865K ARR, up from $620K in 2022) left at its August 2026 renewal, pulling company gross retention down to 88.5%.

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

Each file answers one set of questions and builds on the ones before it. DuckDB runs all eleven in a few seconds.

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
| [`10_forecast.sql`](sql/10_forecast.sql) | FY2026 latest estimate (10+2): pipeline-based bookings, ARR roll-forward, cost run rates, a backtest of the method, and the win rates Q4 would need |

Techniques used: window functions (running ARR, lags for year-over-year and payback), self-joins for trailing-12-month retention, `GROUPING SETS`, `FILTER` aggregates, scalar and table macros (the forecast is a table macro, so it can be rerun as of any close for the backtest), and variance decompositions that add up exactly.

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

## The Excel plan

One workbook, one Assumptions tab, monthly columns January to December 2027 plus the full year. Blue cells are inputs, black are formulas, green are links between tabs. Nothing is pasted except the starting values, each labelled with the file it came from.

| Tab | What it does |
|---|---|
| Dashboard | FY2027 plan vs FY2026 latest estimate, six sentences on what the plan shows (written by formulas, so they update), five charts |
| Scenarios | The scenario switch, four levers, a live What-If Data Table comparing all three scenarios, and a second one for the cost of hiring delay (0 to 3 months) |
| Assumptions | Quotas, ramp, attainment, retention rates with one-offs removed, cost drivers, headcount ratios, the 2027 AE hiring plan |
| Starting Point | Where FY2026 lands: December 2026 ARR, headcount and salaries, the AE roster, cost run rates, history used to set the assumptions, and the opening balance sheet (the October 2026 ledger rolled forward to December) |
| Sales Capacity | Every AE's ramp month by month (`INDEX` on months since start), ramped quota, attainment and seasonality to bookings by segment |
| ARR | Waterfall by segment: deals start the month after they close, expansion and churn at normalized rates, revenue = one month of ARR |
| Headcount | Roles follow the company's ARR planning ratios and are filled at half the gap a month; sales support scales with AEs |
| P&L | 28 account lines by department (headcount x loaded salary, per-head costs, hosting, programs, commissions, partner fees) and the functional P&L |
| Commissions | Base rate on every booking plus a 1.5x accelerator above quarterly quota, with a floor from actual payouts because reps beat their own quotas even when the team misses |
| Billings | Annual contracts by renewal month: renewals, new contracts and co-termed expansion billed, deferred revenue, collections and receivables |
| Balance Sheet | Cash, receivables, payables, accrued commissions, deferred revenue, paid-in capital and retained earnings, every month |
| Cash Flow | Indirect cash flow statement, proved by cash received and paid (direct method), and a bridge from operating income to free cash flow |
| Metrics | ARR growth, NRR, GRR, gross margin, CAC payback, magic number, Rule of 40, burn multiple, cash and deferred revenue |
| Checks | 38 tie-outs: waterfalls bridge, the plan starts at the FY2026 forecast, the P&L sums, drivers reproduce the December 2026 run rate, the October 2026 rebuild matches the ledger, deferred revenue rolls forward, the balance sheet balances, indirect cash flow = direct, scenarios recompute. All OK |

[`excel/build_plan.py`](excel/build_plan.py) writes the layout, the starting values and the formulas, so the plan can be refreshed after a rebuild of the data. Excel computes every number.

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
.venv/bin/python excel/build_plan.py excel/new_plan.xlsx   # lay out a fresh FY2027 workbook from data/marts/ (add --shell to leave Sales Capacity and Commissions blank)
```

Open [`excel/Fieldstone_FY2027_Plan.xlsx`](excel/Fieldstone_FY2027_Plan.xlsx) in Excel to use the plan: pick a scenario on the Scenarios tab and every tab recalculates.

The raw extracts are in [`data/raw/`](data/raw/) and every analysis table is in [`data/marts/`](data/marts/), so you can browse the results without running anything. Column definitions are in [`docs/data-dictionary.md`](docs/data-dictionary.md).

## Tools

SQL (DuckDB), Excel (driver-based plan, scenario Data Table, charts), Python (pandas and NumPy for the simulation, matplotlib for the charts, openpyxl to lay out the workbook).

Companion projects: [Power BI: Forecast vs Actual](https://github.com/rilozano2/powerbi-forecast-vs-actual), driver-based forecasts and rolling reforecasts for 15 public companies; and [Market Desk](https://github.com/rilozano2/market-desk), a live market dashboard.
