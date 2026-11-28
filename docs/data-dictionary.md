# Data dictionary

All amounts are US dollars. Months are stored as the first day of the month. Fieldstone Software and all of its data are fictional.

## Raw extracts (`data/raw/`)

These are what the source systems would hand finance: a CRM, a billing system, an HR system, the general ledger and the budget.

### `customers.csv` (CRM / billing)
| Column | Meaning |
|---|---|
| `customer_id` | Unique customer key |
| `customer_name` | Made-up company name |
| `segment` | SMB, Mid-Market or Enterprise |
| `channel` | How the customer was sourced: Inbound, Outbound or Partner |
| `rep_id` | AE who closed the deal (blank for customers acquired before 2022) |
| `acquired_period` | Month the deal closed (the acquisition cohort) |
| `start_period` | First month of service and revenue (blank for customers acquired before 2022) |
| `billing` | `monthly` (SMB) or `annual` (billed 12 months up front) |

### `subscription_events.csv` (billing system)
One row per change in a customer's monthly recurring revenue (MRR).
| Column | Meaning |
|---|---|
| `customer_id` | Customer |
| `period` | Month the change takes effect |
| `event_type` | `opening` (book at January 2022), `new`, `expansion`, `contraction`, `churn` |
| `mrr_change` | Change in MRR. ARR = 12 x MRR |

### `invoices.csv` (billing system)
| Column | Meaning |
|---|---|
| `invoice_id`, `customer_id`, `period` | Invoice, customer, month issued |
| `amount` | Invoiced amount: one month for monthly plans, 12 months at the start or renewal of annual plans, the rest of the term for mid-term upsells |
| `billing` | `monthly` or `annual` |

### `opportunities.csv` (CRM)
| Column | Meaning |
|---|---|
| `opportunity_id`, `rep_id`, `segment`, `channel` | Deal and owner |
| `created_date`, `close_date` | Dates opened and closed (expected close for open deals) |
| `stage` | `Closed Won`, `Closed Lost` or `Open` (open pipeline at the end of October 2026) |
| `arr` | First-year contract value |
| `customer_id` | Customer created by a won deal |

### `sales_reps.csv` (HR / sales ops)
| Column | Meaning |
|---|---|
| `rep_id`, `segment` | Account executive and the segment they sell to |
| `hire_period`, `termination_period` | Employment dates (blank termination = still employed) |
| `planned_hire_period` | Month the hiring plan called for (blank for backfills) |
| `annual_quota` | New-ARR quota for a fully ramped AE |

### `employees.csv` (HR)
| Column | Meaning |
|---|---|
| `employee_id`, `role`, `department` | Departments: Sales, Marketing, Customer Success, Support, R&D, G&A |
| `hire_period`, `termination_period` | Employment dates |
| `current_salary` | Annual salary as of the last month employed (raises are each January) |
| `rep_id` | Link to `sales_reps` for AEs |

### `gl_journal.csv` (general ledger)
One row per journal line. Every entry (`je_id`) balances.
| Column | Meaning |
|---|---|
| `je_id`, `posting_date`, `period` | Journal entry, month-end posting date, month |
| `account_id` | See `accounts.csv` |
| `department` | Cost center for expense lines |
| `segment` | Customer segment for revenue, billing and commission lines |
| `debit`, `credit` | Amounts |
| `source` | `opening`, `billing`, `revenue`, `collections`, `payroll`, `commissions`, `commission_payout`, `partner_fees`, `vendor`, `ap_payments`, `financing` |
| `memo` | Description, e.g. `Programs Inbound` for marketing spend by channel |

### `accounts.csv` (chart of accounts)
1000 Cash, 1100 Accounts receivable, 2000 Accounts payable, 2100 Accrued commissions, 2200 Deferred revenue, 3000 Paid-in capital, 4000 Subscription revenue, 5000 Hosting, 5100 Support payroll, 6000 Salaries and wages, 6010 Payroll taxes and benefits, 6100 Sales commissions, 6200 Marketing programs, 6210 Partner referral fees, 6300 Software and tools, 6400 Rent and facilities, 6500 Professional fees, 6600 Travel.

### Budget (`budget_pnl.csv`, `budget_metrics.csv`, `budget_headcount.csv`)
The FY2026 budget, built in December 2025.
| File | Grain | Columns |
|---|---|---|
| `budget_pnl` | month x account x department | `amount` |
| `budget_metrics` | month x segment | `new_arr` (bookings), `expansion_arr`, `churn_contraction_arr`, `ending_arr`, `ae_count`, `ramped_ae_capacity` |
| `budget_headcount` | month x department | `headcount` |

### Plans (`ae_hiring_plan.csv`, `commission_plan.csv`)
The AE hiring plan with planned and actual start months; commission rates, accelerator and quotas by segment.

## Analysis tables (`data/marts/`)

Built by the SQL in `sql/`. The main ones:

| Table | Grain | What it holds |
|---|---|---|
| `arr_waterfall` | month x segment | Beginning ARR, new, expansion, contraction, churn, ending ARR |
| `arr_waterfall_yearly` | year x segment | The same by year, plus ending customers |
| `retention_ttm_rates` | month x segment (plus Total) | Trailing-12-month NRR, GRR, logo churn |
| `cohort_retention` | cohort quarter x months since start | Net dollar retention and logo retention |
| `income_statement_monthly`, `_yearly` | month / year | Functional P&L: revenue, cost of revenue, S&M, R&D, G&A, operating income, margins |
| `balance_sheet_monthly` | month | Cash, AR, AP, accrued commissions, deferred revenue, equity |
| `saas_scorecard_quarterly` | quarter | ARR, growth, margins, NRR, GRR, CAC payback, magic number, burn multiple, Rule of 40, ARR per employee |
| `rep_attainment_yearly`, `sales_capacity_yearly` | rep x year / segment x year | Bookings vs ramped quota; capacity in ramped AE-months |
| `funnel_yearly`, `pipeline_coverage` | segment x year / segment x month | Win rate, deal size, cycle; open pipeline vs budget |
| `unit_economics_channel`, `_segment` | year x channel / segment | CAC, payback, LTV, LTV to CAC |
| `bva_income_statement_ytd`, `bva_account_ytd` | line / account x department | FY2026 budget vs actual with favorable / unfavorable flags |
| `bookings_bva_ytd` | segment | Bookings variance split into capacity, late hiring and productivity |
| `payroll_bva_ytd` | department | Payroll variance split into headcount (volume) and cost per head (rate) |
| `commission_statement` | rep x quarter | Bookings, ramped quota, attainment, base commission, accelerator |
| `close_check_results` | check | The twelve month-end tie-outs and their results |
| `fc_arr`, `fc_pnl` | month (Nov, Dec 2026) x segment / account | The two forecast months: ARR roll-forward and P&L, with the basis of each line |
| `fc_backtest` | month (Nov, Dec 2025) | The forecast method run at the October 2025 close vs what happened |
| `fy2026_outlook` | line item | FY2026 latest estimate (10 actual + 2 forecast) vs budget |
| `q4_bookings_gap` | segment | Open pipeline, budget, expected bookings and the win rate needed to hit budget |

## Definitions

- **ARR**: annual recurring revenue in service, 12 x MRR. A deal counts from its first month of service.
- **Bookings / new ARR booked**: first-year contract value of deals won, by close month.
- **NRR (net revenue retention)**: what customers paying 12 months ago pay now, including expansion, divided by what they paid then.
- **GRR (gross revenue retention)**: the same, with each customer capped at what they paid 12 months ago, so it only measures losses.
- **Ramped quota**: annual quota / 12 x the AE's ramp (0% in the hire month, then 15%, 35%, 60%, 80%, then 100%).
- **CAC payback**: last quarter's Sales and Marketing cost / (this quarter's new and expansion ARR x gross margin) x 12, in months.
- **Magic number**: quarterly revenue increase x 4 / last quarter's sales and marketing expense.
- **Burn multiple**: cash burned / net new ARR.
- **Rule of 40**: year-over-year revenue growth + free cash flow margin.
- **LTV**: ARPA x gross margin x expected lifetime, where lifetime = 1 / (1 - GRR), capped at 5 years.
- **Functional P&L**: cost of revenue = hosting plus the Support department; customer success sits in sales and marketing; CAC uses only Sales and Marketing.
