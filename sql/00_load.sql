-- 00 Load: raw CSVs into typed tables, plus a month calendar.
-- Periods are stored as the first day of the month (DATE) so they sort and join cleanly.

CREATE OR REPLACE MACRO to_month(p) AS CAST(strptime(p || '-01', '%Y-%m-%d') AS DATE);

CREATE OR REPLACE TABLE accounts AS
SELECT CAST(account_id AS INTEGER) AS account_id, account_name, account_type, statement_section
FROM read_csv('data/raw/accounts.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE customers AS
SELECT customer_id, customer_name, segment, channel, rep_id,
       acquired_period,
       to_month(start_period) AS start_month,          -- NULL for customers acquired before 2022
       billing
FROM read_csv('data/raw/customers.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE subscription_events AS
SELECT customer_id, to_month(period) AS month, event_type, CAST(mrr_change AS DECIMAL(14, 2)) AS mrr_change
FROM read_csv('data/raw/subscription_events.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE invoices AS
SELECT invoice_id, customer_id, to_month(period) AS month, CAST(amount AS DECIMAL(14, 2)) AS amount, billing
FROM read_csv('data/raw/invoices.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE opportunities AS
SELECT opportunity_id, rep_id, segment, channel,
       CAST(created_date AS DATE) AS created_date, CAST(close_date AS DATE) AS close_date,
       date_trunc('month', CAST(close_date AS DATE)) AS close_month,
       stage, CAST(arr AS DECIMAL(14, 2)) AS arr, customer_id
FROM read_csv('data/raw/opportunities.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE sales_reps AS
SELECT rep_id, segment, to_month(hire_period) AS hire_month, to_month(termination_period) AS termination_month,
       to_month(planned_hire_period) AS planned_hire_month, CAST(annual_quota AS DECIMAL(14, 2)) AS annual_quota
FROM read_csv('data/raw/sales_reps.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE employees AS
SELECT employee_id, role, department, to_month(hire_period) AS hire_month, to_month(termination_period) AS termination_month,
       CAST(current_salary AS DECIMAL(14, 2)) AS current_salary, rep_id
FROM read_csv('data/raw/employees.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE gl_journal AS
SELECT je_id, CAST(posting_date AS DATE) AS posting_date, to_month(period) AS month, CAST(account_id AS INTEGER) AS account_id,
       department, segment, CAST(debit AS DECIMAL(16, 2)) AS debit, CAST(credit AS DECIMAL(16, 2)) AS credit, source, memo
FROM read_csv('data/raw/gl_journal.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE budget_pnl AS
SELECT to_month(period) AS month, CAST(account_id AS INTEGER) AS account_id, department, CAST(amount AS DECIMAL(16, 2)) AS amount
FROM read_csv('data/raw/budget_pnl.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE budget_metrics AS
SELECT to_month(period) AS month, segment,
       CAST(new_arr AS DOUBLE) AS new_arr, CAST(expansion_arr AS DOUBLE) AS expansion_arr,
       CAST(churn_contraction_arr AS DOUBLE) AS churn_contraction_arr, CAST(ending_arr AS DOUBLE) AS ending_arr,
       CAST(ae_count AS INTEGER) AS ae_count, CAST(ramped_ae_capacity AS DOUBLE) AS ramped_ae_capacity
FROM read_csv('data/raw/budget_metrics.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE budget_headcount AS
SELECT to_month(period) AS month, department, CAST(headcount AS INTEGER) AS headcount
FROM read_csv('data/raw/budget_headcount.csv', header = true, all_varchar = true);

CREATE OR REPLACE TABLE commission_plan AS
SELECT segment, CAST(commission_rate AS DOUBLE) AS commission_rate, CAST(accelerator AS DOUBLE) AS accelerator,
       CAST(annual_quota AS DOUBLE) AS annual_quota
FROM read_csv('data/raw/commission_plan.csv', header = true, all_varchar = true);

-- One row per month from January 2022 through the last closed month (October 2026).
CREATE OR REPLACE TABLE calendar AS
SELECT CAST(m AS DATE) AS month,
       year(m) AS fiscal_year,
       quarter(m) AS fiscal_quarter,
       year(m) || '-Q' || quarter(m) AS quarter_label,
       strftime(m, '%Y-%m') AS month_label
FROM generate_series(DATE '2022-01-01', (SELECT max(month) FROM gl_journal), INTERVAL 1 MONTH) AS g(m);

-- AE ramp schedule, matching the sales team's onboarding plan: productivity in months 0-4 after hire.
CREATE OR REPLACE MACRO ae_ramp(months_since_hire) AS
    CASE WHEN months_since_hire < 0 THEN 0.0
         WHEN months_since_hire = 0 THEN 0.0
         WHEN months_since_hire = 1 THEN 0.15
         WHEN months_since_hire = 2 THEN 0.35
         WHEN months_since_hire = 3 THEN 0.60
         WHEN months_since_hire = 4 THEN 0.80
         ELSE 1.0 END;
