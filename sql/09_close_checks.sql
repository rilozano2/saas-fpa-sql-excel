-- 09 Close checks: the tie-outs a controller runs before signing off on a month. Every check must pass.
-- tolerance is in dollars; rounding to the cent on 78,000 ledger lines leaves a few dollars at most.

CREATE OR REPLACE TABLE close_checks AS
WITH
je AS (SELECT je_id, sum(debit) - sum(credit) AS diff FROM gl_journal GROUP BY 1),
tb AS (SELECT sum(debit) - sum(credit) AS diff FROM gl_journal),
bs AS (SELECT max(abs(total_assets - total_liabilities - total_equity)) AS diff FROM balance_sheet_monthly),
rev AS (
    SELECT max(abs(g.revenue - s.mrr)) AS diff
    FROM (SELECT month, sum(amount) AS revenue FROM gl_lines WHERE account_id = 4000 GROUP BY 1) g
    JOIN (SELECT month, sum(mrr) AS mrr FROM customer_mrr GROUP BY 1) s USING (month)
),
billing AS (
    SELECT (SELECT sum(debit) FROM gl_journal WHERE account_id = 1100 AND source = 'billing') - (SELECT sum(amount) FROM invoices) AS diff
),
deferred AS (
    -- Opening deferred revenue + everything invoiced - everything recognized = deferred revenue on the ledger.
    SELECT (SELECT sum(credit) FROM gl_journal WHERE source = 'opening' AND account_id = 2200)
         + (SELECT sum(amount) FROM invoices)
         - (SELECT sum(mrr) FROM customer_mrr)
         - (SELECT deferred_revenue FROM balance_sheet_monthly ORDER BY month DESC LIMIT 1) AS diff
),
bridge AS (SELECT max(abs(beginning_arr + net_new_arr - ending_arr)) AS diff FROM arr_waterfall),
arr_mrr AS (
    SELECT max(abs(a.ending_arr - 12 * m.mrr)) AS diff
    FROM arr_monthly a JOIN (SELECT month, sum(mrr) AS mrr FROM customer_mrr GROUP BY 1) m USING (month)
),
bookings_start AS (
    -- Every deal booked in a month shows up as new MRR the following month (for deals starting by October 2026).
    SELECT abs((SELECT sum(arr) FROM opportunities WHERE stage = 'Closed Won' AND close_month < (SELECT max(month) FROM calendar))
             - 12 * (SELECT sum(mrr_change) FROM subscription_events WHERE event_type = 'new')) AS diff
),
comm AS (SELECT max(abs(difference)) AS diff FROM commission_tieout_quarterly),
payroll AS (
    -- October 2026 salaries on the ledger = active employees' current salaries / 12.
    SELECT abs((SELECT sum(amount) FROM gl_lines WHERE account_id IN (5100, 6000) AND month = (SELECT max(month) FROM calendar))
             - (SELECT sum(current_salary) / 12 FROM employees
                WHERE hire_month <= (SELECT max(month) FROM calendar)
                  AND (termination_month IS NULL OR termination_month > (SELECT max(month) FROM calendar)))) AS diff
),
cash AS (SELECT min(cash) AS low FROM balance_sheet_monthly)
SELECT * FROM (VALUES
    ('Every journal entry balances',                         (SELECT count(*) FROM je WHERE abs(diff) > 0.01), 0.0),
    ('Trial balance nets to zero',                           (SELECT abs(diff) FROM tb), 5.0),
    ('Balance sheet balances every month',                   (SELECT diff FROM bs), 5.0),
    ('Ledger revenue = MRR schedule, every month',           (SELECT diff FROM rev), 5.0),
    ('Ledger billings = invoice register',                   (SELECT abs(diff) FROM billing), 5.0),
    ('Deferred revenue rolls forward to the ledger',         (SELECT abs(diff) FROM deferred), 25.0),
    ('ARR waterfall bridges every month and segment',        (SELECT diff FROM bridge), 1.0),
    ('Ending ARR = 12 x MRR, every month',                   (SELECT diff FROM arr_mrr), 1.0),
    ('Bookings become new MRR the following month',          (SELECT diff FROM bookings_start), 25.0),
    ('Recalculated commissions = ledger, every quarter',     (SELECT diff FROM comm), 5.0),
    ('October payroll = active employees x salary / 12',     (SELECT diff FROM payroll), 5.0),
    ('Cash never goes negative (largest month-end shortfall)', (SELECT greatest(-low, 0) FROM cash), 0.0)
) AS t(check_name, measured, tolerance);

CREATE OR REPLACE TABLE close_check_results AS
SELECT check_name, measured, tolerance,
       CASE WHEN measured <= tolerance THEN 'PASS' ELSE 'FAIL' END AS status
FROM close_checks;
