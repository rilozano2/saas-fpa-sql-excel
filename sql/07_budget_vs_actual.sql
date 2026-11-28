-- 07 Budget vs actual: FY2026 year to date (January to October), with each variance explained by its driver.

CREATE OR REPLACE TABLE ytd_window AS
SELECT DATE '2026-01-01' AS ytd_start, (SELECT max(month) FROM calendar) AS ytd_end;

-- Same functional mapping as the actuals (03_financials.sql), applied to budget lines.
CREATE OR REPLACE TABLE budget_lines AS
SELECT b.month, b.account_id, a.account_name, a.account_type, b.department, b.amount,
       CASE WHEN a.account_type = 'Revenue' THEN 'Revenue'
            WHEN b.account_id IN (5000, 5100) OR b.department = 'Support' THEN 'Cost of revenue'
            WHEN b.department IN ('Sales', 'Marketing', 'Customer Success') THEN 'Sales and marketing'
            WHEN b.department = 'R&D' THEN 'Research and development'
            WHEN b.department = 'G&A' THEN 'General and administrative'
       END AS pnl_function
FROM budget_pnl b JOIN accounts a USING (account_id);

-- ---- P&L variance by account and department
CREATE OR REPLACE TABLE bva_account_ytd AS
WITH act AS (
    SELECT account_id, account_name, department, pnl_function, sum(amount) AS actual
    FROM pnl_detail, ytd_window WHERE month BETWEEN ytd_start AND ytd_end GROUP BY ALL
),
bud AS (
    SELECT account_id, account_name, department, pnl_function, sum(amount) AS budget
    FROM budget_lines, ytd_window WHERE month BETWEEN ytd_start AND ytd_end GROUP BY ALL
)
SELECT coalesce(a.pnl_function, b.pnl_function) AS pnl_function,
       coalesce(a.account_id, b.account_id) AS account_id, coalesce(a.account_name, b.account_name) AS account_name,
       coalesce(a.department, b.department) AS department,
       coalesce(b.budget, 0) AS budget, coalesce(a.actual, 0) AS actual,
       coalesce(a.actual, 0) - coalesce(b.budget, 0) AS variance,
       (coalesce(a.actual, 0) - coalesce(b.budget, 0)) / nullif(b.budget, 0) AS variance_pct,
       -- Revenue above budget is favorable; costs above budget are not.
       CASE WHEN coalesce(a.actual, 0) = coalesce(b.budget, 0) THEN 'On budget'
            WHEN (coalesce(a.pnl_function, b.pnl_function) = 'Revenue') = (coalesce(a.actual, 0) > coalesce(b.budget, 0)) THEN 'Favorable'
            ELSE 'Unfavorable' END AS flag
FROM act a FULL JOIN bud b ON a.account_id = b.account_id AND a.department IS NOT DISTINCT FROM b.department
ORDER BY account_id, department;

-- ---- Functional P&L variance (monthly and year to date)
CREATE OR REPLACE TABLE bva_function_monthly AS
WITH act AS (SELECT month, pnl_function, sum(amount) AS actual FROM pnl_detail GROUP BY 1, 2),
bud AS (SELECT month, pnl_function, sum(amount) AS budget FROM budget_lines GROUP BY 1, 2)
SELECT b.month, b.pnl_function, b.budget, a.actual, a.actual - b.budget AS variance
FROM bud b JOIN act a USING (month, pnl_function), ytd_window
WHERE b.month BETWEEN ytd_start AND ytd_end
ORDER BY 1, 2;

CREATE OR REPLACE TABLE bva_income_statement_ytd AS
WITH f AS (
    SELECT pnl_function, sum(budget) AS budget, sum(actual) AS actual FROM bva_function_monthly GROUP BY 1
),
lines AS (
    SELECT 1 AS line, 'Revenue' AS line_item, budget, actual FROM f WHERE pnl_function = 'Revenue'
    UNION ALL SELECT 2, 'Cost of revenue', budget, actual FROM f WHERE pnl_function = 'Cost of revenue'
    UNION ALL SELECT 3, 'Gross profit', sum(CASE WHEN pnl_function = 'Revenue' THEN budget WHEN pnl_function = 'Cost of revenue' THEN -budget END),
                                        sum(CASE WHEN pnl_function = 'Revenue' THEN actual WHEN pnl_function = 'Cost of revenue' THEN -actual END) FROM f
    UNION ALL SELECT 4, 'Sales and marketing', budget, actual FROM f WHERE pnl_function = 'Sales and marketing'
    UNION ALL SELECT 5, 'Research and development', budget, actual FROM f WHERE pnl_function = 'Research and development'
    UNION ALL SELECT 6, 'General and administrative', budget, actual FROM f WHERE pnl_function = 'General and administrative'
    UNION ALL SELECT 7, 'Operating income', sum(CASE WHEN pnl_function = 'Revenue' THEN budget ELSE -budget END),
                                            sum(CASE WHEN pnl_function = 'Revenue' THEN actual ELSE -actual END) FROM f
)
SELECT line, line_item, budget, actual, actual - budget AS variance, (actual - budget) / abs(budget) AS variance_pct,
       CASE WHEN line_item IN ('Revenue', 'Gross profit', 'Operating income') = (actual > budget) THEN 'Favorable' ELSE 'Unfavorable' END AS flag
FROM lines ORDER BY line;

-- ---- Bookings: why did new ARR miss? Capacity (fewer ramped AE-months) vs productivity (less per ramped AE-month).
-- capacity effect     = (actual ramped AE-months - budget ramped AE-months) x budget bookings per ramped AE-month
-- productivity effect = actual ramped AE-months x (actual - budget bookings per ramped AE-month)
-- The two add up exactly to the bookings variance. Late hiring is the part of the capacity gap caused by
-- 2026 planned hires starting after their planned month.
CREATE OR REPLACE TABLE bookings_bva_ytd AS
WITH bud AS (
    SELECT segment, sum(new_arr) AS budget_bookings, sum(ramped_ae_capacity) AS budget_capacity
    FROM budget_metrics, ytd_window WHERE month BETWEEN ytd_start AND ytd_end GROUP BY 1
),
act AS (
    SELECT segment, sum(bookings) AS actual_bookings, sum(ramp) AS actual_capacity
    FROM rep_months, ytd_window WHERE month BETWEEN ytd_start AND ytd_end GROUP BY 1
),
late AS (
    -- Ramped AE-months the 2026 planned hires would have delivered on their planned start, vs what they did.
    SELECT r.segment,
           sum(ae_ramp(datediff('month', r.planned_hire_month, cal.month))) AS planned_capacity,
           sum(ae_ramp(datediff('month', r.hire_month, cal.month))) AS delivered_capacity
    FROM sales_reps r, calendar cal, ytd_window
    WHERE year(r.planned_hire_month) = 2026 AND cal.month BETWEEN ytd_start AND ytd_end
    GROUP BY 1
)
SELECT b.segment, b.budget_bookings, a.actual_bookings, a.actual_bookings - b.budget_bookings AS variance,
       (a.actual_bookings - b.budget_bookings) / b.budget_bookings AS variance_pct,
       b.budget_capacity, a.actual_capacity,
       b.budget_bookings / b.budget_capacity AS budget_productivity,
       a.actual_bookings / a.actual_capacity AS actual_productivity,
       (a.actual_capacity - b.budget_capacity) * b.budget_bookings / b.budget_capacity AS capacity_effect,
       (l.delivered_capacity - l.planned_capacity) * b.budget_bookings / b.budget_capacity AS of_which_late_hiring,
       a.actual_capacity * (a.actual_bookings / a.actual_capacity - b.budget_bookings / b.budget_capacity) AS productivity_effect
FROM bud b JOIN act a USING (segment) LEFT JOIN late l USING (segment)
ORDER BY b.budget_bookings DESC;

-- ---- ARR: October 2026 ending ARR vs budget, by segment, with the year-to-date movements.
CREATE OR REPLACE TABLE arr_bva_ytd AS
WITH bud AS (
    SELECT segment,
           sum(expansion_arr) AS budget_expansion, sum(churn_contraction_arr) AS budget_churn_contraction,
           sum(ending_arr) FILTER (WHERE month = (SELECT ytd_end FROM ytd_window)) AS budget_ending_arr
    FROM budget_metrics, ytd_window WHERE month BETWEEN ytd_start AND ytd_end GROUP BY 1
),
act AS (
    SELECT segment, sum(expansion_arr) AS actual_expansion, sum(contraction_arr + churned_arr) AS actual_churn_contraction,
           sum(ending_arr) FILTER (WHERE month = (SELECT ytd_end FROM ytd_window)) AS actual_ending_arr
    FROM arr_waterfall, ytd_window WHERE month BETWEEN ytd_start AND ytd_end GROUP BY 1
)
SELECT segment, budget_ending_arr, actual_ending_arr, actual_ending_arr - budget_ending_arr AS ending_arr_variance,
       budget_expansion, actual_expansion, budget_churn_contraction, actual_churn_contraction
FROM bud JOIN act USING (segment) ORDER BY budget_ending_arr DESC;

-- ---- Payroll: headcount (volume) vs cost per head (rate), by department.
CREATE OR REPLACE TABLE payroll_bva_ytd AS
WITH bud_pay AS (
    SELECT department, sum(amount) AS budget_payroll FROM budget_lines, ytd_window
    WHERE account_id IN (5100, 6000, 6010) AND month BETWEEN ytd_start AND ytd_end GROUP BY 1
),
act_pay AS (
    SELECT department, sum(amount) AS actual_payroll FROM pnl_detail, ytd_window
    WHERE account_id IN (5100, 6000, 6010) AND month BETWEEN ytd_start AND ytd_end GROUP BY 1
),
bud_fte AS (
    SELECT department, sum(headcount) AS budget_fte_months FROM budget_headcount, ytd_window
    WHERE month BETWEEN ytd_start AND ytd_end GROUP BY 1
),
act_fte AS (
    SELECT department, sum(headcount) AS actual_fte_months FROM headcount_monthly, ytd_window
    WHERE month BETWEEN ytd_start AND ytd_end GROUP BY 1
)
SELECT department, budget_payroll, actual_payroll, actual_payroll - budget_payroll AS variance,
       budget_fte_months / ytd_months AS budget_avg_headcount, actual_fte_months / ytd_months AS actual_avg_headcount,
       (actual_fte_months - budget_fte_months) * budget_payroll / budget_fte_months AS volume_effect,
       actual_fte_months * (actual_payroll / actual_fte_months - budget_payroll / budget_fte_months) AS rate_effect
FROM bud_pay JOIN act_pay USING (department) JOIN bud_fte USING (department) JOIN act_fte USING (department),
     (SELECT datediff('month', ytd_start, ytd_end) + 1 AS ytd_months FROM ytd_window)
ORDER BY variance;
