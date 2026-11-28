-- 04 SaaS metrics: the quarterly scorecard a board deck or investor update would show.

-- Headcount at each month end (employees hired on or before the month and not yet gone).
CREATE OR REPLACE TABLE headcount_monthly AS
SELECT cal.month, e.department, count(*) AS headcount,
       sum(e.current_salary) AS current_salary_total
FROM calendar cal
JOIN employees e ON e.hire_month <= cal.month AND (e.termination_month IS NULL OR e.termination_month > cal.month)
GROUP BY 1, 2;

-- Customer acquisition cost pool: everything in Sales and Marketing. Customer success is excluded: it keeps
-- and grows existing customers rather than winning new ones.
CREATE OR REPLACE TABLE acquisition_cost_monthly AS
SELECT month, sum(amount) AS acquisition_cost
FROM gl_lines WHERE account_type = 'Expense' AND department IN ('Sales', 'Marketing')
GROUP BY 1;

CREATE OR REPLACE TABLE saas_scorecard_quarterly AS
WITH q AS (
    SELECT cal.quarter_label AS quarter, min(cal.month) AS first_month, max(cal.month) AS last_month, count(*) AS months,
           sum(a.new_arr) AS new_logo_arr, sum(a.expansion_arr) AS expansion_arr,
           sum(a.contraction_arr) AS contraction_arr, sum(a.churned_arr) AS churned_arr, sum(a.net_new_arr) AS net_new_arr,
           sum(i.revenue) AS revenue, sum(i.gross_profit) AS gross_profit, sum(i.sales_and_marketing) AS sales_and_marketing,
           sum(i.operating_income) AS operating_income, sum(ac.acquisition_cost) AS acquisition_cost,
           sum(cf.free_cash_flow) AS free_cash_flow
    FROM calendar cal
    JOIN arr_monthly a USING (month)
    JOIN income_statement_monthly i USING (month)
    JOIN acquisition_cost_monthly ac USING (month)
    JOIN cash_flow_monthly cf USING (month)
    GROUP BY 1
),
q2 AS (
    SELECT q.*,
           (SELECT ending_arr FROM arr_monthly a WHERE a.month = q.last_month) AS ending_arr,
           (SELECT nrr FROM retention_ttm_rates r WHERE r.month = q.last_month AND r.segment = 'Total') AS nrr_ttm,
           (SELECT grr FROM retention_ttm_rates r WHERE r.month = q.last_month AND r.segment = 'Total') AS grr_ttm,
           (SELECT sum(headcount) FROM headcount_monthly h WHERE h.month = q.last_month) AS headcount
    FROM q
)
SELECT quarter, months, ending_arr, net_new_arr, new_logo_arr, expansion_arr, contraction_arr, churned_arr,
       ending_arr / lag(ending_arr, 4) OVER w - 1 AS arr_growth_yoy,
       revenue, revenue / lag(revenue, 4) OVER w - 1 AS revenue_growth_yoy,
       gross_profit / revenue AS gross_margin,
       operating_income / revenue AS operating_margin,
       free_cash_flow, free_cash_flow / revenue AS fcf_margin,
       nrr_ttm, grr_ttm,
       acquisition_cost,
       -- Months of gross margin from new and expansion ARR needed to earn back last quarter's acquisition spend.
       lag(acquisition_cost) OVER w / ((new_logo_arr + expansion_arr) * gross_profit / revenue) * 12 AS cac_payback_months,
       -- Annualized revenue added per dollar of last quarter's sales and marketing.
       (revenue - lag(revenue) OVER w) * 4 / lag(sales_and_marketing) OVER w AS magic_number,
       -- Cash burned per dollar of net new ARR (lower is better; only meaningful while burning cash).
       CASE WHEN free_cash_flow < 0 THEN -free_cash_flow / net_new_arr END AS burn_multiple,
       revenue / lag(revenue, 4) OVER w - 1 + free_cash_flow / revenue AS rule_of_40_fcf,
       revenue / lag(revenue, 4) OVER w - 1 + operating_income / revenue AS rule_of_40_operating,
       headcount, ending_arr / headcount AS arr_per_employee
FROM q2
WHERE months = 3          -- complete quarters only; a partial quarter distorts every ratio
WINDOW w AS (ORDER BY quarter)
ORDER BY quarter;
