-- 10 Forecast: the FY2026 latest estimate (10+2). Ten months of actuals plus a forecast for November and December,
-- compared with the full-year budget. Every driver comes from the data as of the October close.
--
--   Bookings      open pipeline expected to close in the month x the segment's trailing-12-month win rate
--   ARR           October ending ARR, plus deals booked the month before (they start the next month), plus
--                 expansion and churn at each segment's trailing-12-month monthly rates
--   Revenue       one month of the ARR in service (ending ARR / 12), the same convention as the actuals
--   Costs         October run rate by account and department, except hosting (scales with revenue), commissions
--                 (forecast bookings x commission rate) and partner fees (forecast partner bookings x fee rate)
--
-- The ARR and revenue method is a table macro, so the same logic can be backtested at an earlier close.

CREATE OR REPLACE TABLE fc_close AS SELECT max(month) AS close_month FROM calendar;

-- Trailing-12-month monthly expansion and loss rates by segment, as of any month end.
CREATE OR REPLACE MACRO retention_rates(p_close) AS TABLE
SELECT segment,
       sum(expansion_arr) / sum(beginning_arr) AS expansion_rate,
       sum(contraction_arr + churned_arr) / sum(beginning_arr) AS loss_rate
FROM arr_waterfall
WHERE month > p_close - INTERVAL 12 MONTH AND month <= p_close
GROUP BY segment;

-- Bookings for the two forecast months. As of October 2026 the November figure is pipeline x win rate; for the
-- backtest as of October 2025 it is what actually closed, so the backtest isolates the ARR and revenue method.
CREATE OR REPLACE TABLE fc_bookings AS
SELECT (SELECT close_month FROM fc_close) AS close_month, segment, month, expected_bookings AS new_arr, 'Pipeline x win rate' AS basis
FROM pipeline_coverage
UNION ALL
SELECT DATE '2025-10-01', segment, month, sum(new_arr_booked), 'Actual (backtest)'
FROM bookings_monthly WHERE month IN (DATE '2025-11-01', DATE '2025-12-01') GROUP BY segment, month;

-- ARR and revenue for the two months after the close.
CREATE OR REPLACE MACRO arr_forecast(p_close) AS TABLE
WITH start AS (
    SELECT segment, ending_arr AS arr0 FROM arr_waterfall WHERE month = p_close
),
booked_at_close AS (   -- deals signed in the close month start service in month 1
    SELECT segment, sum(new_arr_booked) AS new_arr FROM bookings_monthly WHERE month = p_close GROUP BY segment
),
m1_book AS (           -- deals forecast to close in month 1 start service in month 2
    SELECT segment, new_arr FROM fc_bookings WHERE fc_bookings.close_month = p_close AND month = p_close + INTERVAL 1 MONTH
),
m1 AS (
    SELECT s.segment, s.arr0 AS beginning_arr, coalesce(b.new_arr, 0) AS new_arr,
           s.arr0 * r.expansion_rate AS expansion_arr, s.arr0 * r.loss_rate AS churn_contraction_arr,
           s.arr0 + coalesce(b.new_arr, 0) + s.arr0 * (r.expansion_rate + r.loss_rate) AS ending_arr
    FROM start s JOIN retention_rates(p_close) r USING (segment) LEFT JOIN booked_at_close b USING (segment)
),
m2 AS (
    SELECT m.segment, m.ending_arr AS beginning_arr, coalesce(b.new_arr, 0) AS new_arr,
           m.ending_arr * r.expansion_rate AS expansion_arr, m.ending_arr * r.loss_rate AS churn_contraction_arr,
           m.ending_arr + coalesce(b.new_arr, 0) + m.ending_arr * (r.expansion_rate + r.loss_rate) AS ending_arr
    FROM m1 m JOIN retention_rates(p_close) r USING (segment) LEFT JOIN m1_book b USING (segment)
)
SELECT p_close + INTERVAL 1 MONTH AS month, *, ending_arr / 12 AS revenue FROM m1
UNION ALL
SELECT p_close + INTERVAL 2 MONTH AS month, *, ending_arr / 12 AS revenue FROM m2;

CREATE OR REPLACE TABLE fc_arr AS SELECT * FROM arr_forecast((SELECT close_month FROM fc_close));

-- Backtest: the same method run at the October 2025 close, against what November and December 2025 delivered.
CREATE OR REPLACE TABLE fc_backtest AS
WITH f AS (SELECT month, sum(revenue) AS forecast_revenue, sum(ending_arr) AS forecast_arr FROM arr_forecast(DATE '2025-10-01') GROUP BY 1),
a AS (SELECT month, revenue AS actual_revenue FROM income_statement_monthly),
r AS (SELECT month, ending_arr AS actual_arr FROM arr_monthly)
SELECT month, forecast_revenue, actual_revenue, forecast_revenue / actual_revenue - 1 AS revenue_error,
       forecast_arr, actual_arr, forecast_arr / actual_arr - 1 AS arr_error
FROM f JOIN a USING (month) JOIN r USING (month) ORDER BY month;

-- Costs for November and December.
CREATE OR REPLACE TABLE fc_pnl AS
WITH c AS (SELECT close_month FROM fc_close),
oct AS (
    SELECT account_id, account_name, department, pnl_function, sum(amount) AS amount
    FROM pnl_detail, c WHERE month = c.close_month GROUP BY ALL
),
oct_rev AS (SELECT sum(amount) AS rev FROM oct WHERE account_id = 4000),
months AS (SELECT month, sum(revenue) AS revenue FROM fc_arr GROUP BY 1),
book AS (
    SELECT b.month, sum(b.new_arr * p.commission_rate) AS commissions
    FROM fc_bookings b JOIN commission_plan p USING (segment), c WHERE b.close_month = c.close_month GROUP BY 1
),
partner AS (   -- trailing-12-month partner share of bookings by segment, and the effective referral fee rate
    SELECT b.segment,
           sum(new_arr_booked) FILTER (WHERE channel = 'Partner') / sum(new_arr_booked) AS partner_share
    FROM bookings_monthly b, c WHERE b.month > c.close_month - INTERVAL 12 MONTH AND b.month <= c.close_month GROUP BY 1
),
fee_rate AS (
    SELECT (SELECT sum(amount) FROM gl_lines, c WHERE account_id = 6210 AND month > c.close_month - INTERVAL 12 MONTH AND month <= c.close_month)
         / (SELECT sum(new_arr_booked) FROM bookings_monthly, c WHERE channel = 'Partner' AND month > c.close_month - INTERVAL 12 MONTH AND month <= c.close_month) AS rate
),
fees AS (
    SELECT b.month, sum(b.new_arr * p.partner_share) * (SELECT rate FROM fee_rate) AS partner_fees
    FROM fc_bookings b JOIN partner p USING (segment), c WHERE b.close_month = c.close_month GROUP BY 1
)
SELECT m.month, o.account_id, o.account_name, o.department, o.pnl_function,
       CASE WHEN o.account_id = 4000 THEN m.revenue
            WHEN o.account_id = 5000 THEN o.amount * m.revenue / (SELECT rev FROM oct_rev)
            WHEN o.account_id = 6100 THEN k.commissions
            WHEN o.account_id = 6210 THEN f.partner_fees
            ELSE o.amount END AS amount,
       CASE WHEN o.account_id IN (4000, 5000) THEN 'Revenue-driven'
            WHEN o.account_id IN (6100, 6210) THEN 'Bookings-driven'
            ELSE 'October run rate' END AS basis
FROM months m CROSS JOIN oct o
LEFT JOIN book k ON k.month = m.month
LEFT JOIN fees f ON f.month = m.month;

-- ---- FY2026 latest estimate vs budget, functional P&L plus bookings and ending ARR
CREATE OR REPLACE TABLE fy2026_outlook AS
WITH le AS (
    SELECT pnl_function, sum(amount) AS latest_estimate FROM (
        SELECT pnl_function, amount FROM pnl_detail WHERE year(month) = 2026
        UNION ALL SELECT pnl_function, amount FROM fc_pnl
    ) GROUP BY 1
),
bud AS (SELECT pnl_function, sum(amount) AS budget FROM budget_lines WHERE year(month) = 2026 GROUP BY 1),
f AS (SELECT * FROM le JOIN bud USING (pnl_function)),
lines AS (
    SELECT 1 AS line, 'Revenue' AS line_item, budget, latest_estimate FROM f WHERE pnl_function = 'Revenue'
    UNION ALL SELECT 2, 'Gross profit',
        sum(CASE WHEN pnl_function = 'Revenue' THEN budget WHEN pnl_function = 'Cost of revenue' THEN -budget END),
        sum(CASE WHEN pnl_function = 'Revenue' THEN latest_estimate WHEN pnl_function = 'Cost of revenue' THEN -latest_estimate END) FROM f
    UNION ALL SELECT 3, 'Operating expenses',
        sum(budget) FILTER (WHERE pnl_function NOT IN ('Revenue', 'Cost of revenue')),
        sum(latest_estimate) FILTER (WHERE pnl_function NOT IN ('Revenue', 'Cost of revenue')) FROM f
    UNION ALL SELECT 4, 'Operating income',
        sum(CASE WHEN pnl_function = 'Revenue' THEN budget ELSE -budget END),
        sum(CASE WHEN pnl_function = 'Revenue' THEN latest_estimate ELSE -latest_estimate END) FROM f
    UNION ALL SELECT 5, 'New ARR booked',
        (SELECT sum(new_arr) FROM budget_metrics WHERE year(month) = 2026),
        (SELECT sum(new_arr_booked) FROM bookings_monthly WHERE year(month) = 2026)
          + (SELECT sum(new_arr) FROM fc_bookings WHERE close_month = (SELECT close_month FROM fc_close))
    UNION ALL SELECT 6, 'Ending ARR (December)',
        (SELECT sum(ending_arr) FROM budget_metrics WHERE month = DATE '2026-12-01'),
        (SELECT sum(ending_arr) FROM fc_arr WHERE month = DATE '2026-12-01')
)
SELECT line, line_item, budget, latest_estimate, latest_estimate - budget AS variance,
       (latest_estimate - budget) / abs(budget) AS variance_pct
FROM lines ORDER BY line;

-- ---- What it would take to hit the November and December bookings budget
CREATE OR REPLACE TABLE q4_bookings_gap AS
SELECT segment,
       sum(pipeline_arr) AS open_pipeline,
       sum(budget_new_arr) AS budget_bookings,
       sum(expected_bookings) AS expected_bookings,
       max(win_rate_ttm) AS trailing_win_rate,
       sum(budget_new_arr) / sum(pipeline_arr) AS win_rate_needed_for_budget
FROM pipeline_coverage GROUP BY 1 ORDER BY budget_bookings DESC;
