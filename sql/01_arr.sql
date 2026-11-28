-- 01 ARR: monthly recurring revenue per customer, and the ARR waterfall.
-- ARR here is in-service ARR: a contract counts from its first month of service, not the day it was signed.
-- (Bookings, by close date, are in 05_sales.sql.)

-- MRR for every customer in every month from their first event through the last closed month.
CREATE OR REPLACE TABLE customer_mrr AS
WITH first_month AS (
    SELECT customer_id, min(month) AS first_month FROM subscription_events GROUP BY 1
),
grid AS (
    SELECT f.customer_id, c.month
    FROM first_month f JOIN calendar c ON c.month >= f.first_month
),
changes AS (
    SELECT customer_id, month, sum(mrr_change) AS mrr_change FROM subscription_events GROUP BY 1, 2
)
SELECT g.customer_id, g.month,
       sum(coalesce(ch.mrr_change, 0)) OVER (PARTITION BY g.customer_id ORDER BY g.month) AS mrr
FROM grid g LEFT JOIN changes ch USING (customer_id, month);

-- ARR waterfall by month and segment. Beginning + new + expansion + contraction + churn = ending.
CREATE OR REPLACE TABLE arr_waterfall_monthly AS
WITH moves AS (
    SELECT e.month, c.segment,
           12 * sum(CASE WHEN e.event_type = 'opening' THEN e.mrr_change ELSE 0 END) AS opening_arr,
           12 * sum(CASE WHEN e.event_type = 'new' THEN e.mrr_change ELSE 0 END) AS new_arr,
           12 * sum(CASE WHEN e.event_type = 'expansion' THEN e.mrr_change ELSE 0 END) AS expansion_arr,
           12 * sum(CASE WHEN e.event_type = 'contraction' THEN e.mrr_change ELSE 0 END) AS contraction_arr,
           12 * sum(CASE WHEN e.event_type = 'churn' THEN e.mrr_change ELSE 0 END) AS churned_arr
    FROM subscription_events e JOIN customers c USING (customer_id)
    GROUP BY 1, 2
),
grid AS (
    SELECT cal.month, s.segment FROM calendar cal CROSS JOIN (SELECT DISTINCT segment FROM customers) s
),
filled AS (
    SELECT g.month, g.segment,
           coalesce(opening_arr, 0) AS opening_arr, coalesce(new_arr, 0) AS new_arr, coalesce(expansion_arr, 0) AS expansion_arr,
           coalesce(contraction_arr, 0) AS contraction_arr, coalesce(churned_arr, 0) AS churned_arr
    FROM grid g LEFT JOIN moves m USING (month, segment)
)
SELECT month, segment,
       sum(opening_arr + new_arr + expansion_arr + contraction_arr + churned_arr)
           OVER (PARTITION BY segment ORDER BY month ROWS BETWEEN UNBOUNDED PRECEDING AND 1 PRECEDING) AS beginning_arr_raw,
       opening_arr, new_arr, expansion_arr, contraction_arr, churned_arr,
       sum(opening_arr + new_arr + expansion_arr + contraction_arr + churned_arr)
           OVER (PARTITION BY segment ORDER BY month) AS ending_arr
FROM filled;

-- The January 2022 starting book is a beginning balance, not a movement.
CREATE OR REPLACE TABLE arr_waterfall AS
SELECT month, segment,
       coalesce(beginning_arr_raw, 0) + opening_arr AS beginning_arr,
       new_arr, expansion_arr, contraction_arr, churned_arr,
       new_arr + expansion_arr + contraction_arr + churned_arr AS net_new_arr,
       ending_arr
FROM arr_waterfall_monthly;

-- Yearly roll-up (October year to date for 2026), with active customer counts.
CREATE OR REPLACE TABLE arr_waterfall_yearly AS
WITH y AS (
    SELECT year(month) AS fiscal_year, segment,
           arg_min(beginning_arr, month) AS beginning_arr,
           sum(new_arr) AS new_arr, sum(expansion_arr) AS expansion_arr,
           sum(contraction_arr) AS contraction_arr, sum(churned_arr) AS churned_arr,
           arg_max(ending_arr, month) AS ending_arr,
           max(month) AS last_month
    FROM arr_waterfall GROUP BY 1, 2
),
logos AS (
    SELECT cm.month, c.segment, count(*) AS active_customers
    FROM customer_mrr cm JOIN customers c USING (customer_id)
    WHERE cm.mrr > 0 GROUP BY 1, 2
)
SELECT y.*, l.active_customers AS ending_customers
FROM y LEFT JOIN logos l ON l.month = y.last_month AND l.segment = y.segment
ORDER BY y.fiscal_year, y.segment;

-- Company-level monthly ARR (all segments).
CREATE OR REPLACE TABLE arr_monthly AS
SELECT month,
       sum(beginning_arr) AS beginning_arr, sum(new_arr) AS new_arr, sum(expansion_arr) AS expansion_arr,
       sum(contraction_arr) AS contraction_arr, sum(churned_arr) AS churned_arr,
       sum(net_new_arr) AS net_new_arr, sum(ending_arr) AS ending_arr
FROM arr_waterfall GROUP BY 1 ORDER BY 1;
