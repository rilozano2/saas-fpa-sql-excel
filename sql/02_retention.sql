-- 02 Retention: net and gross dollar retention, logo churn, and acquisition cohorts.

-- Trailing-twelve-month NRR and GRR at each month end: take every customer paying 12 months earlier and
-- compare what they pay now. NRR counts expansion; GRR caps each customer at their starting MRR, so it
-- only shows what was lost.
CREATE OR REPLACE TABLE retention_ttm AS
WITH base AS (
    SELECT cal.month, b.customer_id, b.mrr AS mrr_then, coalesce(n.mrr, 0) AS mrr_now
    FROM calendar cal
    JOIN customer_mrr b ON b.month = cal.month - INTERVAL 12 MONTH AND b.mrr > 0
    LEFT JOIN customer_mrr n ON n.customer_id = b.customer_id AND n.month = cal.month
)
SELECT b.month, c.segment,
       count(*) AS customers_12m_ago,
       count(*) FILTER (WHERE mrr_now > 0) AS customers_retained,
       sum(mrr_then) AS mrr_12m_ago,
       sum(mrr_now) AS mrr_now,
       sum(least(mrr_now, mrr_then)) AS mrr_retained_capped
FROM base b JOIN customers c USING (customer_id)
GROUP BY GROUPING SETS ((b.month, c.segment), (b.month));

CREATE OR REPLACE TABLE retention_ttm_rates AS
SELECT month, coalesce(segment, 'Total') AS segment,
       mrr_now / mrr_12m_ago AS nrr,
       mrr_retained_capped / mrr_12m_ago AS grr,
       1 - customers_retained / customers_12m_ago AS logo_churn_ttm,
       customers_12m_ago
FROM retention_ttm
ORDER BY month, segment;

-- Acquisition cohorts by quarter of first service. Net dollar retention vs month-0 MRR, and logo retention,
-- at each month since start. Customers acquired before 2022 are left out (their month 0 isn't in the data).
CREATE OR REPLACE TABLE cohort_retention AS
WITH firsts AS (
    SELECT c.customer_id, c.segment, c.start_month,
           year(c.start_month) || '-Q' || quarter(c.start_month) AS cohort,
           m.mrr AS mrr_start
    FROM customers c JOIN customer_mrr m ON m.customer_id = c.customer_id AND m.month = c.start_month
    WHERE c.start_month IS NOT NULL
),
grid AS (
    SELECT f.cohort, f.segment, f.customer_id, f.mrr_start,
           datediff('month', f.start_month, cm.month) AS months_since_start, cm.mrr
    FROM firsts f JOIN customer_mrr cm USING (customer_id)
)
SELECT cohort, months_since_start,
       count(*) AS customers_in_cohort,
       count(*) FILTER (WHERE mrr > 0) AS customers_active,
       sum(mrr_start) AS mrr_start,
       sum(mrr) AS mrr,
       sum(mrr) / sum(mrr_start) AS net_dollar_retention,
       count(*) FILTER (WHERE mrr > 0) / count(*) AS logo_retention
FROM grid
GROUP BY 1, 2
ORDER BY 1, 2;
