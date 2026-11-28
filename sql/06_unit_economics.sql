-- 06 Unit economics: CAC, payback and LTV by acquisition channel and by segment, per year.
--
-- Cost allocation (stated, so it can be challenged):
--   Direct costs land where the ledger says: marketing programs by channel (memo), partner referral fees and
--   commissions by segment (segment column), referral fees to the Partner channel.
--   Shared Sales cost is split across segments by AE payroll, since sales overhead scales with the AE team.
--   Shared Marketing and Sales cost is split across channels by share of new ARR booked.

CREATE OR REPLACE TABLE acq_cost_lines AS
SELECT year(month) AS fiscal_year, month, department, account_id, segment, memo, amount,
       CASE WHEN account_id = 6200 THEN replace(memo, 'Programs ', '')
            WHEN account_id = 6210 THEN 'Partner' END AS direct_channel
FROM gl_lines
WHERE account_type = 'Expense' AND department IN ('Sales', 'Marketing');

-- ---- by channel
CREATE OR REPLACE TABLE unit_economics_channel AS
WITH booked AS (
    SELECT year(month) AS fiscal_year, channel, sum(deals_won) AS new_customers, sum(new_arr_booked) AS new_arr
    FROM bookings_monthly GROUP BY 1, 2
),
share AS (
    SELECT *, new_arr / sum(new_arr) OVER (PARTITION BY fiscal_year) AS arr_share FROM booked
),
direct AS (
    SELECT fiscal_year, direct_channel AS channel, sum(amount) AS direct_cost
    FROM acq_cost_lines WHERE direct_channel IS NOT NULL GROUP BY 1, 2
),
shared AS (
    SELECT fiscal_year, sum(amount) AS shared_cost FROM acq_cost_lines WHERE direct_channel IS NULL GROUP BY 1
),
gm AS (SELECT fiscal_year, gross_margin FROM income_statement_yearly)
SELECT s.fiscal_year, s.channel, s.new_customers, s.new_arr,
       coalesce(d.direct_cost, 0) AS direct_cost,
       sh.shared_cost * s.arr_share AS allocated_shared_cost,
       coalesce(d.direct_cost, 0) + sh.shared_cost * s.arr_share AS acquisition_cost,
       (coalesce(d.direct_cost, 0) + sh.shared_cost * s.arr_share) / s.new_customers AS cac_per_customer,
       (coalesce(d.direct_cost, 0) + sh.shared_cost * s.arr_share) / s.new_arr AS cac_ratio,
       (coalesce(d.direct_cost, 0) + sh.shared_cost * s.arr_share) / (s.new_arr * gm.gross_margin) * 12 AS cac_payback_months
FROM share s
LEFT JOIN direct d USING (fiscal_year, channel)
JOIN shared sh USING (fiscal_year)
JOIN gm USING (fiscal_year)
ORDER BY s.fiscal_year, s.channel;

-- Partner-sourced customers churn less; retention by channel completes the channel picture.
CREATE OR REPLACE TABLE retention_by_channel AS
SELECT r.month, c.channel,
       sum(coalesce(n.mrr, 0)) / sum(r.mrr) AS nrr,
       sum(least(coalesce(n.mrr, 0), r.mrr)) / sum(r.mrr) AS grr
FROM customer_mrr r
JOIN customers c USING (customer_id)
LEFT JOIN customer_mrr n ON n.customer_id = r.customer_id AND n.month = r.month + INTERVAL 12 MONTH
WHERE r.mrr > 0 AND r.month + INTERVAL 12 MONTH <= (SELECT max(month) FROM calendar)
  AND month(r.month) = 10      -- October of each year, rolled forward 12 months
GROUP BY 1, 2 ORDER BY 1, 2;

-- ---- by segment
CREATE OR REPLACE TABLE unit_economics_segment AS
WITH ae_pay AS (
    SELECT year(cal.month) AS fiscal_year, r.segment, sum(e.current_salary / 12) AS ae_payroll
    FROM calendar cal
    JOIN employees e ON e.rep_id IS NOT NULL AND e.hire_month <= cal.month AND (e.termination_month IS NULL OR e.termination_month > cal.month)
    JOIN sales_reps r ON r.rep_id = e.rep_id
    GROUP BY 1, 2
),
ae_share AS (SELECT *, ae_payroll / sum(ae_payroll) OVER (PARTITION BY fiscal_year) AS ae_share FROM ae_pay),
booked AS (
    SELECT year(month) AS fiscal_year, segment, sum(deals_won) AS new_customers, sum(new_arr_booked) AS new_arr
    FROM bookings_monthly GROUP BY 1, 2
),
bshare AS (SELECT *, new_arr / sum(new_arr) OVER (PARTITION BY fiscal_year) AS arr_share FROM booked),
direct AS (
    SELECT fiscal_year, segment, sum(amount) AS direct_cost
    FROM acq_cost_lines WHERE segment IS NOT NULL GROUP BY 1, 2
),
pools AS (
    SELECT fiscal_year,
           sum(amount) FILTER (WHERE department = 'Sales' AND segment IS NULL) AS sales_shared,
           sum(amount) FILTER (WHERE department = 'Marketing') AS marketing
    FROM acq_cost_lines GROUP BY 1
),
arpa AS (
    SELECT year(cm.month) AS fiscal_year, c.segment, avg(cm.mrr) * 12 AS arpa
    FROM customer_mrr cm JOIN customers c USING (customer_id)
    WHERE cm.mrr > 0 GROUP BY 1, 2
),
grr AS (
    SELECT year(month) AS fiscal_year, segment, grr FROM retention_ttm_rates
    WHERE month(month) = 12 OR month = (SELECT max(month) FROM calendar)
),
cost AS (
    SELECT b.fiscal_year, b.segment, b.new_customers, b.new_arr,
           coalesce(d.direct_cost, 0) + p.sales_shared * a.ae_share + p.marketing * b.arr_share AS acquisition_cost
    FROM bshare b
    JOIN ae_share a USING (fiscal_year, segment)
    JOIN pools p USING (fiscal_year)
    LEFT JOIN direct d USING (fiscal_year, segment)
)
SELECT c.fiscal_year, c.segment, c.new_customers, c.new_arr, c.acquisition_cost,
       c.acquisition_cost / c.new_customers AS cac_per_customer,
       c.acquisition_cost / c.new_arr AS cac_ratio,
       c.acquisition_cost / (c.new_arr * i.gross_margin) * 12 AS cac_payback_months,
       ar.arpa, g.grr, i.gross_margin,
       -- Lifetime value: annual gross profit per account x expected lifetime in years (1 / annual dollar churn),
       -- capped at 5 years so a year with almost no churn doesn't produce an unbounded value.
       least(1 / nullif(1 - g.grr, 0), 5) AS lifetime_years,
       ar.arpa * i.gross_margin * least(1 / nullif(1 - g.grr, 0), 5) AS ltv_per_customer,
       ar.arpa * i.gross_margin * least(1 / nullif(1 - g.grr, 0), 5) / (c.acquisition_cost / c.new_customers) AS ltv_to_cac
FROM cost c
JOIN arpa ar USING (fiscal_year, segment)
JOIN grr g USING (fiscal_year, segment)
JOIN income_statement_yearly i USING (fiscal_year)
ORDER BY c.fiscal_year, c.segment;
