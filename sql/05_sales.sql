-- 05 Sales: bookings, rep productivity against ramped quota, funnel conversion, and open pipeline.

-- Bookings: new-logo ARR by close month (signed), as opposed to in-service ARR in 01_arr.sql.
CREATE OR REPLACE TABLE bookings_monthly AS
SELECT close_month AS month, segment, channel,
       count(*) AS deals_won, sum(arr) AS new_arr_booked
FROM opportunities WHERE stage = 'Closed Won'
GROUP BY 1, 2, 3;

-- Every AE in every month they were employed, with ramped quota (annual quota / 12 x ramp) and bookings.
CREATE OR REPLACE TABLE rep_months AS
WITH grid AS (
    SELECT r.rep_id, r.segment, r.hire_month, r.annual_quota, cal.month,
           ae_ramp(datediff('month', r.hire_month, cal.month)) AS ramp
    FROM sales_reps r JOIN calendar cal
      ON cal.month >= r.hire_month AND (r.termination_month IS NULL OR cal.month < r.termination_month)
),
booked AS (
    SELECT rep_id, close_month AS month, sum(arr) AS bookings, count(*) AS deals_won
    FROM opportunities WHERE stage = 'Closed Won' GROUP BY 1, 2
)
SELECT g.rep_id, g.segment, g.month, g.ramp,
       g.annual_quota / 12 * g.ramp AS ramped_quota,
       coalesce(b.bookings, 0) AS bookings, coalesce(b.deals_won, 0) AS deals_won
FROM grid g LEFT JOIN booked b USING (rep_id, month);

-- Quota attainment by rep and year (reps with at least three fully ramped months).
CREATE OR REPLACE TABLE rep_attainment_yearly AS
SELECT rep_id, segment, year(month) AS fiscal_year,
       count(*) FILTER (WHERE ramp = 1) AS ramped_months,
       sum(ramped_quota) AS ramped_quota, sum(bookings) AS bookings,
       sum(bookings) / nullif(sum(ramped_quota), 0) AS attainment
FROM rep_months GROUP BY 1, 2, 3
HAVING count(*) FILTER (WHERE ramp = 1) >= 3
ORDER BY fiscal_year, segment, rep_id;

-- Team-level productivity: capacity (ramped AE-months), bookings per ramped AE-month, attainment distribution.
CREATE OR REPLACE TABLE sales_capacity_yearly AS
SELECT year(m.month) AS fiscal_year, m.segment,
       sum(m.ramp) AS ramped_ae_months,
       count(DISTINCT m.rep_id) AS aes_on_team,
       sum(m.bookings) AS bookings,
       sum(m.bookings) / sum(m.ramp) AS bookings_per_ramped_ae_month,
       sum(m.bookings) / sum(m.ramped_quota) AS team_attainment,
       (SELECT median(attainment) FROM rep_attainment_yearly a WHERE a.fiscal_year = year(m.month) AND a.segment = m.segment) AS median_rep_attainment,
       (SELECT avg(CASE WHEN attainment >= 1 THEN 1.0 ELSE 0.0 END) FROM rep_attainment_yearly a
         WHERE a.fiscal_year = year(m.month) AND a.segment = m.segment) AS share_of_reps_at_quota
FROM rep_months m GROUP BY 1, 2 ORDER BY 1, 2;

-- Funnel: win rate, deal size and sales cycle by segment and year (closed opportunities only).
CREATE OR REPLACE TABLE funnel_yearly AS
SELECT year(close_date) AS fiscal_year, segment,
       count(*) AS opportunities_closed,
       count(*) FILTER (WHERE stage = 'Closed Won') AS won,
       count(*) FILTER (WHERE stage = 'Closed Won') / count(*) AS win_rate,
       avg(arr) FILTER (WHERE stage = 'Closed Won') AS avg_won_acv,
       median(datediff('day', created_date, close_date)) FILTER (WHERE stage = 'Closed Won') AS median_cycle_days
FROM opportunities WHERE stage IN ('Closed Won', 'Closed Lost')
GROUP BY 1, 2 ORDER BY 1, 2;

-- Open pipeline expected to close in November and December 2026, weighted by each segment's trailing win rate,
-- against what the budget needs in those two months.
CREATE OR REPLACE TABLE pipeline_coverage AS
WITH open_pipe AS (
    SELECT segment, close_month AS month, count(*) AS open_opportunities, sum(arr) AS pipeline_arr
    FROM opportunities WHERE stage = 'Open' GROUP BY 1, 2
),
win AS (
    SELECT segment, count(*) FILTER (WHERE stage = 'Closed Won') / count(*) AS win_rate_ttm
    FROM opportunities
    WHERE stage IN ('Closed Won', 'Closed Lost') AND close_month > (SELECT max(month) FROM calendar) - INTERVAL 12 MONTH
    GROUP BY 1
)
SELECT p.segment, p.month, p.open_opportunities, p.pipeline_arr, w.win_rate_ttm,
       p.pipeline_arr * w.win_rate_ttm AS expected_bookings,
       b.new_arr AS budget_new_arr,
       p.pipeline_arr / b.new_arr AS pipeline_coverage,
       p.pipeline_arr * w.win_rate_ttm / b.new_arr AS expected_vs_budget
FROM open_pipe p JOIN win w USING (segment)
LEFT JOIN budget_metrics b ON b.segment = p.segment AND b.month = p.month
ORDER BY p.month, p.segment;
