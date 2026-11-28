-- 08 Commissions: recompute every AE's commission from the plan and the CRM, then tie it to the ledger.
-- Plan: a base rate on first-year ACV booked (10% SMB, 9% Mid-Market, 8% Enterprise), and 1.5x that rate on
-- bookings above the rep's ramped quarterly quota, trued up at quarter end. Reps must be active and ramping
-- in the quarter's last month to earn the accelerator.

CREATE OR REPLACE TABLE commission_statement AS
WITH q AS (
    SELECT m.rep_id, m.segment, year(m.month) || 'Q' || quarter(m.month) AS quarter,
           max(m.month) AS last_month_on_team,
           sum(m.bookings) AS bookings,
           sum(m.ramped_quota) AS ramped_quota,
           max(CASE WHEN month(m.month) % 3 = 0 THEN m.ramp END) AS ramp_at_quarter_end
    FROM rep_months m GROUP BY 1, 2, 3
)
SELECT q.rep_id, q.segment, q.quarter, q.bookings, q.ramped_quota,
       q.bookings / nullif(q.ramped_quota, 0) AS attainment,
       p.commission_rate,
       q.bookings * p.commission_rate AS base_commission,
       CASE WHEN q.ramp_at_quarter_end > 0 AND q.bookings > q.ramped_quota
            THEN (q.bookings - q.ramped_quota) * p.commission_rate * (p.accelerator - 1) ELSE 0 END AS accelerator,
       q.bookings * p.commission_rate
         + CASE WHEN q.ramp_at_quarter_end > 0 AND q.bookings > q.ramped_quota
                THEN (q.bookings - q.ramped_quota) * p.commission_rate * (p.accelerator - 1) ELSE 0 END AS total_commission
FROM q JOIN commission_plan p USING (segment)
ORDER BY quarter, rep_id;

CREATE OR REPLACE TABLE commission_tieout_quarterly AS
WITH calc AS (SELECT quarter, sum(total_commission) AS calculated FROM commission_statement GROUP BY 1),
ledger AS (
    SELECT year(month) || 'Q' || quarter(month) AS quarter, sum(amount) AS ledger
    FROM gl_lines WHERE account_id = 6100 GROUP BY 1
)
SELECT quarter, calculated, ledger, ledger - calculated AS difference
FROM calc JOIN ledger USING (quarter) ORDER BY quarter;
