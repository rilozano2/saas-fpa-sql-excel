-- 03 Financials: P&L by account and by function, the balance sheet, and cash flow, all from the general ledger.

-- Signed amounts: revenue and liabilities/equity as credits minus debits, expenses and assets as debits minus credits.
CREATE OR REPLACE TABLE gl_lines AS
SELECT g.*, a.account_name, a.account_type, a.statement_section,
       CASE WHEN a.account_type IN ('Revenue', 'Liability', 'Equity') THEN g.credit - g.debit ELSE g.debit - g.credit END AS amount,
       -- Functional P&L: cost of revenue is hosting plus everything in Support; customer success sits in S&M.
       CASE WHEN a.account_type = 'Revenue' THEN 'Revenue'
            WHEN g.account_id IN (5000, 5100) OR g.department = 'Support' THEN 'Cost of revenue'
            WHEN g.department IN ('Sales', 'Marketing', 'Customer Success') THEN 'Sales and marketing'
            WHEN g.department = 'R&D' THEN 'Research and development'
            WHEN g.department = 'G&A' THEN 'General and administrative'
       END AS pnl_function
FROM gl_journal g JOIN accounts a USING (account_id);

-- P&L by month, account and department.
CREATE OR REPLACE TABLE pnl_detail AS
SELECT month, account_id, account_name, statement_section, pnl_function, department, sum(amount) AS amount
FROM gl_lines
WHERE account_type IN ('Revenue', 'Expense')
GROUP BY ALL;

-- Functional income statement by month (the view a CFO reads).
CREATE OR REPLACE TABLE income_statement_monthly AS
WITH f AS (
    SELECT month,
           sum(amount) FILTER (WHERE pnl_function = 'Revenue') AS revenue,
           sum(amount) FILTER (WHERE pnl_function = 'Cost of revenue') AS cost_of_revenue,
           sum(amount) FILTER (WHERE pnl_function = 'Sales and marketing') AS sales_and_marketing,
           sum(amount) FILTER (WHERE pnl_function = 'Research and development') AS research_and_development,
           sum(amount) FILTER (WHERE pnl_function = 'General and administrative') AS general_and_administrative
    FROM pnl_detail GROUP BY 1
)
SELECT month, revenue, cost_of_revenue,
       revenue - cost_of_revenue AS gross_profit,
       (revenue - cost_of_revenue) / revenue AS gross_margin,
       sales_and_marketing, research_and_development, general_and_administrative,
       sales_and_marketing + research_and_development + general_and_administrative AS operating_expenses,
       revenue - cost_of_revenue - sales_and_marketing - research_and_development - general_and_administrative AS operating_income,
       (revenue - cost_of_revenue - sales_and_marketing - research_and_development - general_and_administrative) / revenue AS operating_margin
FROM f ORDER BY month;

CREATE OR REPLACE TABLE income_statement_yearly AS
SELECT year(month) AS fiscal_year, count(*) AS months,
       sum(revenue) AS revenue, sum(cost_of_revenue) AS cost_of_revenue, sum(gross_profit) AS gross_profit,
       sum(gross_profit) / sum(revenue) AS gross_margin,
       sum(sales_and_marketing) AS sales_and_marketing, sum(research_and_development) AS research_and_development,
       sum(general_and_administrative) AS general_and_administrative, sum(operating_expenses) AS operating_expenses,
       sum(operating_income) AS operating_income, sum(operating_income) / sum(revenue) AS operating_margin,
       sum(sales_and_marketing) / sum(revenue) AS sm_pct_revenue,
       sum(research_and_development) / sum(revenue) AS rd_pct_revenue,
       sum(general_and_administrative) / sum(revenue) AS ga_pct_revenue
FROM income_statement_monthly GROUP BY 1 ORDER BY 1;

-- Balance sheet at each month end. Retained earnings are cumulative net income, so assets = liabilities + equity.
CREATE OR REPLACE TABLE balance_sheet_monthly AS
WITH bal AS (
    SELECT cal.month,
           sum(l.amount) FILTER (WHERE l.account_id = 1000) AS cash,
           sum(l.amount) FILTER (WHERE l.account_id = 1100) AS accounts_receivable,
           sum(l.amount) FILTER (WHERE l.account_id = 2000) AS accounts_payable,
           sum(l.amount) FILTER (WHERE l.account_id = 2100) AS accrued_commissions,
           sum(l.amount) FILTER (WHERE l.account_id = 2200) AS deferred_revenue,
           sum(l.amount) FILTER (WHERE l.account_id = 3000) AS paid_in_capital,
           sum(CASE WHEN l.account_type = 'Revenue' THEN l.amount WHEN l.account_type = 'Expense' THEN -l.amount ELSE 0 END) AS retained_earnings
    FROM calendar cal JOIN gl_lines l ON l.month <= cal.month
    GROUP BY 1
)
SELECT month, cash, accounts_receivable, cash + accounts_receivable AS total_assets,
       accounts_payable, accrued_commissions, deferred_revenue,
       accounts_payable + accrued_commissions + deferred_revenue AS total_liabilities,
       paid_in_capital, retained_earnings, paid_in_capital + retained_earnings AS total_equity
FROM bal ORDER BY month;

-- Cash flow by month: operating cash flow (free cash flow here, since there's no capex) and financing.
CREATE OR REPLACE TABLE cash_flow_monthly AS
SELECT month,
       sum(amount) FILTER (WHERE account_id = 1000 AND source <> 'financing' AND source <> 'opening') AS free_cash_flow,
       coalesce(sum(amount) FILTER (WHERE account_id = 1000 AND source = 'financing'), 0) AS financing_cash_flow
FROM gl_lines GROUP BY 1 ORDER BY 1;
