"""Build the Fieldstone Software analytics database and its outputs.

    .venv/bin/python build.py            # generate data, run every SQL file, run the close checks, export
    .venv/bin/python build.py --no-gen   # reuse data/raw

Runs sql/*.sql in order against a DuckDB database (fieldstone.duckdb), stops if any close check fails,
then exports the analysis tables to data/marts/ as CSV (the Excel model reads these).
"""

import subprocess
import sys
from pathlib import Path

import duckdb

ROOT = Path(__file__).resolve().parent
DB = ROOT / "fieldstone.duckdb"

EXPORTS = [
    "arr_monthly", "arr_waterfall", "arr_waterfall_yearly", "retention_ttm_rates", "cohort_retention", "retention_by_channel",
    "income_statement_monthly", "income_statement_yearly", "balance_sheet_monthly", "cash_flow_monthly", "headcount_monthly",
    "saas_scorecard_quarterly", "bookings_monthly", "rep_attainment_yearly", "sales_capacity_yearly", "funnel_yearly",
    "pipeline_coverage", "unit_economics_channel", "unit_economics_segment",
    "bva_account_ytd", "bva_function_monthly", "bva_income_statement_ytd", "bookings_bva_ytd", "arr_bva_ytd", "payroll_bva_ytd",
    "commission_statement", "commission_tieout_quarterly", "close_check_results",
    "fc_arr", "fc_pnl", "fc_backtest", "fy2026_outlook", "q4_bookings_gap",
]


def main() -> None:
    if "--no-gen" not in sys.argv:
        subprocess.run([sys.executable, str(ROOT / "generate" / "generate_data.py")], check=True, cwd=ROOT)
    DB.unlink(missing_ok=True)
    con = duckdb.connect(str(DB))
    con.execute("SET threads = 1")   # single-threaded sums add up in the same order, so outputs are byte-identical
    for f in sorted((ROOT / "sql").glob("*.sql")):
        con.execute(f.read_text())
        print(f"ran {f.name}")

    results = con.execute("SELECT check_name, measured, tolerance, status FROM close_check_results").fetchall()
    print("\nClose checks:")
    for name, measured, tol, status in results:
        print(f"  {status}  {name:<55} measured {measured:,.2f} (tolerance {tol:,.2f})")
    failed = [r for r in results if r[3] != "PASS"]
    if failed:
        sys.exit(f"\n{len(failed)} close check(s) failed")

    out = ROOT / "data" / "marts"
    out.mkdir(parents=True, exist_ok=True)
    for t in EXPORTS:
        # Sorted, so every build writes byte-identical files (DuckDB doesn't guarantee row order otherwise).
        con.execute(f"COPY (SELECT * FROM {t} ORDER BY ALL) TO '{out / (t + '.csv')}' (HEADER)")
    print(f"\nExported {len(EXPORTS)} tables to data/marts/")
    con.close()


if __name__ == "__main__":
    main()
