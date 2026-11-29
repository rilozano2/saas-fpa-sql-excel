"""Build the Fieldstone Software FY2027 operating plan workbook (excel/Fieldstone_FY2027_Plan.xlsx).

    .venv/bin/python excel/build_plan.py                 # complete workbook
    .venv/bin/python excel/build_plan.py --shell OUT     # Sales Capacity and Commissions left as build-it-yourself shells

Every calculation in the workbook is a live Excel formula. Python only does two things: it copies the starting
values out of data/marts and data/raw onto the Starting Point tab (each with its source file), and it lays out
the formulas. Excel computes every number.
"""

from __future__ import annotations

import re
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.formula import DataTableFormula

ROOT = Path(__file__).resolve().parent.parent
MARTS, RAW = ROOT / "data" / "marts", ROOT / "data" / "raw"
SHELL = "--shell" in sys.argv
args = [a for a in sys.argv[1:] if not a.startswith("--")]
OUT = Path(args[0]) if args else ROOT / "excel" / "Fieldstone_FY2027_Plan.xlsx"

SEGS = ["SMB", "Mid-Market", "Enterprise"]
MC = [get_column_letter(4 + i) for i in range(12)]      # D..O = Jan..Dec 2027
FY = "P"
FIRST, LAST = MC[0], MC[-1]

# ------------------------------------------------------------------ styles
ARIAL = "Arial"
BLUE, GREEN, BLACK, GREY = "0000FF", "008000", "000000", "595959"
F_KEY = PatternFill("solid", fgColor="FFFF00")
F_BUILD = PatternFill("solid", fgColor="FCE4D6")      # cells the user builds
F_SECTION = PatternFill("solid", fgColor="D9E1F2")
F_HEAD = PatternFill("solid", fgColor="1F3864")
THIN = Side(style="thin", color="A6A6A6")
CUR = '$#,##0;($#,##0);"-"'
PCT = '0.0%;(0.0%);"-"'
PCT2 = '0.00%;(0.00%);"-"'
NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
NUM2 = '0.00;(0.00);"-"'
MULT = '0.00"x";(0.00"x");"-"'
MON = '0.0" mo";(0.0" mo");"-"'
DATE = "mmm-yy"
LINK_RE = re.compile(r"^=(('[^']+'|[A-Za-z]+)!\$?[A-Z]{1,3}\$?\d+|[A-Z][A-Za-z_]+)$")


def put(ws, ref, v, fmt=None, bold=False, kind=None, fill=None, italic=False, wrap=False, size=10, color=None, align=None):
    c = ws[ref]
    c.value = v
    if kind is None:
        if isinstance(v, str) and v.startswith("="):
            kind = "link" if LINK_RE.match(v) and ("!" in v or v[1:] in NAMES) else "calc"
        elif isinstance(v, (int, float, datetime)) and not isinstance(v, bool):
            kind = "input"
        else:
            kind = "label"
    col = color or {"input": BLUE, "link": GREEN, "calc": BLACK, "label": BLACK, "note": GREY}[kind]
    c.font = Font(name=ARIAL, size=size, bold=bold, italic=italic or kind == "note", color=col)
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if wrap or align:
        c.alignment = Alignment(wrap_text=wrap, horizontal=align, vertical="top" if wrap else None)
    return c


def build(ws, ref, v, fmt=None, bold=False):
    """A cell the user builds in the shell version: blank with a fill; the formula in the full version."""
    if SHELL:
        c = ws[ref]
        c.value = None
        c.fill = F_BUILD
        if fmt:
            c.number_format = fmt
        c.font = Font(name=ARIAL, size=10, bold=bold)
        return c
    return put(ws, ref, v, fmt, bold)


def title(ws, text, sub=None):
    put(ws, "A1", text, bold=True, size=14)
    if sub:
        put(ws, "A2", sub, kind="note")


def section(ws, row, text, last="P"):
    for col in range(1, ws[f"{last}1"].column + 1):
        ws.cell(row=row, column=col).fill = F_SECTION
    put(ws, f"A{row}", text, bold=True)


def month_header(ws, label_b="", label_c=""):
    """Rows 3-4 on every monthly tab: quarter number and month dates, Jan to Dec 2027, plus FY total."""
    put(ws, "A4", "($ unless noted)", kind="note")
    put(ws, "B4", label_b, bold=True)
    put(ws, "C4", label_c, bold=True)
    for i, col in enumerate(MC):
        put(ws, f"{col}3", f"=ROUNDUP(MONTH({col}$4)/3,0)", fmt='"Q"0', align="right")
        put(ws, f"{col}4", "=Assumptions!$B$5" if i == 0 else f"=EDATE({MC[i - 1]}4,1)", fmt=DATE, bold=True, align="right")
    put(ws, f"{FY}4", "FY 2027", bold=True, align="right")
    for col in ["A", "B", "C"] + MC + [FY]:
        ws[f"{col}4"].border = Border(bottom=THIN)
    ws.freeze_panes = "D5"
    widths(ws, {"A": 46, "B": 13, "C": 13, **{c: 12.5 for c in MC}, FY: 14})


def widths(ws, d):
    for k, v in d.items():
        ws.column_dimensions[k].width = v


def months_row(ws, row, f, fmt=CUR, fy="sum", bold=False, user=False):
    """Write one monthly row. f(col, prev_col) returns the formula for that month."""
    for i, col in enumerate(MC):
        prev = MC[i - 1] if i else "C"
        (build if user else put)(ws, f"{col}{row}", f(col, prev), fmt, bold)
    if fy == "sum":
        (build if user else put)(ws, f"{FY}{row}", f"=SUM({FIRST}{row}:{LAST}{row})", fmt, bold)
    elif fy == "last":
        (build if user else put)(ws, f"{FY}{row}", f"={LAST}{row}", fmt, bold)
    elif fy == "first":
        (build if user else put)(ws, f"{FY}{row}", f"={FIRST}{row}", fmt, bold)
    elif fy:
        (build if user else put)(ws, f"{FY}{row}", fy, fmt, bold)


NAMES: dict[str, str] = {}


def name(wb, nm, ref):
    NAMES[nm] = ref
    wb.defined_names[nm] = DefinedName(nm, attr_text=ref)


# ------------------------------------------------------------------ data from the project
def load():
    d = {}
    m = lambda f: pd.read_csv(MARTS / f"{f}.csv")
    r = lambda f: pd.read_csv(RAW / f"{f}.csv")
    fc_arr = m("fc_arr")
    fc_arr["month"] = fc_arr["month"].str[:10]
    dec = fc_arr[fc_arr.month == "2026-12-01"].set_index("segment")
    d["dec_arr"] = {s: dec.loc[s, "ending_arr"] for s in SEGS}
    pc = m("pipeline_coverage")
    pcd = pc[pc.month == "2026-12-01"].set_index("segment")
    d["dec_book"] = {s: pcd.loc[s, "expected_bookings"] for s in SEGS}
    ism = m("income_statement_monthly")
    d["rev_oct"] = float(ism.loc[ism.month == "2026-10-01", "revenue"].iloc[0])
    d["rev_nov"] = fc_arr[fc_arr.month == "2026-11-01"]["revenue"].sum()
    d["rev_dec"] = fc_arr[fc_arr.month == "2026-12-01"]["revenue"].sum()

    emp = r("employees")
    act = emp[(emp.hire_period <= "2026-10") & emp.termination_period.isna()]
    g = act.groupby(["role", "department"]).agg(n=("employee_id", "count"), avg=("current_salary", "mean")).reset_index()
    d["roles"] = g
    hcm = m("headcount_monthly")
    d["hc_dept"] = hcm[hcm.month == "2026-10-01"].set_index("department")["headcount"].to_dict()

    reps = r("sales_reps")
    ar = reps[reps.termination_period.isna() & (reps.hire_period <= "2026-10")].copy()
    ar["seg_order"] = ar.segment.map({s: i for i, s in enumerate(SEGS)})
    d["roster"] = ar.sort_values(["seg_order", "hire_period", "rep_id"])[["rep_id", "segment", "hire_period"]].values.tolist()

    fp = m("fc_pnl")
    fp["month"] = fp["month"].str[:10]
    d["fc_dec"] = fp[fp.month == "2026-12-01"][["account_id", "account_name", "department", "pnl_function", "amount"]].fillna("").values.tolist()

    # FY2026 latest estimate by month and function: Jan-Oct actual, Nov-Dec forecast
    cols = {"Revenue": "revenue", "Cost of revenue": "cost_of_revenue", "Sales and marketing": "sales_and_marketing",
            "Research and development": "research_and_development", "General and administrative": "general_and_administrative"}
    ism26 = ism[ism.month.str[:4] == "2026"].sort_values("month")
    le = {k: list(ism26[v].astype(float)) for k, v in cols.items()}
    for mth in ("2026-11-01", "2026-12-01"):
        fm = fp[fp.month == mth].groupby("pnl_function")["amount"].sum()
        for k in cols:
            le[k].append(float(fm.get(k, 0.0)))
    d["le_months"] = le
    d["outlook"] = m("fy2026_outlook")[["line_item", "budget", "latest_estimate"]].values.tolist()

    aw = m("arr_waterfall")
    w26 = aw[(aw.month >= "2026-01-01") & (aw.month <= "2026-10-01")]
    fc_nd = fc_arr[fc_arr.month.isin(["2026-11-01", "2026-12-01"])]
    d["wf26"] = {}
    for s in SEGS:
        a = w26[w26.segment == s]
        f = fc_nd[fc_nd.segment == s]
        d["wf26"][s] = {
            "beg": float(aw[(aw.month == "2025-12-01") & (aw.segment == s)]["ending_arr"].iloc[0]),
            "new_act": a.new_arr.sum(), "exp_act": a.expansion_arr.sum(), "loss_act": (a.contraction_arr + a.churned_arr).sum(),
            "new_fc": f.new_arr.sum(), "exp_fc": f.expansion_arr.sum(), "loss_fc": f.churn_contraction_arr.sum(),
        }
    t12 = aw[(aw.month > "2025-10-01") & (aw.month <= "2026-10-01")]
    d["t12"] = {s: {"beg": t12[t12.segment == s].beginning_arr.sum(), "exp": t12[t12.segment == s].expansion_arr.sum(),
                    "loss": (t12[t12.segment == s].contraction_arr + t12[t12.segment == s].churned_arr).sum()} for s in SEGS}
    cust = r("customers")
    hid = cust.loc[cust.customer_name == "Halvorsen Freight", "customer_id"].iloc[0]
    ev = r("subscription_events")
    hv = ev[(ev.customer_id == hid) & (ev.event_type == "churn")]
    d["halvorsen"] = {"period": hv.period.iloc[0], "arr": -float(hv.mrr_change.iloc[0]) * 12}
    d["halv_open"] = float(ev[(ev.customer_id == hid) & (ev.event_type == "opening")].mrr_change.iloc[0]) * 12

    scy = m("sales_capacity_yearly")
    d["attain"] = {(int(y), s): (b, a) for y, s, b, a in scy[["fiscal_year", "segment", "bookings", "team_attainment"]].values}
    cs = m("commission_statement")
    cs = cs[cs.quarter <= "2026Q3"]
    d["comm_hist"] = cs.groupby("segment")[["bookings", "base_commission", "accelerator"]].sum().to_dict("index")

    bm = m("bookings_monthly")
    bt = bm[(bm.month > "2025-10-01") & (bm.month <= "2026-10-01")]
    d["mix"] = bt.groupby(["segment", "channel"])["new_arr_booked"].sum().to_dict()
    rc = m("retention_by_channel")
    d["chan_ret"] = rc[rc.month == "2025-10-01"].set_index("channel")[["nrr", "grr"]].to_dict("index")
    rt = m("retention_ttm_rates")
    tot = rt[(rt.month == "2026-10-01") & (rt.segment == "Total")].iloc[0]
    d["ttm"] = (float(tot.nrr), float(tot.grr))

    bs = m("balance_sheet_monthly")
    d["cash_oct"] = float(bs.loc[bs.month == "2026-10-01", "cash"].iloc[0])
    cf = m("cash_flow_monthly")
    d["fcf26"] = cf[(cf.month >= "2026-01-01") & (cf.month <= "2026-10-01")].free_cash_flow.sum()
    isy = m("income_statement_yearly").set_index("fiscal_year")
    d["rev25"] = float(isy.loc[2025, "revenue"])
    d["cashhist"] = {}
    for y in (2022, 2023, 2024, 2025):
        ann = aw[(aw.month == f"{y}-12-01") & (aw.segment != "SMB")].ending_arr.sum()
        d["cashhist"][y] = {"fcf": cf[cf.month.str[:4] == str(y)].free_cash_flow.sum(), "oi": float(isy.loc[y, "operating_income"]), "ann": ann}
    d["ann_oct26"] = aw[(aw.month == "2026-10-01") & (aw.segment != "SMB")].ending_arr.sum()
    return d


# ------------------------------------------------------------------ workbook
def main():
    D = load()
    wb = Workbook()
    wb.remove(wb.active)
    tabs = ["Cover", "Dashboard", "Scenarios", "Assumptions", "Starting Point", "Sales Capacity", "ARR", "Headcount",
            "P&L", "Commissions", "Metrics", "Checks"]
    W = {t: wb.create_sheet(t) for t in tabs}
    for ws in W.values():
        ws.sheet_view.showGridLines = False
    SP, SC, AS, SCN = "'Starting Point'", "'Sales Capacity'", "Assumptions", "Scenarios"
    R = {}   # row registry: R[key] = row number (or a dict)

    # ================================================================ Scenarios (the switch and the levers)
    ws = W["Scenarios"]
    title(ws, "Scenarios", "Pick a scenario in B3; every tab recalculates. The comparison table below is a live Excel What-If Data Table.")
    put(ws, "A3", "Active scenario (1 = Base, 2 = Downside, 3 = Upside)", bold=True)
    put(ws, "B3", 1, fmt="0", fill=F_KEY, bold=True)
    put(ws, "C3", "=INDEX($C$6:$E$6,$B$3)", bold=True)
    dv = DataValidation(type="list", formula1='"1,2,3"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add("B3")
    name(wb, "Scenario", "Scenarios!$B$3")
    for col, h in zip("ABCDEH", ["Lever", "Active", "Base", "Downside", "Upside", "Basis"]):
        put(ws, f"{col}6", h, bold=True, align=None if col in "AH" else "right")
        ws[f"{col}6"].border = Border(bottom=THIN)
    levers = [
        ("Ent_Attain", "Enterprise attainment of ramped quota", (0.84, 0.50, 1.00), PCT,
         "Base = 2022 to 2026 average weighted by quota (84%); Downside = a repeat of 2026 (49%); Upside = 2022 to 2025 average (100%). Enterprise closes 10 to 36 deals a year, so plan it as a range."),
        ("Hire_Slip", "AE hiring slip (months after planned start)", (3, 4, 2), "0",
         "2026 hires started 2.8 months late on average (2 to 4). Base plans on that; Upside assumes requisitions open a quarter earlier."),
        ("Churn_Mult", "Churn multiplier on normalized loss rates", (1.00, 1.25, 0.90), MULT,
         "1.00 = trailing 12-month churn and contraction with the one-time Halvorsen churn removed. Downside adds back a large-churn year."),
        ("Partner_Shift", "Share of Inbound programs budget moved to Partner", (0.15, 0.00, 0.30), PCT,
         "Partner customers keep 112% of revenue vs 92% for Inbound, and pay back in 19 months vs 27. Inbound-sourced bookings move to Partner in the same proportion."),
    ]
    for i, (nm, label, vals, fmt, basis) in enumerate(levers):
        row = 7 + i
        put(ws, f"A{row}", label)
        put(ws, f"B{row}", f"=INDEX(C{row}:E{row},Scenario)", fmt=fmt, bold=True)
        for col, v in zip("CDE", vals):
            put(ws, f"{col}{row}", v, fmt=fmt, fill=F_KEY)
        put(ws, f"H{row}", basis, kind="note", wrap=True)
        ws.row_dimensions[row].height = 42
        name(wb, nm, f"Scenarios!$B${row}")
    put(ws, "C5", "Scenario names", kind="note")
    for col, v in zip("CDE", ["Base", "Downside", "Upside"]):
        put(ws, f"{col}6", v, bold=True, align="right")
    widths(ws, {"A": 48, "B": 16, "C": 16, "D": 16, "E": 16, "F": 17, "G": 17, "H": 80})
    # comparison table is added after Metrics exists (needs its row numbers)

    # ================================================================ Starting Point (values from the project, with sources)
    ws = W["Starting Point"]
    title(ws, "Starting point: where FY2026 lands", "Values copied from the SQL outputs in data/marts and the raw extracts in data/raw (blue = pasted value). Rebuild with excel/build_plan.py after build.py.")
    widths(ws, {"A": 44, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, "G": 14, "H": 14, "I": 14, "J": 14, "K": 14, "L": 14, "M": 14, "N": 15, "O": 48})
    sp = {}
    row = 4

    def seg_head(row, src_col="F", extra=("Total",)):
        for col, h in zip("BCDE", SEGS + list(extra)):
            put(ws, f"{col}{row}", h, bold=True, align="right")
        put(ws, f"{src_col}{row}", "Source", bold=True)

    section(ws, row, "1. December 2026 forecast: the plan's opening ARR", last="O"); row += 1
    seg_head(row); row += 1
    put(ws, f"A{row}", "Ending ARR, December 2026 (forecast)")
    for col, s in zip("BCD", SEGS):
        put(ws, f"{col}{row}", round(D["dec_arr"][s], 2), CUR)
    put(ws, f"E{row}", f"=SUM(B{row}:D{row})", CUR, bold=True)
    put(ws, f"F{row}", "data/marts/fc_arr.csv (month 2026-12-01, ending_arr)", kind="note")
    sp["dec_arr"] = row; row += 1
    put(ws, f"A{row}", "Bookings forecast for December 2026 (start service Jan 2027)")
    for col, s in zip("BCD", SEGS):
        put(ws, f"{col}{row}", round(D["dec_book"][s], 2), CUR)
    put(ws, f"E{row}", f"=SUM(B{row}:D{row})", CUR, bold=True)
    put(ws, f"F{row}", "data/marts/pipeline_coverage.csv (2026-12-01, expected_bookings = pipeline x trailing win rate)", kind="note")
    sp["dec_book"] = row; row += 2

    section(ws, row, "2. Revenue for the last three months of 2026 (drives January to March marketing programs)", last="O"); row += 1
    for lbl, v, src in [("October 2026 revenue (actual)", D["rev_oct"], "data/marts/income_statement_monthly.csv"),
                        ("November 2026 revenue (forecast)", D["rev_nov"], "data/marts/fc_arr.csv (sum of revenue, 2026-11-01)"),
                        ("December 2026 revenue (forecast)", D["rev_dec"], "data/marts/fc_arr.csv (sum of revenue, 2026-12-01)")]:
        put(ws, f"A{row}", lbl); put(ws, f"B{row}", round(v, 2), CUR); put(ws, f"F{row}", src, kind="note")
        sp.setdefault("rev3", []).append(row); row += 1
    row += 1

    section(ws, row, "3. Headcount and salaries, October 2026 (the 2026 forecast holds October headcount through December)", last="O"); row += 1
    for col, h in zip("ABCD", ["Role", "Department", "Headcount", "Average salary"]):
        put(ws, f"{col}{row}", h, bold=True)
    put(ws, f"F{row}", "Source", bold=True); row += 1
    role_order = ["AE SMB", "AE Mid-Market", "AE Enterprise", "SDR", "Sales Manager", "Sales Ops", "Marketer", "CSM",
                  "Support Engineer", "Engineer", "G&A Staff"]
    rl = D["roles"].set_index("role")
    sp["role"] = {}
    for rname in role_order:
        put(ws, f"A{row}", rname); put(ws, f"B{row}", rl.loc[rname, "department"])
        put(ws, f"C{row}", int(rl.loc[rname, "n"]), NUM); put(ws, f"D{row}", round(float(rl.loc[rname, "avg"]), 2), CUR)
        sp["role"][rname] = row; row += 1
    put(ws, f"F{sp['role']['AE SMB']}", "data/raw/employees.csv (active October 2026: hired by 2026-10, no termination)", kind="note")
    put(ws, f"A{row}", "Total headcount", bold=True); put(ws, f"C{row}", f"=SUM(C{sp['role']['AE SMB']}:C{row - 1})", NUM, bold=True)
    sp["hc_total"] = row; row += 1
    put(ws, f"A{row}", "Memo: headcount by department, October 2026", kind="note"); row += 1
    sp["hc_dept"] = {}
    for dept in ["Sales", "Marketing", "Customer Success", "Support", "R&D", "G&A"]:
        put(ws, f"A{row}", dept); put(ws, f"C{row}", int(D["hc_dept"][dept]), NUM)
        put(ws, f"F{row}", "data/marts/headcount_monthly.csv (2026-10-01)", kind="note")
        sp["hc_dept"][dept] = row; row += 1
    row += 1

    section(ws, row, "4. AE roster, October 2026 (account executives on the team; all are on staff in January 2027)", last="O"); row += 1
    for col, h in zip("ABC", ["Rep", "Segment", "Start month"]):
        put(ws, f"{col}{row}", h, bold=True)
    put(ws, f"F{row}", "Source", bold=True); row += 1
    sp["roster0"] = row
    for rep, seg, hp in D["roster"]:
        put(ws, f"A{row}", rep, kind="input"); put(ws, f"B{row}", seg, kind="input")
        put(ws, f"C{row}", datetime.strptime(hp, "%Y-%m"), DATE)
        row += 1
    sp["roster1"] = row - 1
    put(ws, f"F{sp['roster0']}", "data/raw/sales_reps.csv (no termination, hired by 2026-10)", kind="note")
    row += 1

    section(ws, row, "5. December 2026 forecast cost run rate by account and department", last="O"); row += 1
    for col, h in zip("ABCDE", ["Account", "Account name", "Department", "Function", "December 2026"]):
        put(ws, f"{col}{row}", h, bold=True)
    put(ws, f"F{row}", "Source", bold=True); row += 1
    sp["fc0"] = row
    for acct, nm_, dept, fn, amt in D["fc_dec"]:
        put(ws, f"A{row}", int(acct), "0"); put(ws, f"B{row}", nm_, kind="input"); put(ws, f"C{row}", dept or "", kind="input")
        put(ws, f"D{row}", fn, kind="input"); put(ws, f"E{row}", round(amt, 2), CUR)
        row += 1
    sp["fc1"] = row - 1
    put(ws, f"F{sp['fc0']}", "data/marts/fc_pnl.csv (month 2026-12-01). Revenue and hosting follow revenue; commissions and partner fees follow bookings; the rest is the October run rate.", kind="note")
    row += 1

    section(ws, row, "6. FY2026 latest estimate by month (January to October actual, November and December forecast)", last="O"); row += 1
    put(ws, f"A{row}", "Line")
    for i in range(12):
        put(ws, f"{get_column_letter(2 + i)}{row}", datetime(2026, i + 1, 1), DATE, bold=True, kind="label")
    put(ws, f"N{row}", "FY 2026 LE", bold=True, align="right"); put(ws, f"O{row}", "Source", bold=True)
    sp["le_head"] = row; row += 1
    sp["le"] = {}
    for k, vals in D["le_months"].items():
        put(ws, f"A{row}", k)
        for i, v in enumerate(vals):
            put(ws, f"{get_column_letter(2 + i)}{row}", round(v, 2), CUR)
        put(ws, f"N{row}", f"=SUM(B{row}:M{row})", CUR, bold=True)
        sp["le"][k] = row; row += 1
    put(ws, f"O{sp['le']['Revenue']}", "Jan to Oct: data/marts/income_statement_monthly.csv; Nov and Dec: data/marts/fc_pnl.csv summed by pnl_function", kind="note")
    L = sp["le"]
    put(ws, f"A{row}", "Gross profit", bold=True)
    for i in range(13):
        c = get_column_letter(2 + i)
        put(ws, f"{c}{row}", f"={c}{L['Revenue']}-{c}{L['Cost of revenue']}", CUR, bold=True)
    sp["le_gp"] = row; row += 1
    put(ws, f"A{row}", "Operating income", bold=True)
    for i in range(13):
        c = get_column_letter(2 + i)
        put(ws, f"{c}{row}", f"={c}{sp['le_gp']}-{c}{L['Sales and marketing']}-{c}{L['Research and development']}-{c}{L['General and administrative']}", CUR, bold=True)
    sp["le_oi"] = row; row += 2

    section(ws, row, "7. FY2026 outlook as published by the SQL (for tie-out)", last="O"); row += 1
    for col, h in zip("ABC", ["Line item", "Budget", "Latest estimate"]):
        put(ws, f"{col}{row}", h, bold=True)
    put(ws, f"F{row}", "Source", bold=True); row += 1
    sp["outlook"] = {}
    for li, b, le in D["outlook"]:
        put(ws, f"A{row}", li); put(ws, f"B{row}", round(b, 2), CUR); put(ws, f"C{row}", round(le, 2), CUR)
        sp["outlook"][li] = row; row += 1
    put(ws, f"F{sp['outlook']['Revenue']}", "data/marts/fy2026_outlook.csv", kind="note")
    row += 1

    section(ws, row, "8. FY2026 ARR waterfall (January to October actual, November and December forecast)", last="O"); row += 1
    seg_head(row); row += 1
    wf = D["wf26"]
    sp["wf"] = {}
    for key, lbl, src in [("beg", "Beginning ARR (December 2025)", "data/marts/arr_waterfall.csv (2025-12-01 ending_arr)"),
                          ("new", "New ARR in service", "arr_waterfall.csv Jan to Oct 2026 + fc_arr.csv Nov and Dec"),
                          ("exp", "Expansion", "same"),
                          ("loss", "Churn and contraction", "same")]:
        put(ws, f"A{row}", lbl)
        for col, s in zip("BCD", SEGS):
            v = wf[s]["beg"] if key == "beg" else wf[s][f"{key}_act"] + wf[s][f"{key}_fc"]
            put(ws, f"{col}{row}", round(v, 2), CUR)
        put(ws, f"E{row}", f"=SUM(B{row}:D{row})", CUR, bold=True)
        put(ws, f"F{row}", src, kind="note")
        sp["wf"][key] = row; row += 1
    put(ws, f"A{row}", "Ending ARR (December 2026)", bold=True)
    for col in "BCDE":
        put(ws, f"{col}{row}", f"=SUM({col}{sp['wf']['beg']}:{col}{sp['wf']['loss']})", CUR, bold=True)
    sp["wf"]["end"] = row; row += 2

    section(ws, row, "9. Retention inputs: trailing 12 months, November 2025 to October 2026", last="O"); row += 1
    seg_head(row, extra=()); row += 1
    sp["t12"] = {}
    for key, lbl in [("beg", "Sum of monthly beginning ARR"), ("exp", "Expansion ARR"), ("loss", "Churn and contraction ARR")]:
        put(ws, f"A{row}", lbl)
        for col, s in zip("BCD", SEGS):
            put(ws, f"{col}{row}", round(D["t12"][s][key], 2), CUR)
        put(ws, f"F{row}", "data/marts/arr_waterfall.csv", kind="note")
        sp["t12"][key] = row; row += 1
    put(ws, f"A{row}", "One-time churn: Halvorsen Freight (largest customer)")
    put(ws, f"B{row}", 0, CUR); put(ws, f"C{row}", 0, CUR); put(ws, f"D{row}", round(D["halvorsen"]["arr"], 2), CUR)
    put(ws, f"F{row}", f"data/raw/subscription_events.csv: churn in {D['halvorsen']['period']} at {D['halvorsen']['arr']:,.0f} ARR ({D['halv_open']:,.0f} when the data starts in Jan 2022)", kind="note")
    sp["t12"]["oneoff"] = row; row += 2

    section(ws, row, "10. Quota attainment history (bookings and team attainment of ramped quota)", last="O"); row += 1
    put(ws, f"A{row}", "Year"); put(ws, f"B{row}", "SMB bookings", bold=True); put(ws, f"C{row}", "SMB attain.", bold=True)
    put(ws, f"D{row}", "MM bookings", bold=True); put(ws, f"E{row}", "MM attain.", bold=True)
    put(ws, f"F{row}", "Ent bookings", bold=True); put(ws, f"G{row}", "Ent attain.", bold=True)
    put(ws, f"H{row}", "Source", bold=True); row += 1
    sp["att0"] = row
    for y in range(2022, 2027):
        put(ws, f"A{row}", str(y), kind="label")
        for j, s in enumerate(SEGS):
            b, a = D["attain"][(y, s)]
            put(ws, f"{get_column_letter(2 + 2 * j)}{row}", round(float(b), 2), CUR)
            put(ws, f"{get_column_letter(3 + 2 * j)}{row}", float(a), PCT)
        row += 1
    sp["att1"] = row - 1
    put(ws, f"H{sp['att0']}", "data/marts/sales_capacity_yearly.csv (2026 = January to October)", kind="note")
    for lbl, r0 in [("Weighted average 2022 to 2026", sp["att0"]), ("Weighted average 2022 to 2025", sp["att0"])]:
        r1 = sp["att1"] if "2026" in lbl else sp["att1"] - 1
        put(ws, f"A{row}", lbl, bold=True)
        for j in range(3):
            b, a = get_column_letter(2 + 2 * j), get_column_letter(3 + 2 * j)
            put(ws, f"{a}{row}", f"=SUM({b}{r0}:{b}{r1})/SUMPRODUCT({b}{r0}:{b}{r1}/{a}{r0}:{a}{r1})", PCT, bold=True)
        sp["att_w26" if "2026" in lbl else "att_w25"] = row; row += 1
    row += 1

    section(ws, row, "11. Commission history, 2022 Q1 to 2026 Q3 (complete quarters)", last="O"); row += 1
    seg_head(row, extra=()); row += 1
    sp["ch"] = {}
    for key, lbl in [("bookings", "Bookings"), ("base_commission", "Base commission"), ("accelerator", "Accelerator paid")]:
        put(ws, f"A{row}", lbl)
        for col, s in zip("BCD", SEGS):
            put(ws, f"{col}{row}", round(float(D["comm_hist"][s][key]), 2), CUR)
        put(ws, f"F{row}", "data/marts/commission_statement.csv", kind="note")
        sp["ch"][key] = row; row += 1
    row += 1

    section(ws, row, "12. Bookings by channel, trailing 12 months (November 2025 to October 2026)", last="O"); row += 1
    seg_head(row, extra=()); row += 1
    sp["mix"] = {}
    for ch in ["Inbound", "Outbound", "Partner"]:
        put(ws, f"A{row}", ch)
        for col, s in zip("BCD", SEGS):
            put(ws, f"{col}{row}", round(float(D["mix"].get((s, ch), 0.0)), 2), CUR)
        put(ws, f"F{row}", "data/marts/bookings_monthly.csv", kind="note")
        sp["mix"][ch] = row; row += 1
    row += 1

    section(ws, row, "13. Net revenue retention by channel (trailing 12 months to October 2025)", last="O"); row += 1
    put(ws, f"B{row}", "NRR", bold=True, align="right"); put(ws, f"C{row}", "GRR", bold=True, align="right"); put(ws, f"F{row}", "Source", bold=True); row += 1
    sp["chret"] = {}
    for ch in ["Inbound", "Outbound", "Partner"]:
        put(ws, f"A{row}", ch); put(ws, f"B{row}", D["chan_ret"][ch]["nrr"], PCT); put(ws, f"C{row}", D["chan_ret"][ch]["grr"], PCT)
        put(ws, f"F{row}", "data/marts/retention_by_channel.csv (2025-10-01)", kind="note")
        sp["chret"][ch] = row; row += 1
    row += 1

    section(ws, row, "14. Cash and other starting values", last="O"); row += 1
    def kv(key, lbl, v, fmt, src):
        nonlocal row
        put(ws, f"A{row}", lbl); put(ws, f"B{row}", v, fmt)
        if src:
            put(ws, f"F{row}", src, kind="note")
        sp[key] = row; row += 1
    kv("cash_oct", "Cash, October 2026", round(D["cash_oct"], 2), CUR, "data/marts/balance_sheet_monthly.csv")
    kv("fcf26a", "Free cash flow, January to October 2026", round(D["fcf26"], 2), CUR, "data/marts/cash_flow_monthly.csv")
    kv("ann_oct", "Mid-Market + Enterprise ARR, October 2026", round(D["ann_oct26"], 2), CUR, "data/marts/arr_waterfall.csv (annual-billed segments)")
    kv("rev25", "Revenue, FY2025", round(D["rev25"], 2), CUR, "data/marts/income_statement_yearly.csv")
    kv("nrr_ttm", "Net revenue retention, TTM to October 2026", D["ttm"][0], PCT, "data/marts/retention_ttm_rates.csv (Total)")
    kv("grr_ttm", "Gross revenue retention, TTM to October 2026", D["ttm"][1], PCT, "data/marts/retention_ttm_rates.csv (Total)")
    kv("hc_dec26", "Headcount, December 2026 (October held flat)", f"=C{sp['hc_total']}", NUM, "")
    row += 1
    put(ws, f"A{row}", "Cash conversion history", bold=True)
    for col, h in zip("BCDE", ["Free cash flow", "Operating income", "MM + Ent ARR (Dec)", "Cash per $ of added ARR"]):
        put(ws, f"{col}{row}", h, bold=True, align="right", wrap=True)
    put(ws, f"F{row}", "Source", bold=True); row += 1
    sp["cash0"] = row
    for y in (2022, 2023, 2024, 2025):
        h = D["cashhist"][y]
        put(ws, f"A{row}", str(y), kind="label")
        put(ws, f"B{row}", round(h["fcf"], 2), CUR); put(ws, f"C{row}", round(h["oi"], 2), CUR); put(ws, f"D{row}", round(h["ann"], 2), CUR)
        if y > 2022:
            put(ws, f"E{row}", f"=(B{row}-C{row})/(D{row}-D{row - 1})", NUM2)
        row += 1
    put(ws, f"F{sp['cash0']}", "cash_flow_monthly.csv, income_statement_yearly.csv, arr_waterfall.csv. Each $1 of added annual-billed ARR brings cash in ahead of revenue (billed 12 months up front).", kind="note")
    put(ws, f"A{row}", "Average 2023 to 2025", bold=True); put(ws, f"E{row}", f"=AVERAGE(E{sp['cash0'] + 1}:E{row - 1})", NUM2, bold=True)
    sp["cash_k"] = row; row += 2
    put(ws, f"A{row}", "Estimated November and December 2026 free cash flow", bold=True)
    put(ws, f"B{row}", f"=L{sp['le_oi']}+M{sp['le_oi']}+E{sp['cash_k']}*(C{sp['dec_arr']}+D{sp['dec_arr']}-B{sp['ann_oct']})", CUR, bold=True)
    put(ws, f"F{row}", "Forecast operating income + cash conversion x growth in annual-billed ARR (October to December). An estimate: the SQL forecast does not project cash.", kind="note")
    sp["fcf_nd"] = row; row += 1
    put(ws, f"A{row}", "Estimated cash, December 2026", bold=True)
    put(ws, f"B{row}", f"=B{sp['cash_oct']}+B{sp['fcf_nd']}", CUR, bold=True); sp["cash_dec"] = row; row += 1
    put(ws, f"A{row}", "Estimated free cash flow, FY2026", bold=True)
    put(ws, f"B{row}", f"=B{sp['fcf26a']}+B{sp['fcf_nd']}", CUR, bold=True); sp["fcf26"] = row; row += 1

    # ================================================================ Assumptions
    ws = W["Assumptions"]
    title(ws, "Assumptions", "Blue = input you can change. Green = link to another tab. Black = formula. Yellow = key planning lever.")
    widths(ws, {"A": 50, "B": 14, "C": 14, "D": 14, "E": 14, "F": 14, **{c: 11 for c in "GHIJKLMNO"}, "P": 12, "Q": 60})
    a = {}
    put(ws, "A5", "Plan start month", bold=True); put(ws, "B5", datetime(2027, 1, 1), DATE, fill=F_KEY)
    put(ws, "D5", "All monthly tabs run January to December 2027 from this cell.", kind="note")
    row = 7
    section(ws, row, "Scenario levers (set them on the Scenarios tab; active values shown here)", last="Q"); row += 1
    for nm, label, *_ in levers:
        put(ws, f"A{row}", label); put(ws, f"B{row}", f"={nm}", PCT if nm in ("Ent_Attain", "Partner_Shift") else (MULT if nm == "Churn_Mult" else "0"))
        row += 1
    row += 1

    section(ws, row, "Sales capacity", last="Q"); row += 1
    put(ws, f"A{row}", "AE ramp: share of full quota by month since start", bold=True); row += 1
    a["ramp0"] = row
    for k, v in enumerate([0.0, 0.15, 0.35, 0.60, 0.80, 1.00]):
        put(ws, f"A{row}", f"  Month {k}" + (" (start month)" if k == 0 else " and after" if k == 5 else ""))
        put(ws, f"B{row}", v, PCT)
        row += 1
    name(wb, "Ramp_Curve", f"Assumptions!$B${a['ramp0']}:$B${row - 1}")
    put(ws, f"D{a['ramp0']}", "generate/generate_data.py RAMP; same ramp the SQL uses for ramped quota (sql/00_load.sql)", kind="note")
    put(ws, f"A{row}", "AE turnover: capacity lost to departures and backfill ramp"); put(ws, f"B{row}", 0.04, PCT, fill=F_KEY)
    put(ws, f"D{row}", "About 3 AE departures a year in 2025 and 2026 (data/raw/sales_reps.csv); each costs about 5 ramped months (2 vacant + backfill ramp), roughly 15 of 400 ramped AE-months.", kind="note")
    name(wb, "Turnover_Haircut", f"Assumptions!$B${row}"); row += 2

    for col, h in zip("BCDE", SEGS + ["Source / basis"]):
        put(ws, f"{col}{row}", h, bold=True, align="right" if col != "E" else None)
        ws[f"{col}{row}"].border = Border(bottom=THIN)
    row += 1
    a["quota"] = row; put(ws, f"A{row}", "Annual quota per fully ramped AE")
    for col, v in zip("BCD", [430_000, 720_000, 1_100_000]):
        put(ws, f"{col}{row}", v, CUR)
    put(ws, f"E{row}", "data/raw/commission_plan.csv", kind="note"); row += 1
    a["attain"] = row; put(ws, f"A{row}", "Plan attainment of ramped quota")
    put(ws, f"B{row}", 0.77, PCT, fill=F_KEY); put(ws, f"C{row}", 0.86, PCT, fill=F_KEY); put(ws, f"D{row}", "=Ent_Attain", PCT)
    put(ws, f"E{row}", "SMB and Mid-Market: 2022 to 2026 weighted average, rounded (row below). Enterprise: scenario lever.", kind="note"); row += 1
    a["att_hist"] = row; put(ws, f"A{row}", "  Memo: 2022 to 2026 weighted average")
    for col, c2 in zip("BCD", "CEG"):
        put(ws, f"{col}{row}", f"={SP}!{c2}{sp['att_w26']}", PCT)
    row += 1
    put(ws, f"A{row}", "  Memo: 2022 to 2025 weighted average")
    for col, c2 in zip("BCD", "CEG"):
        put(ws, f"{col}{row}", f"={SP}!{c2}{sp['att_w25']}", PCT)
    row += 1
    a["comm"] = row; put(ws, f"A{row}", "Commission: base rate on first-year ACV")
    for col, v in zip("BCD", [0.10, 0.09, 0.08]):
        put(ws, f"{col}{row}", v, PCT)
    put(ws, f"E{row}", "data/raw/commission_plan.csv", kind="note"); row += 1
    a["floor"] = row; put(ws, f"A{row}", "Commission: share of bookings above individual quota (floor)")
    for col in "BCD":
        put(ws, f"{col}{row}", f"={SP}!{col}{sp['ch']['accelerator']}/({col}{a['comm']}*(Accel_Mult-1))/{SP}!{col}{sp['ch']['bookings']}", PCT)
    put(ws, f"E{row}", "History: even when a team misses quota, some reps beat their own quarter. Accelerator paid / (rate x 0.5) / bookings, 2022 Q1 to 2026 Q3.", kind="note"); row += 1
    a["inb"] = row; put(ws, f"A{row}", "Bookings mix: Inbound share")
    for col in "BCD":
        put(ws, f"{col}{row}", f"={SP}!{col}{sp['mix']['Inbound']}/SUM({SP}!{col}{sp['mix']['Inbound']}:{col}{sp['mix']['Partner']})", PCT)
    put(ws, f"E{row}", "Trailing 12 months (Starting Point section 12)", kind="note"); row += 1
    a["prt"] = row; put(ws, f"A{row}", "Bookings mix: Partner share")
    for col in "BCD":
        put(ws, f"{col}{row}", f"={SP}!{col}{sp['mix']['Partner']}/SUM({SP}!{col}{sp['mix']['Inbound']}:{col}{sp['mix']['Partner']})", PCT)
    row += 2

    put(ws, f"A{row}", "Bookings seasonality (index, averages 1.00)", bold=True)
    for i, col in enumerate(MC):
        put(ws, f"{col}{row}", f"={col}{row + 1}*0+DATE(YEAR(Assumptions!$B$5),MONTH(Assumptions!$B$5)+{i},1)" if False else
            f"=EDATE($B$5,{i})", DATE, bold=True, align="right")
    put(ws, f"{FY}{row}", "Average", bold=True, align="right")
    row += 1
    a["season"] = row
    put(ws, f"A{row}", "  Seasonality index")
    for col, v in zip(MC, [0.75, 0.85, 1.15, 0.85, 0.95, 1.15, 0.80, 0.90, 1.15, 0.95, 1.05, 1.45]):
        put(ws, f"{col}{row}", v, NUM2)
    put(ws, f"{FY}{row}", f"=AVERAGE({FIRST}{row}:{LAST}{row})", NUM2)
    put(ws, f"Q{row}", "Quarter-end and year-end pushes; the company planning curve (generate_data.py SEASON), same as the FY2026 budget", kind="note")
    row += 2

    put(ws, f"A{row}", "AE hiring plan, FY2027", bold=True)
    put(ws, f"B{row}", "Segment", bold=True); put(ws, f"C{row}", "Planned start", bold=True, align="right")
    put(ws, f"E{row}", "Planned start = requisition target date. Actual start = planned + hiring slip (Scenarios). Requisitions open a quarter early, so planned starts are front-loaded.", kind="note")
    row += 1
    a["plan0"] = row
    for k, (seg, mth) in enumerate([("SMB", 1), ("SMB", 6), ("Mid-Market", 1), ("Mid-Market", 3), ("Mid-Market", 5), ("Mid-Market", 8),
                                    ("Enterprise", 1), ("Enterprise", 4)]):
        put(ws, f"A{row}", f"  Planned hire {k + 1}")
        put(ws, f"B{row}", seg, kind="input", align="right")
        put(ws, f"C{row}", datetime(2027, mth, 1), DATE)
        row += 1
    a["plan1"] = row - 1
    put(ws, f"E{a['plan0'] + 1}", "Two SMB (LTV to CAC is 2.5x, below 3x), four Mid-Market (the volume engine), two Enterprise (lumpy; hire carefully).", kind="note")
    row += 1

    section(ws, row, "Retention: monthly rates, trailing 12 months to October 2026, one-time events removed", last="Q"); row += 1
    for col, h in zip("BCDE", SEGS + ["Source / basis"]):
        put(ws, f"{col}{row}", h, bold=True, align="right" if col != "E" else None)
        ws[f"{col}{row}"].border = Border(bottom=THIN)
    row += 1
    a["exp_rep"] = row; put(ws, f"A{row}", "Expansion rate, as reported")
    for col in "BCD":
        put(ws, f"{col}{row}", f"={SP}!{col}{sp['t12']['exp']}/{SP}!{col}{sp['t12']['beg']}", PCT2)
    put(ws, f"E{row}", "Expansion / sum of monthly beginning ARR (the same method as sql/10_forecast.sql)", kind="note"); row += 1
    a["exp_one"] = row; put(ws, f"A{row}", "One-time expansion removed ($)")
    for col in "BCD":
        put(ws, f"{col}{row}", 0, CUR)
    put(ws, f"E{row}", "None in this window: the January 2025 price increase is outside it. The 5% uplift at annual renewals is ongoing policy, so it stays.", kind="note"); row += 1
    a["exp"] = row; put(ws, f"A{row}", "Expansion rate, normalized (used in the plan)", bold=True)
    for col in "BCD":
        put(ws, f"{col}{row}", f"=({SP}!{col}{sp['t12']['exp']}-{col}{a['exp_one']})/{SP}!{col}{sp['t12']['beg']}", PCT2, bold=True)
    row += 1
    a["loss_rep"] = row; put(ws, f"A{row}", "Churn and contraction rate, as reported")
    for col in "BCD":
        put(ws, f"{col}{row}", f"=-{SP}!{col}{sp['t12']['loss']}/{SP}!{col}{sp['t12']['beg']}", PCT2)
    row += 1
    a["loss_one"] = row; put(ws, f"A{row}", "One-time churn removed ($)")
    for col in "BCD":
        put(ws, f"{col}{row}", f"={SP}!{col}{sp['t12']['oneoff']}", CUR)
    put(ws, f"E{row}", "Halvorsen Freight, the largest customer, left at its August 2026 renewal. A one-off; leaving it in would double Enterprise churn.", kind="note"); row += 1
    a["loss_norm"] = row; put(ws, f"A{row}", "Churn and contraction rate, normalized")
    for col in "BCD":
        put(ws, f"{col}{row}", f"=(-{SP}!{col}{sp['t12']['loss']}-{col}{a['loss_one']})/{SP}!{col}{sp['t12']['beg']}", PCT2)
    row += 1
    a["loss"] = row; put(ws, f"A{row}", "Churn and contraction rate, plan (normalized x churn lever)", bold=True)
    for col in "BCD":
        put(ws, f"{col}{row}", f"={col}{a['loss_norm']}*Churn_Mult", PCT2, bold=True)
    row += 2

    section(ws, row, "People and cost drivers", last="Q"); row += 1
    scal = [
        ("Merit", "Merit raise each January", 0.04, PCT, "generate_data.py MERIT_RAISE"),
        ("Payroll_Load", "Payroll taxes and benefits (% of salary)", 0.23, PCT, "generate_data.py PAYROLL_LOAD"),
        ("Fill_Rate", "Share of open non-AE roles filled each month", 0.50, PCT, "generate_data.py FILL_RATE: recruiting closes half the gap to the planning ratio each month"),
        ("Software_Per_Head", "Software and tools per employee per month", 300, CUR, "generate_data.py SOFTWARE_PER_HEAD"),
        ("Rent_Per_Head", "Rent and facilities per employee per month (G&A)", 700, CUR, "generate_data.py RENT_PER_HEAD"),
        ("Travel_Per_AE", "Travel per AE per month (Sales)", 1500, CUR, "generate_data.py TRAVEL_PER_AE"),
        ("Prof_Fees", "Professional fees per month (G&A)", 35000, CUR, "generate_data.py PROF_FEES"),
        ("Audit_Fee", "Annual audit fee", 120000, CUR, "generate_data.py AUDIT_FEE"),
        ("Audit_Month", "Audit fee month (1 to 12)", 3, "0", "Billed each March"),
        ("Hosting_Pct", "Hosting: variable (% of revenue)", 0.11, PCT, "generate_data.py HOSTING_PCT"),
        ("Hosting_Fixed", "Hosting: fixed per month", 40000, CUR, "generate_data.py HOSTING_FIXED"),
        ("Mkt_Pct", "Marketing programs (% of trailing 3-month average revenue)", 0.14, PCT, "generate_data.py MARKETING_PROGRAMS"),
        ("Mkt_Inbound", "Programs split: Inbound", 0.75, PCT, "generate_data.py MARKETING_SPLIT"),
        ("Mkt_Outbound", "Programs split: Outbound", 0.15, PCT, "generate_data.py MARKETING_SPLIT"),
        ("Mkt_Partner", "Programs split: Partner", 0.10, PCT, "generate_data.py MARKETING_SPLIT"),
        ("Partner_Fee", "Partner referral fee (% of first-year ACV)", 0.15, PCT, "generate_data.py PARTNER_FEE"),
        ("Accel_Mult", "Commission accelerator on bookings above quarterly quota", 1.5, MULT, "data/raw/commission_plan.csv"),
        ("Cash_Conv", "Cash per $1 of added Mid-Market + Enterprise ARR", f"={SP}!E{sp['cash_k']}", NUM2, "2023 to 2025 average (Starting Point section 14): annual plans are billed up front"),
    ]
    for nm, label, v, fmt, src in scal:
        put(ws, f"A{row}", label); put(ws, f"B{row}", v, fmt); put(ws, f"D{row}", src, kind="note")
        name(wb, nm, f"Assumptions!$B${row}")
        row += 1
    row += 1
    put(ws, f"A{row}", "Headcount planning ratios (non-sales)", bold=True)
    for col, h in zip("BCDEF", ["Department", "Base heads", "ARR $M per head", "Salary Oct-26", "Plan salary"]):
        put(ws, f"{col}{row}", h, bold=True, align="right", wrap=True)
    put(ws, f"G{row}", "Target heads = ROUND(base + ARR in $M / ARR per head). Source: generate_data.py HC_TARGET; salaries Starting Point section 3 + merit.", kind="note")
    row += 1
    a["ratio"] = {}
    for role, dept, base, per in [("Marketer", "Marketing", 4, 2.6), ("CSM", "Customer Success", 2, 1.5), ("Support Engineer", "Support", 2, 1.8),
                                  ("Engineer", "R&D", 16, 0.85), ("G&A Staff", "G&A", 5, 2.8)]:
        put(ws, f"A{row}", f"  {role}"); put(ws, f"B{row}", dept, kind="label", align="right")
        put(ws, f"C{row}", base, NUM); put(ws, f"D{row}", per, NUM2)
        put(ws, f"E{row}", f"={SP}!D{sp['role'][role]}", CUR); put(ws, f"F{row}", f"=E{row}*(1+Merit)", CUR)
        a["ratio"][role] = row; row += 1
    row += 1
    put(ws, f"A{row}", "Sales roles", bold=True)
    for col, h in zip("BCDEF", ["Department", "Ratio", "", "Salary Oct-26", "Plan salary"]):
        put(ws, f"{col}{row}", h, bold=True, align="right")
    row += 1
    a["sales"] = {}
    for role, ratio, note in [("AE SMB", None, "From Sales Capacity"), ("AE Mid-Market", None, "From Sales Capacity"), ("AE Enterprise", None, "From Sales Capacity"),
                              ("SDR", 0.5, "SDRs per Mid-Market + Enterprise AE (rounded up)"), ("Sales Manager", 7, "AEs per manager (rounded up)"),
                              ("Sales Ops", 15, "One plus one per 15 AEs")]:
        put(ws, f"A{row}", f"  {role}"); put(ws, f"B{row}", "Sales", kind="label", align="right")
        if ratio is not None:
            put(ws, f"C{row}", ratio, NUM2 if ratio < 1 else NUM)
        put(ws, f"E{row}", f"={SP}!D{sp['role'][role]}", CUR); put(ws, f"F{row}", f"=E{row}*(1+Merit)", CUR)
        put(ws, f"G{row}", note, kind="note")
        a["sales"][role] = row; row += 1

    # ================================================================ Sales Capacity (user-built tab)
    ws = W["Sales Capacity"]
    title(ws, "Sales capacity: AE hiring, ramp and bookings",
          "YOUR TAB. Orange cells are yours to build (see the build guide). Bookings by segment feed ARR, Commissions and the P&L." if SHELL else
          "AE roster x ramp x quota x attainment x seasonality = bookings. Bookings feed ARR, Commissions and the P&L.")
    month_header(ws, "Segment", "Start month")
    sc = {}
    row = 6
    section(ws, row, "A. AE roster: ramp factor by month (0 = not started yet, 100% = fully ramped)"); row += 1
    sc["r0"] = row
    for k in range(sp["roster1"] - sp["roster0"] + 1):
        srow = sp["roster0"] + k
        put(ws, f"A{row}", f"={SP}!A{srow}"); put(ws, f"B{row}", f"={SP}!B{srow}"); put(ws, f"C{row}", f"={SP}!C{srow}", DATE)
        row += 1
    sc["exist1"] = row - 1
    for k in range(a["plan1"] - a["plan0"] + 1):
        arow = a["plan0"] + k
        put(ws, f"A{row}", f"=Assumptions!A{arow}"); put(ws, f"B{row}", f"=Assumptions!B{arow}")
        build(ws, f"C{row}", f"=EDATE(Assumptions!C{arow},Hire_Slip)", DATE)
        row += 1
    sc["r1"] = row - 1
    for r_ in range(sc["r0"], sc["r1"] + 1):
        for col in MC:
            k = f"((YEAR({col}$4)-YEAR($C{r_}))*12+MONTH({col}$4)-MONTH($C{r_}))"
            build(ws, f"{col}{r_}", f"=IF({col}$4<$C{r_},0,INDEX(Ramp_Curve,MIN({k},5)+1))", '0%;;"-"')
    rng = lambda c: f"${c}${sc['r0']}:${c}${sc['r1']}"
    row += 1
    section(ws, row, "B. Capacity and bookings by segment"); row += 1
    sc["seg"] = {}
    for j, s in enumerate(SEGS):
        acol = "BCD"[j]
        put(ws, f"A{row}", s, bold=True); row += 1
        rr = {}
        rr["aes"] = row; put(ws, f"A{row}", "  AEs on the team (end of month)"); put(ws, f"B{row}", s, kind="label")
        months_row(ws, row, lambda c, p: f'=COUNTIFS({rng("B")},$B{row},{rng("C")},"<="&{c}$4)', NUM, fy="last", user=True); row += 1
        rr["ramped"] = row; put(ws, f"A{row}", "  Ramped AEs (full-quota equivalents)"); put(ws, f"B{row}", s, kind="label")
        months_row(ws, row, lambda c, p: f'=SUMIF({rng("B")},$B{row},{c}${sc["r0"]}:{c}${sc["r1"]})', NUM2, user=True); row += 1
        rr["quota"] = row; put(ws, f"A{row}", "  Ramped quota capacity, after AE turnover"); put(ws, f"C{row}", f"=Assumptions!{acol}{a['quota']}", CUR)
        months_row(ws, row, lambda c, p: f"={c}{row - 1}*$C{row}/12*(1-Turnover_Haircut)", CUR, user=True); row += 1
        rr["season"] = row; put(ws, f"A{row}", "  Seasonality index")
        months_row(ws, row, lambda c, p: f"=Assumptions!{c}${a['season']}", NUM2, fy=f"=AVERAGE({FIRST}{row}:{LAST}{row})"); row += 1
        rr["attain"] = row; put(ws, f"A{row}", "  Plan attainment of ramped quota"); put(ws, f"C{row}", f"=Assumptions!{acol}{a['attain']}", PCT)
        months_row(ws, row, lambda c, p: f"=$C{row}", PCT, fy=None); row += 1
        rr["book"] = row; put(ws, f"A{row}", f"  Bookings: new ARR signed, {s}", bold=True)
        months_row(ws, row, lambda c, p: f"={c}{rr['quota']}*{c}{rr['attain']}*{c}{rr['season']}", CUR, bold=True, user=True); row += 1
        sc["seg"][s] = rr
        row += 1
    put(ws, f"A{row}", "Total", bold=True); row += 1
    sc["aes_tot"] = row; put(ws, f"A{row}", "  AEs on the team (end of month)")
    months_row(ws, row, lambda c, p: "=" + "+".join(f"{c}{sc['seg'][s]['aes']}" for s in SEGS), NUM, fy="last", user=True); row += 1
    sc["ramped_tot"] = row; put(ws, f"A{row}", "  Ramped AEs (FY = ramped AE-months)")
    months_row(ws, row, lambda c, p: "=" + "+".join(f"{c}{sc['seg'][s]['ramped']}" for s in SEGS), NUM1, user=True); row += 1
    sc["book_tot"] = row; put(ws, f"A{row}", "  Bookings: new ARR signed", bold=True)
    months_row(ws, row, lambda c, p: "=" + "+".join(f"{c}{sc['seg'][s]['book']}" for s in SEGS), CUR, bold=True, user=True); row += 1

    # ================================================================ ARR
    ws = W["ARR"]
    title(ws, "ARR waterfall by segment", "Deals signed in a month start service the next month. Expansion and churn at normalized trailing rates. Revenue = one month of ARR in service (ending ARR / 12), the same convention as the actuals.")
    month_header(ws, "", "Rate / start")
    arr = {}
    row = 6
    for j, s in enumerate(SEGS):
        acol = "BCD"[j]
        section(ws, row, s); row += 1
        rr = {}
        rr["beg"] = row; put(ws, f"A{row}", "Beginning ARR")
        months_row(ws, row, lambda c, p: f"={SP}!{acol}{sp['dec_arr']}" if c == FIRST else f"={p}{row + 4}", CUR, fy="first"); row += 1
        rr["new"] = row; put(ws, f"A{row}", "New ARR (prior month's bookings)")
        months_row(ws, row, lambda c, p: f"={SP}!{acol}{sp['dec_book']}" if c == FIRST else f"={SC}!{p}{sc['seg'][s]['book']}", CUR); row += 1
        rr["exp"] = row; put(ws, f"A{row}", "Expansion"); put(ws, f"C{row}", f"=Assumptions!{acol}{a['exp']}", PCT2)
        months_row(ws, row, lambda c, p: f"={c}{rr['beg']}*$C{row}", CUR); row += 1
        rr["loss"] = row; put(ws, f"A{row}", "Churn and contraction"); put(ws, f"C{row}", f"=Assumptions!{acol}{a['loss']}", PCT2)
        months_row(ws, row, lambda c, p: f"=-{c}{rr['beg']}*$C{row}", CUR); row += 1
        rr["end"] = row; put(ws, f"A{row}", "Ending ARR", bold=True)
        months_row(ws, row, lambda c, p: f"=SUM({c}{rr['beg']}:{c}{rr['loss']})", CUR, fy=f"=SUM({FY}{rr['beg']}:{FY}{rr['loss']})", bold=True); row += 1
        rr["rev"] = row; put(ws, f"A{row}", "Revenue (ending ARR / 12)")
        months_row(ws, row, lambda c, p: f"={c}{rr['end']}/12", CUR); row += 1
        arr[s] = rr
        row += 1
    section(ws, row, "Total company"); row += 1
    arr["tot"] = {}
    for key, lbl in [("beg", "Beginning ARR"), ("new", "New ARR"), ("exp", "Expansion"), ("loss", "Churn and contraction"), ("end", "Ending ARR"), ("rev", "Revenue")]:
        arr["tot"][key] = row
        put(ws, f"A{row}", lbl, bold=key in ("end", "rev"))
        fy = "first" if key == "beg" else ("=SUM({0}{1}:{0}{2})".format(FY, arr["tot"]["beg"], arr["tot"]["loss"]) if key == "end" else "sum")
        months_row(ws, row, lambda c, p: "=" + "+".join(f"{c}{arr[s][key]}" for s in SEGS), CUR, fy=fy, bold=key in ("end", "rev"))
        row += 1
    arr["net"] = row; put(ws, f"A{row}", "Net new ARR")
    months_row(ws, row, lambda c, p: f"={c}{arr['tot']['end']}-{c}{arr['tot']['beg']}", CUR); row += 1
    arr["ann"] = row; put(ws, f"A{row}", "Annual-billed ARR (Mid-Market + Enterprise), ending")
    months_row(ws, row, lambda c, p: f"={c}{arr['Mid-Market']['end']}+{c}{arr['Enterprise']['end']}", CUR, fy="last"); row += 2

    section(ws, row, "Bookings by channel (Inbound to Partner shift applied)"); row += 1
    bk = lambda c, s: f"{SC}!{c}{sc['seg'][s]['book']}"
    arr["inb"] = row; put(ws, f"A{row}", "Inbound")
    months_row(ws, row, lambda c, p: "=(" + "+".join(f"{bk(c, s)}*Assumptions!{'BCD'[j]}${a['inb']}" for j, s in enumerate(SEGS)) + ")*(1-Partner_Shift)", CUR); row += 1
    arr["prt"] = row; put(ws, f"A{row}", "Partner")
    months_row(ws, row, lambda c, p: "=" + "+".join(f"{bk(c, s)}*(Assumptions!{'BCD'[j]}${a['prt']}+Assumptions!{'BCD'[j]}${a['inb']}*Partner_Shift)" for j, s in enumerate(SEGS)), CUR); row += 1
    arr["out"] = row; put(ws, f"A{row}", "Outbound")
    months_row(ws, row, lambda c, p: f"={SC}!{c}{sc['book_tot']}-{c}{arr['inb']}-{c}{arr['prt']}", CUR); row += 1
    arr["prt_share"] = row; put(ws, f"A{row}", "Partner share of bookings")
    months_row(ws, row, lambda c, p: f"=IFERROR({c}{arr['prt']}/{SC}!{c}{sc['book_tot']},0)", PCT, fy=f"=IFERROR({FY}{arr['prt']}/{SC}!{FY}{sc['book_tot']},0)"); row += 1
    arr["shifted"] = row; put(ws, f"A{row}", "Memo: bookings moved from Inbound to Partner")
    months_row(ws, row, lambda c, p: "=(" + "+".join(f"{bk(c, s)}*Assumptions!{'BCD'[j]}${a['inb']}" for j, s in enumerate(SEGS)) + ")*Partner_Shift", CUR); row += 1
    arr["kept"] = row; put(ws, f"A{row}", "Memo: extra ARR kept a year later (Partner NRR minus Inbound NRR)")
    put(ws, f"C{row}", f"={SP}!B{sp['chret']['Partner']}-{SP}!B{sp['chret']['Inbound']}", PCT)
    months_row(ws, row, lambda c, p: f"={c}{arr['shifted']}*$C{row}", CUR); row += 1

    # ================================================================ Headcount
    ws = W["Headcount"]
    title(ws, "Headcount and payroll", "AEs come from Sales Capacity. Other roles follow the planning ratios on beginning-of-month ARR; recruiting fills half the gap each month. Column C = October 2026 actual.")
    month_header(ws, "Department", "Oct-26")
    hc = {}
    row = 6
    hc["arr"] = row; put(ws, f"A{row}", "Company ARR, beginning of month ($M)")
    months_row(ws, row, lambda c, p: f"=ARR!{c}{arr['tot']['beg']}/1000000", NUM1, fy=None); row += 2
    section(ws, row, "Non-sales roles (planning ratios)"); row += 1
    hc["role"] = {}
    for role, rr_ in a["ratio"].items():
        dept = ws.parent["Assumptions"][f"B{rr_}"].value
        put(ws, f"A{row}", f"{role}: target from planning ratio"); put(ws, f"B{row}", dept, kind="label")
        months_row(ws, row, lambda c, p: f"=ROUND(Assumptions!$C${rr_}+{c}${hc['arr']}/Assumptions!$D${rr_},0)", NUM, fy="last"); row += 1
        put(ws, f"A{row}", f"{role}: headcount", bold=True); put(ws, f"B{row}", dept, kind="label")
        put(ws, f"C{row}", f"={SP}!C{sp['role'][role]}", NUM)
        months_row(ws, row, lambda c, p: f"={p}{row}+ROUND(MAX(0,{c}{row - 1}-{p}{row})*Fill_Rate,0)", NUM, fy="last", bold=True)
        hc["role"][role] = row; row += 1
    row += 1
    section(ws, row, "Sales roles"); row += 1
    for role, s in [("AE SMB", "SMB"), ("AE Mid-Market", "Mid-Market"), ("AE Enterprise", "Enterprise")]:
        put(ws, f"A{row}", f"{role}: headcount", bold=True); put(ws, f"B{row}", "Sales", kind="label")
        put(ws, f"C{row}", f"={SP}!C{sp['role'][role]}", NUM)
        months_row(ws, row, lambda c, p: f"={SC}!{c}{sc['seg'][s]['aes']}", NUM, fy="last", bold=True)
        hc["role"][role] = row; row += 1
    ae = hc["role"]
    targets = {
        "SDR": lambda c: f"=ROUNDUP(Assumptions!$C${a['sales']['SDR']}*({c}{ae['AE Mid-Market']}+{c}{ae['AE Enterprise']}),0)",
        "Sales Manager": lambda c: f"=ROUNDUP(({c}{ae['AE SMB']}+{c}{ae['AE Mid-Market']}+{c}{ae['AE Enterprise']})/Assumptions!$C${a['sales']['Sales Manager']},0)",
        "Sales Ops": lambda c: f"=1+INT(({c}{ae['AE SMB']}+{c}{ae['AE Mid-Market']}+{c}{ae['AE Enterprise']})/Assumptions!$C${a['sales']['Sales Ops']})",
    }
    for role, tf in targets.items():
        put(ws, f"A{row}", f"{role}: target from AE count"); put(ws, f"B{row}", "Sales", kind="label")
        months_row(ws, row, lambda c, p: tf(c), NUM, fy="last"); row += 1
        put(ws, f"A{row}", f"{role}: headcount", bold=True); put(ws, f"B{row}", "Sales", kind="label")
        put(ws, f"C{row}", f"={SP}!C{sp['role'][role]}", NUM)
        months_row(ws, row, lambda c, p: f"={p}{row}+ROUND(MAX(0,{c}{row - 1}-{p}{row})*Fill_Rate,0)", NUM, fy="last", bold=True)
        hc["role"][role] = row; row += 1
    row += 1
    section(ws, row, "Headcount by department (end of month)"); row += 1
    depts = ["Sales", "Marketing", "Customer Success", "Support", "R&D", "G&A"]
    dept_roles = {"Sales": ["AE SMB", "AE Mid-Market", "AE Enterprise", "SDR", "Sales Manager", "Sales Ops"], "Marketing": ["Marketer"],
                  "Customer Success": ["CSM"], "Support": ["Support Engineer"], "R&D": ["Engineer"], "G&A": ["G&A Staff"]}
    hc["dept"] = {}
    for dpt in depts:
        put(ws, f"A{row}", dpt); put(ws, f"B{row}", dpt, kind="label")
        for col in ["C"] + MC:
            put(ws, f"{col}{row}", "=" + "+".join(f"{col}{hc['role'][r_]}" for r_ in dept_roles[dpt]), NUM)
        put(ws, f"{FY}{row}", f"={LAST}{row}", NUM)
        hc["dept"][dpt] = row; row += 1
    hc["total"] = row; put(ws, f"A{row}", "Total headcount", bold=True)
    for col in ["C"] + MC + [FY]:
        put(ws, f"{col}{row}", f"=SUM({col}{hc['dept']['Sales']}:{col}{row - 1})", NUM, bold=True)
    row += 2
    section(ws, row, "Salaries by department (monthly, after the January merit raise; column C = plan salary per head)"); row += 1
    hc["pay_role"] = {}
    for role in [r_ for d_ in depts for r_ in dept_roles[d_]]:
        arow = a["ratio"].get(role) or a["sales"][role]
        put(ws, f"A{row}", f"{role}: salaries"); put(ws, f"C{row}", f"=Assumptions!F{arow}", CUR)
        months_row(ws, row, lambda c, p: f"={c}{hc['role'][role]}*$C{row}/12", CUR)
        hc["pay_role"][role] = row; row += 1
    hc["pay"] = {}
    for dpt in depts:
        put(ws, f"A{row}", f"{dpt}: salaries", bold=True); put(ws, f"B{row}", dpt, kind="label")
        months_row(ws, row, lambda c, p: "=" + "+".join(f"{c}{hc['pay_role'][r_]}" for r_ in dept_roles[dpt]), CUR, bold=True)
        hc["pay"][dpt] = row; row += 1

    # ================================================================ Commissions (user-built tab)
    ws = W["Commissions"]
    title(ws, "Commission calculator",
          "YOUR TAB. Base rate on every booking, plus an accelerator (1.5x the rate) on bookings above quarterly quota, paid at quarter end." if SHELL else
          "Base rate on every booking, plus an accelerator (1.5x the rate) on bookings above quarterly quota, accrued at quarter end.")
    month_header(ws, "Segment", "Driver")
    cm = {}
    row = 6
    for j, s in enumerate(SEGS):
        acol = "BCD"[j]
        section(ws, row, s); row += 1
        rr = {}
        rr["book"] = row; put(ws, f"A{row}", "Bookings")
        months_row(ws, row, lambda c, p: f"={SC}!{c}{sc['seg'][s]['book']}", CUR); row += 1
        rr["quota"] = row; put(ws, f"A{row}", "Ramped quota (after turnover)")
        months_row(ws, row, lambda c, p: f"={SC}!{c}{sc['seg'][s]['quota']}", CUR); row += 1
        rr["base"] = row; put(ws, f"A{row}", "Base commission"); put(ws, f"C{row}", f"=Assumptions!{acol}{a['comm']}", PCT)
        months_row(ws, row, lambda c, p: f"={c}{rr['book']}*$C{row}", CUR, user=True); row += 1
        rr["qtdb"] = row; put(ws, f"A{row}", "Quarter-to-date bookings")
        months_row(ws, row, lambda c, p: f'=SUMIFS(${FIRST}{rr["book"]}:${LAST}{rr["book"]},${FIRST}$3:${LAST}$3,{c}$3,${FIRST}$4:${LAST}$4,"<="&{c}$4)', CUR, fy=None, user=True); row += 1
        rr["qtdq"] = row; put(ws, f"A{row}", "Quarter-to-date quota")
        months_row(ws, row, lambda c, p: f'=SUMIFS(${FIRST}{rr["quota"]}:${LAST}{rr["quota"]},${FIRST}$3:${LAST}$3,{c}$3,${FIRST}$4:${LAST}$4,"<="&{c}$4)', CUR, fy=None, user=True); row += 1
        rr["over"] = row; put(ws, f"A{row}", "Bookings above quota (quarter end; at least the floor share)")
        put(ws, f"C{row}", f"=Assumptions!{acol}{a['floor']}", PCT)
        months_row(ws, row, lambda c, p: f"=IF(MOD(MONTH({c}$4),3)=0,MAX({c}{rr['qtdb']}-{c}{rr['qtdq']},{c}{rr['qtdb']}*$C{row}),0)", CUR, user=True); row += 1
        rr["acc"] = row; put(ws, f"A{row}", "Accelerator")
        months_row(ws, row, lambda c, p: f"={c}{rr['over']}*$C{rr['base']}*(Accel_Mult-1)", CUR, user=True); row += 1
        rr["tot"] = row; put(ws, f"A{row}", "Total commission", bold=True)
        months_row(ws, row, lambda c, p: f"={c}{rr['base']}+{c}{rr['acc']}", CUR, bold=True, user=True); row += 1
        cm[s] = rr
        row += 1
    section(ws, row, "All segments"); row += 1
    for key, lbl in [("base", "Base commission"), ("acc", "Accelerator"), ("tot", "Commission expense (to the P&L)")]:
        cm[f"all_{key}"] = row; put(ws, f"A{row}", lbl, bold=key == "tot")
        months_row(ws, row, lambda c, p: "=" + "+".join(f"{c}{cm[s][key]}" for s in SEGS), CUR, bold=key == "tot", user=True); row += 1
    row += 1
    section(ws, row, "Quarterly summary by segment"); row += 1
    for col, h in zip("BCDEFGH", ["", "", "Q1", "Q2", "Q3", "Q4", "FY 2027"]):
        put(ws, f"{col}{row}", h, bold=True, align="right")
    put(ws, f"B{row}", "Quarter #", bold=True, align="right")
    cm["qhead"] = row
    for k, col in enumerate("DEFG"):
        put(ws, f"{col}{row + 1}", k + 1, '"Q"0', kind="input")
    put(ws, f"A{row + 1}", "Quarter number (helper)", kind="note")
    row += 2
    cm["q"] = {}
    for s in SEGS:
        put(ws, f"A{row}", s, bold=True); row += 1
        rq = {}
        for key, lbl, src, fmt in [("book", "Bookings", "book", CUR), ("quota", "Ramped quota", "quota", CUR), ("att", "Attainment", None, PCT),
                                   ("base", "Base commission", "base", CUR), ("acc", "Accelerator", "acc", CUR), ("tot", "Total commission", "tot", CUR)]:
            rq[key] = row; put(ws, f"A{row}", f"  {lbl}", bold=key == "tot")
            for col in "DEFG":
                if src:
                    f = f"=SUMIF(${FIRST}$3:${LAST}$3,{col}${cm['qhead'] + 1},${FIRST}{cm[s][src]}:${LAST}{cm[s][src]})"
                else:
                    f = f"=IFERROR({col}{rq['book']}/{col}{rq['quota']},0)"
                build(ws, f"{col}{row}", f, fmt, bold=key == "tot")
            build(ws, f"H{row}", f"=SUM(D{row}:G{row})" if src else f"=IFERROR(H{rq['book']}/H{rq['quota']},0)", fmt, bold=key == "tot")
            row += 1
        cm["q"][s] = rq

    # ================================================================ P&L
    ws = W["P&L"]
    title(ws, "P&L: account detail and functional P&L", "Every line is a driver x a rate. Column B = department, column C = P&L function (the functional P&L sums by it).")
    month_header(ws, "Department", "Function")
    pl = {}
    row = 6
    hcd = lambda c, d_: f"Headcount!{c}{hc['dept'][d_]}"
    pay = lambda c, d_: f"Headcount!{c}{hc['pay'][d_]}"
    pl["rev_memo"] = row
    put(ws, f"A{row}", "Memo: trailing 3-month average revenue (drives marketing programs)", kind="note")
    r3 = sp["rev3"]
    for i, col in enumerate(MC):
        prior = [f"{SP}!B{r3[k]}" for k in range(i, 3)] + [f"{MC[k]}{row + 3}" for k in range(max(0, i - 3), i)]
        put(ws, f"{col}{row}", f"=AVERAGE({','.join(prior)})", CUR)
    ws[f"{FIRST}{row}"].comment = Comment("January to March reach back into October to December 2026 revenue on the Starting Point tab; from April on it is the prior three months of this row's revenue line.", "Plan")
    row += 2
    lines = []   # (label, dept, function, formula builder)
    lines.append(("4000 Subscription revenue", "", "Revenue", lambda c: f"=ARR!{c}{arr['tot']['rev']}"))
    lines.append(("5000 Hosting", "R&D", "Cost of revenue", lambda c: f"={c}{row}*Hosting_Pct+Hosting_Fixed"))
    lines.append(("5100 Support payroll", "Support", "Cost of revenue", lambda c: f"={pay(c, 'Support')}"))
    lines.append(("6010 Payroll taxes and benefits", "Support", "Cost of revenue", lambda c: f"={pay(c, 'Support')}*Payroll_Load"))
    lines.append(("6300 Software and tools", "Support", "Cost of revenue", lambda c: f"={hcd(c, 'Support')}*Software_Per_Head"))
    for dpt in ["Sales", "Marketing", "Customer Success"]:
        lines.append(("6000 Salaries and wages", dpt, "Sales and marketing", lambda c, d_=dpt: f"={pay(c, d_)}"))
        lines.append(("6010 Payroll taxes and benefits", dpt, "Sales and marketing", lambda c, d_=dpt: f"={pay(c, d_)}*Payroll_Load"))
        lines.append(("6300 Software and tools", dpt, "Sales and marketing", lambda c, d_=dpt: f"={hcd(c, d_)}*Software_Per_Head"))
        if dpt == "Sales":
            lines.append(("6100 Sales commissions", "Sales", "Sales and marketing", lambda c: f"=Commissions!{c}{cm['all_tot']}"))
            lines.append(("6210 Partner referral fees", "Sales", "Sales and marketing", lambda c: f"=ARR!{c}{arr['prt']}*Partner_Fee"))
            lines.append(("6600 Travel", "Sales", "Sales and marketing", lambda c: f"=({SC}!{c}{sc['aes_tot']})*Travel_Per_AE"))
        if dpt == "Marketing":
            lines.append(("6200 Marketing programs: Inbound", "Marketing", "Sales and marketing", lambda c: f"={c}${pl['rev_memo']}*Mkt_Pct*Mkt_Inbound*(1-Partner_Shift)"))
            lines.append(("6200 Marketing programs: Outbound", "Marketing", "Sales and marketing", lambda c: f"={c}${pl['rev_memo']}*Mkt_Pct*Mkt_Outbound"))
            lines.append(("6200 Marketing programs: Partner", "Marketing", "Sales and marketing", lambda c: f"={c}${pl['rev_memo']}*Mkt_Pct*(Mkt_Partner+Mkt_Inbound*Partner_Shift)"))
    lines.append(("6000 Salaries and wages", "R&D", "Research and development", lambda c: f"={pay(c, 'R&D')}"))
    lines.append(("6010 Payroll taxes and benefits", "R&D", "Research and development", lambda c: f"={pay(c, 'R&D')}*Payroll_Load"))
    lines.append(("6300 Software and tools", "R&D", "Research and development", lambda c: f"={hcd(c, 'R&D')}*Software_Per_Head"))
    lines.append(("6000 Salaries and wages", "G&A", "General and administrative", lambda c: f"={pay(c, 'G&A')}"))
    lines.append(("6010 Payroll taxes and benefits", "G&A", "General and administrative", lambda c: f"={pay(c, 'G&A')}*Payroll_Load"))
    lines.append(("6300 Software and tools", "G&A", "General and administrative", lambda c: f"={hcd(c, 'G&A')}*Software_Per_Head"))
    lines.append(("6400 Rent and facilities", "G&A", "General and administrative", lambda c: f"=Headcount!{c}{hc['total']}*Rent_Per_Head"))
    lines.append(("6500 Professional fees", "G&A", "General and administrative", lambda c: f"=Prof_Fees+IF(MONTH({c}$4)=Audit_Month,Audit_Fee,0)"))
    section(ws, row, "Account detail"); row += 1
    pl["d0"] = row
    rev_row = row
    for lbl, dpt, fn, f in lines:
        put(ws, f"A{row}", lbl); put(ws, f"B{row}", dpt, kind="label"); put(ws, f"C{row}", fn, kind="label")
        if lbl.startswith("5000"):
            months_row(ws, row, lambda c, p: f"={c}{rev_row}*Hosting_Pct+Hosting_Fixed", CUR)
        else:
            months_row(ws, row, lambda c, p, f=f: f(c), CUR)
        row += 1
    pl["d1"] = row - 1
    pl["rev"] = rev_row
    row += 1
    section(ws, row, "Functional P&L"); row += 1
    fc = lambda c, fn: f'=SUMIF($C${pl["d0"]}:$C${pl["d1"]},"{fn}",{c}${pl["d0"]}:{c}${pl["d1"]})'
    for key, lbl, fn in [("Revenue", "Revenue", "Revenue"), ("COGS", "Cost of revenue", "Cost of revenue")]:
        pl[key] = row; put(ws, f"A{row}", lbl, bold=key == "Revenue")
        months_row(ws, row, lambda c, p, fn=fn: fc(c, fn), CUR, bold=key == "Revenue"); row += 1
    pl["GP"] = row; put(ws, f"A{row}", "Gross profit", bold=True)
    months_row(ws, row, lambda c, p: f"={c}{pl['Revenue']}-{c}{pl['COGS']}", CUR, bold=True); row += 1
    pl["GM"] = row; put(ws, f"A{row}", "  Gross margin", kind="note")
    months_row(ws, row, lambda c, p: f"=IFERROR({c}{pl['GP']}/{c}{pl['Revenue']},0)", PCT, fy=f"=IFERROR({FY}{pl['GP']}/{FY}{pl['Revenue']},0)"); row += 1
    for key, fn in [("SM", "Sales and marketing"), ("RD", "Research and development"), ("GA", "General and administrative")]:
        pl[key] = row; put(ws, f"A{row}", fn)
        months_row(ws, row, lambda c, p, fn=fn: fc(c, fn), CUR); row += 1
    pl["OPEX"] = row; put(ws, f"A{row}", "Operating expenses", bold=True)
    months_row(ws, row, lambda c, p: f"=SUM({c}{pl['SM']}:{c}{pl['GA']})", CUR, bold=True); row += 1
    pl["OI"] = row; put(ws, f"A{row}", "Operating income", bold=True)
    months_row(ws, row, lambda c, p: f"={c}{pl['GP']}-{c}{pl['OPEX']}", CUR, bold=True)
    for col in MC + [FY]:
        ws[f"{col}{row}"].border = Border(top=THIN, bottom=Side(style="double"))
    row += 1
    pl["OM"] = row; put(ws, f"A{row}", "  Operating margin", kind="note")
    months_row(ws, row, lambda c, p: f"=IFERROR({c}{pl['OI']}/{c}{pl['Revenue']},0)", PCT, fy=f"=IFERROR({FY}{pl['OI']}/{FY}{pl['Revenue']},0)"); row += 1

    # ================================================================ Metrics
    ws = W["Metrics"]
    title(ws, "SaaS metrics and cash", "Monthly view, then FY2027 plan vs FY2026 latest estimate. Cash is an approximation: operating income plus cash collected ahead of revenue on annual plans.")
    month_header(ws, "", "Dec-26")
    mt = {}
    row = 6
    mt["arr"] = row; put(ws, f"A{row}", "Ending ARR"); put(ws, f"C{row}", f"={SP}!E{sp['dec_arr']}", CUR)
    months_row(ws, row, lambda c, p: f"=ARR!{c}{arr['tot']['end']}", CUR, fy="last"); row += 1
    mt["growth"] = row; put(ws, f"A{row}", "ARR growth since December 2026")
    months_row(ws, row, lambda c, p: f"={c}{mt['arr']}/$C{mt['arr']}-1", PCT, fy="last"); row += 1
    mt["rev"] = row; put(ws, f"A{row}", "Revenue")
    months_row(ws, row, lambda c, p: f"='P&L'!{c}{pl['Revenue']}", CUR); row += 1
    mt["gm"] = row; put(ws, f"A{row}", "Gross margin")
    months_row(ws, row, lambda c, p: f"='P&L'!{c}{pl['GM']}", PCT, fy=f"='P&L'!{FY}{pl['GM']}"); row += 1
    mt["oi"] = row; put(ws, f"A{row}", "Operating income")
    months_row(ws, row, lambda c, p: f"='P&L'!{c}{pl['OI']}", CUR); row += 1
    mt["dann"] = row; put(ws, f"A{row}", "Change in annual-billed ARR"); put(ws, f"C{row}", f"={SP}!C{sp['dec_arr']}+{SP}!D{sp['dec_arr']}", CUR)
    ws[f"C{row}"].comment = Comment("December 2026 Mid-Market + Enterprise ARR (the base for January's change).", "Plan")
    months_row(ws, row, lambda c, p: f"=ARR!{c}{arr['ann']}-{p}{row}" if c == FIRST else f"=ARR!{c}{arr['ann']}-ARR!{p}{arr['ann']}", CUR); row += 1
    mt["fcf"] = row; put(ws, f"A{row}", "Free cash flow (approx.)", bold=True)
    months_row(ws, row, lambda c, p: f"={c}{mt['oi']}+{c}{mt['dann']}*Cash_Conv", CUR, bold=True); row += 1
    mt["cash"] = row; put(ws, f"A{row}", "Ending cash (approx.)", bold=True); put(ws, f"C{row}", f"={SP}!B{sp['cash_dec']}", CUR)
    months_row(ws, row, lambda c, p: f"={p}{row}+{c}{mt['fcf']}", CUR, fy="last", bold=True); row += 1
    mt["hc"] = row; put(ws, f"A{row}", "Ending headcount"); put(ws, f"C{row}", f"={SP}!B{sp['hc_dec26']}", NUM)
    months_row(ws, row, lambda c, p: f"=Headcount!{c}{hc['total']}", NUM, fy="last"); row += 1
    mt["ape"] = row; put(ws, f"A{row}", "ARR per employee")
    months_row(ws, row, lambda c, p: f"=IFERROR({c}{mt['arr']}/{c}{mt['hc']},0)", CUR, fy="last"); row += 2

    section(ws, row, "FY2027 plan vs FY2026 latest estimate"); row += 1
    for col, h in zip("ABCDE", ["Metric", "FY2026 LE", "FY2027 Plan", "Change", "How it is calculated"]):
        put(ws, f"{col}{row}", h, bold=True, align="right" if col in "BCD" else None)
        ws[f"{col}{row}"].border = Border(bottom=THIN)
    ws.column_dimensions["E"].width = 14
    row += 1
    LE = lambda k: f"{SP}!N{sp['le'][k]}"
    O = lambda li: f"{SP}!C{sp['outlook'][li]}"
    q = lambda r_, cols: "+".join(f"'P&L'!{c}{r_}" for c in cols)
    le_q = lambda k, cols: "+".join(f"{SP}!{c}{sp['le'][k]}" for c in cols)
    wf_ = sp["wf"]
    K = {}
    kpis = [
        ("arr", "Ending ARR (December)", f"={SP}!E{wf_['end']}", f"={LAST}{mt['arr']}", CUR, "diff", "December ARR in service"),
        ("arrg", "ARR growth", f"={SP}!E{wf_['end']}/{SP}!E{wf_['beg']}-1", f"={LAST}{mt['arr']}/$C{mt['arr']}-1", PCT, "pts", "December over prior December"),
        ("book", "New ARR booked", f"={O('New ARR booked')}", f"={SC}!{FY}{sc['book_tot']}", CUR, "diff", "First-year contract value signed in the year"),
        ("nnarr", "Net new ARR", f"={SP}!E{wf_['end']}-{SP}!E{wf_['beg']}", f"={LAST}{mt['arr']}-$C{mt['arr']}", CUR, "diff", "Ending minus beginning ARR"),
        ("rev", "Revenue", f"={LE('Revenue')}", f"='P&L'!{FY}{pl['Revenue']}", CUR, "diff", ""),
        ("revg", "Revenue growth", f"={LE('Revenue')}/{SP}!B{sp['rev25']}-1", f"='P&L'!{FY}{pl['Revenue']}/{LE('Revenue')}-1", PCT, "pts", "Year over year"),
        ("gm", "Gross margin", f"={SP}!N{sp['le_gp']}/{LE('Revenue')}", f"='P&L'!{FY}{pl['GM']}", PCT, "pts", "Hosting and Support in cost of revenue"),
        ("sm", "Sales and marketing", f"={LE('Sales and marketing')}", f"='P&L'!{FY}{pl['SM']}", CUR, "diff", ""),
        ("opex", "Operating expenses", f"={LE('Sales and marketing')}+{LE('Research and development')}+{LE('General and administrative')}", f"='P&L'!{FY}{pl['OPEX']}", CUR, "diff", ""),
        ("oi", "Operating income", f"={SP}!N{sp['le_oi']}", f"='P&L'!{FY}{pl['OI']}", CUR, "diff", ""),
        ("om", "Operating margin", f"={SP}!N{sp['le_oi']}/{LE('Revenue')}", f"='P&L'!{FY}{pl['OM']}", PCT, "pts", ""),
        ("fcf", "Free cash flow (approx.)", f"={SP}!B{sp['fcf26']}", f"={FY}{mt['fcf']}", CUR, "diff", "2026: actual Jan to Oct + estimate. 2027: operating income + cash conversion x change in annual-billed ARR"),
        ("cash", "Ending cash (approx.)", f"={SP}!B{sp['cash_dec']}", f"={LAST}{mt['cash']}", CUR, "diff", ""),
        ("hc", "Ending headcount", f"={SP}!B{sp['hc_dec26']}", f"={LAST}{mt['hc']}", NUM, "diff", ""),
        ("nrr", "Net revenue retention", f"={SP}!B{sp['nrr_ttm']}",
         f"=SUMPRODUCT({SP}!B{sp['dec_arr']}:D{sp['dec_arr']},(1+Assumptions!B{a['exp']}:D{a['exp']}-Assumptions!B{a['loss']}:D{a['loss']})^12)/{SP}!E{sp['dec_arr']}",
         PCT, "pts", "2026: actual, 12 months to October. 2027: implied by the plan's monthly rates on the December 2026 base"),
        ("grr", "Gross revenue retention", f"={SP}!B{sp['grr_ttm']}",
         f"=SUMPRODUCT({SP}!B{sp['dec_arr']}:D{sp['dec_arr']},(1-Assumptions!B{a['loss']}:D{a['loss']})^12)/{SP}!E{sp['dec_arr']}", PCT, "pts", "Same basis as NRR, without expansion"),
        ("cac", "CAC payback (months)", f"={LE('Sales and marketing')}/(({SP}!E{wf_['new']}+{SP}!E{wf_['exp']})*B{{gm}})*12",
         f"='P&L'!{FY}{pl['SM']}/((ARR!{FY}{arr['tot']['new']}+ARR!{FY}{arr['tot']['exp']})*C{{gm}})*12", MON, "diff",
         "Sales and marketing / ((new + expansion ARR) x gross margin) x 12"),
        ("magic", "Magic number (Q4)", f"=(({le_q('Revenue', 'KLM')})-({le_q('Revenue', 'HIJ')}))*4/({le_q('Sales and marketing', 'HIJ')})",
         f"=(({q(pl['Revenue'], 'MNO')})-({q(pl['Revenue'], 'JKL')}))*4/({q(pl['SM'], 'JKL')})", NUM2, "diff",
         "(Q4 revenue - Q3 revenue) x 4 / Q3 sales and marketing"),
        ("r40", "Rule of 40", f"=B{{revg}}+B{{fcf}}/B{{rev}}", f"=C{{revg}}+C{{fcf}}/C{{rev}}", PCT, "pts", "Revenue growth + free cash flow margin"),
        ("burn", "Burn multiple", f"=IF(B{{fcf}}<0,-B{{fcf}}/B{{nnarr}},0)", f"=IF(C{{fcf}}<0,-C{{fcf}}/C{{nnarr}},0)", MULT, "diff",
         "Cash burned / net new ARR (0 when cash flow is positive)"),
        ("ape", "ARR per employee", f"=B{{arr}}/B{{hc}}", f"=C{{arr}}/C{{hc}}", CUR, "diff", "December ARR / December headcount"),
    ]
    for k, *_ in kpis:
        K[k] = row; row += 1
    for k, lbl, f26, f27, fmt, chg, how in kpis:
        r_ = K[k]
        put(ws, f"A{r_}", lbl)
        put(ws, f"B{r_}", f26.format(**K), fmt)
        put(ws, f"C{r_}", f27.format(**K), fmt, bold=True)
        put(ws, f"D{r_}", f"=C{r_}-B{r_}", fmt)
        put(ws, f"E{r_}", how, kind="note")
    mt["K"] = K

    # ================================================================ Scenario comparison (live Data Table)
    ws = W["Scenarios"]
    row = 13
    section(ws, row, "Scenario comparison: a live What-If Data Table (Data > What-If Analysis > Data Table, row input cell B3)", last="H"); row += 1
    put(ws, f"A{row}", "FY2027 output", bold=True); put(ws, f"B{row}", "Active", bold=True, align="right")
    for col, v in zip("CDE", ["Base", "Downside", "Upside"]):
        put(ws, f"{col}{row}", v, bold=True, align="right")
    put(ws, f"F{row}", "Downside vs Base", bold=True, align="right"); put(ws, f"G{row}", "Upside vs Base", bold=True, align="right")
    row += 1
    put(ws, f"A{row}", "Scenario number (data table row input)", kind="note")
    for col, v in zip("CDE", [1, 2, 3]):
        put(ws, f"{col}{row}", v, "0")
    dt_top = row
    row += 1
    outs = [
        ("Ending ARR (December 2027)", f"=Metrics!C{K['arr']}", CUR),
        ("ARR growth", f"=Metrics!C{K['arrg']}", PCT),
        ("New ARR booked", f"=Metrics!C{K['book']}", CUR),
        ("Enterprise bookings", f"={SC}!{FY}{sc['seg']['Enterprise']['book']}", CUR),
        ("Revenue", f"=Metrics!C{K['rev']}", CUR),
        ("Operating income", f"=Metrics!C{K['oi']}", CUR),
        ("Operating margin", f"=Metrics!C{K['om']}", PCT),
        ("Free cash flow (approx.)", f"=Metrics!C{K['fcf']}", CUR),
        ("Ending cash (approx.)", f"=Metrics!C{K['cash']}", CUR),
        ("Ramped AE-months", f"={SC}!{FY}{sc['ramped_tot']}", NUM1),
        ("Commission expense", f"=Commissions!{FY}{cm['all_tot']}", CUR),
        ("Partner share of bookings", f"=ARR!{FY}{arr['prt_share']}", PCT),
        ("Extra ARR kept a year later from the Partner shift", f"=ARR!{FY}{arr['kept']}", CUR),
        ("Net revenue retention (implied)", f"=Metrics!C{K['nrr']}", PCT),
        ("CAC payback (months)", f"=Metrics!C{K['cac']}", MON),
        ("Burn multiple", f"=Metrics!C{K['burn']}", MULT),
        ("Rule of 40", f"=Metrics!C{K['r40']}", PCT),
    ]
    scn = {}
    for lbl, f, fmt in outs:
        put(ws, f"A{row}", lbl); put(ws, f"B{row}", f, fmt)
        for col in "CDE":
            ws[f"{col}{row}"].number_format = fmt
            ws[f"{col}{row}"].font = Font(name=ARIAL, size=10)
        put(ws, f"F{row}", f"=D{row}-C{row}", fmt); put(ws, f"G{row}", f"=E{row}-C{row}", fmt)
        scn[lbl] = row; row += 1
    ws[f"C{dt_top + 1}"] = DataTableFormula(ref=f"C{dt_top + 1}:E{row - 1}", dt2D=False, dtr=True, r1="B3")
    put(ws, f"A{row + 1}", "The Base, Downside and Upside columns are an Excel Data Table: Excel reruns the whole model once per scenario number in row "
        f"{dt_top}. If they look stale, press Cmd+= (Calculate Now). Column B always shows the scenario picked in B3.", kind="note", wrap=True)
    ws.merge_cells(f"A{row + 1}:H{row + 1}")
    ws.row_dimensions[row + 1].height = 30
    SCN_ROWS = (dt_top, scn)

    # ================================================================ Dashboard
    ws = W["Dashboard"]
    title(ws, "Fieldstone Software: FY2027 operating plan")
    put(ws, "A2", '="Scenario: "&Scenarios!C3&"   |   Plan vs FY2026 latest estimate (10 months actual + 2 forecast)"', kind="calc", italic=True)
    widths(ws, {"A": 34, "B": 15, "C": 15, "D": 15, "E": 3, "F": 15, "G": 15, "H": 15, "I": 15, "J": 15, "K": 15})
    row = 4
    for col, h in zip("ABCD", ["", "FY2026 LE", "FY2027 Plan", "Change"]):
        put(ws, f"{col}{row}", h, bold=True, align="right" if col != "A" else None, color="FFFFFF", fill=F_HEAD)
    row += 1
    dash = {}
    for k in ["arr", "arrg", "book", "nnarr", "rev", "revg", "gm", "oi", "om", "fcf", "cash", "hc", "nrr", "grr", "cac", "magic", "r40", "burn"]:
        lbl = next(x[1] for x in kpis if x[0] == k)
        fmt = next(x[4] for x in kpis if x[0] == k)
        put(ws, f"A{row}", lbl)
        for col in "BCD":
            put(ws, f"{col}{row}", f"=Metrics!{col}{K[k]}", fmt, bold=col == "C")
        dash[k] = row; row += 1
    put(ws, f"A{row}", "NRR and GRR: FY2026 is actual (12 months to October); FY2027 is implied by the plan's rates. Cash is approximate.", kind="note", wrap=True)
    ws.merge_cells(f"A{row}:D{row}")
    ws.row_dimensions[row].height = 27
    row += 2
    put(ws, f"A{row}", "What the plan shows", bold=True, size=12); row += 1
    m_ = lambda k, c="C": f"Metrics!{c}{K[k]}"
    bullets = [
        f'="Ending ARR grows "&TEXT({m_("arrg")},"0%")&" to $"&TEXT({m_("arr")}/1000000,"0.0")&"M, on $"&TEXT({m_("book")}/1000000,"0.0")&"M of new bookings (FY2026: $"&TEXT({m_("book", "B")}/1000000,"0.0")&"M)."',
        f'="Revenue $"&TEXT({m_("rev")}/1000000,"0.0")&"M, up "&TEXT({m_("revg")},"0%")&"; operating income "&IF({m_("oi")}<0,"-$","$")&TEXT(ABS({m_("oi")})/1000000,"0.0")&"M vs "&IF({m_("oi", "B")}<0,"-$","$")&TEXT(ABS({m_("oi", "B")})/1000000,"0.0")&"M in FY2026, as unfilled 2026 roles are hired back to the planning ratios."',
        f'="Enterprise is the swing factor: Enterprise bookings range from $"&TEXT(Scenarios!D{scn["Enterprise bookings"]}/1000000,"0.0")&"M (downside) to $"&TEXT(Scenarios!E{scn["Enterprise bookings"]}/1000000,"0.0")&"M (upside), so December ARR ranges $"&TEXT(Scenarios!D{scn["Ending ARR (December 2027)"]}/1000000,"0.0")&"M to $"&TEXT(Scenarios!E{scn["Ending ARR (December 2027)"]}/1000000,"0.0")&"M."',
        f'="Capacity is planned on realistic start dates: AEs start "&Hire_Slip&" months after the planned date, giving "&TEXT(\'Sales Capacity\'!{FY}{sc["ramped_tot"]},"0")&" ramped AE-months."',
        f'="Churn is planned without the one-time Halvorsen loss; moving "&TEXT(Partner_Shift,"0%")&" of Inbound programs to Partner lifts the Partner share of bookings to "&TEXT(ARR!{FY}{arr["prt_share"]},"0%")&"."',
    ]
    for b in bullets:
        put(ws, f"A{row}", b, kind="calc", wrap=True)
        ws.merge_cells(f"A{row}:D{row}")
        ws.row_dimensions[row].height = 27
        row += 1
    dash["bul_end"] = row
    row += 1
    # chart data block (hidden helpers to the right)
    put(ws, "M4", "Chart data", bold=True)
    put(ws, "M5", "FY P&L ($M)", bold=True); put(ws, "N5", "FY2026 LE", bold=True); put(ws, "O5", "FY2027 Plan", bold=True)
    for i, (lbl, k26, k27) in enumerate([("Revenue", f"={LE('Revenue')}", f"='P&L'!{FY}{pl['Revenue']}"),
                                         ("Gross profit", f"={SP}!N{sp['le_gp']}", f"='P&L'!{FY}{pl['GP']}"),
                                         ("Sales and marketing", f"={LE('Sales and marketing')}", f"='P&L'!{FY}{pl['SM']}"),
                                         ("R&D", f"={LE('Research and development')}", f"='P&L'!{FY}{pl['RD']}"),
                                         ("G&A", f"={LE('General and administrative')}", f"='P&L'!{FY}{pl['GA']}"),
                                         ("Operating income", f"={SP}!N{sp['le_oi']}", f"='P&L'!{FY}{pl['OI']}")]):
        put(ws, f"M{6 + i}", lbl)
        put(ws, f"N{6 + i}", k26.replace("=", "=(", 1) + ")/1000000", NUM1)
        put(ws, f"O{6 + i}", k27.replace("=", "=(", 1) + ")/1000000", NUM1)
    put(ws, "M14", "Ending ARR by month ($M)", bold=True)
    for j, s in enumerate(SEGS):
        put(ws, f"{'NOP'[j]}14", s, bold=True)
    for i, col in enumerate(MC):
        put(ws, f"M{15 + i}", f"=ARR!{col}4", DATE)
        for j, s in enumerate(SEGS):
            put(ws, f"{'NOP'[j]}{15 + i}", f"=ARR!{col}{arr[s]['end']}/1000000", NUM1)
    put(ws, "M29", "Bookings by quarter ($M)", bold=True)
    for j, s in enumerate(SEGS):
        put(ws, f"{'NOP'[j]}29", s, bold=True)
    for qn in range(4):
        put(ws, f"M{30 + qn}", f"Q{qn + 1} 2027")
        for j, s in enumerate(SEGS):
            cols = MC[3 * qn:3 * qn + 3]
            put(ws, f"{'NOP'[j]}{30 + qn}", "=(" + "+".join(f"{SC}!{c}{sc['seg'][s]['book']}" for c in cols) + ")/1000000", NUM2)
    put(ws, "M36", "Scenarios ($M)", bold=True); put(ws, "N36", "Ending ARR", bold=True); put(ws, "O36", "Operating income", bold=True)
    for i, (nm_, col) in enumerate([("Downside", "D"), ("Base", "C"), ("Upside", "E")]):
        put(ws, f"M{37 + i}", nm_)
        put(ws, f"N{37 + i}", f"=Scenarios!{col}{scn['Ending ARR (December 2027)']}/1000000", NUM1)
        put(ws, f"O{37 + i}", f"=Scenarios!{col}{scn['Operating income']}/1000000", NUM1)
    widths(ws, {"L": 3, "M": 22, "N": 12, "O": 14, "P": 12})
    ws.print_area = f"A1:K{dash['bul_end'] + 22}"

    def chart(kind, ttl, data_ref, cats_ref, anchor, stacked=False, ytitle="$M", horiz=False):
        ch = BarChart()
        ch.type = "bar" if horiz else "col"
        if stacked:
            ch.grouping = "stacked"; ch.overlap = 100
        ch.title = ttl
        ch.add_data(data_ref, titles_from_data=True)
        ch.set_categories(cats_ref)
        ch.height, ch.width = 7.5, 15
        ch.roundedCorners = False
        ch.legend.position = "b"
        ch.legend.overlay = False
        ch.x_axis.delete = False
        ch.y_axis.delete = False
        ch.y_axis.majorGridlines = None
        ch.x_axis.tickLblPos = "low"
        ch.x_axis.number_format = "mmm" if kind == "date" else "General"
        ch.y_axis.number_format = "0"
        palette = ["2F5597", "8FAADC", "C55A11"]
        for i, s in enumerate(ch.series):
            s.graphicalProperties.solidFill = palette[i % 3]
            s.graphicalProperties.line.solidFill = palette[i % 3]
            s.invertIfNegative = False
        ws.add_chart(ch, anchor)
        return ch

    chart("date", "Ending ARR by segment, 2027 ($M)", Reference(ws, min_col=14, max_col=16, min_row=14, max_row=26),
          Reference(ws, min_col=13, min_row=15, max_row=26), f"F4", stacked=True)
    chart("cat", "New bookings by segment and quarter ($M)", Reference(ws, min_col=14, max_col=16, min_row=29, max_row=33),
          Reference(ws, min_col=13, min_row=30, max_row=33), f"F20", stacked=True)
    chart("cat", "Functional P&L: FY2026 LE vs FY2027 plan ($M)", Reference(ws, min_col=14, max_col=15, min_row=5, max_row=11),
          Reference(ws, min_col=13, min_row=6, max_row=11), f"A{dash['bul_end'] + 1}")
    chart("cat", "Scenarios: ending ARR and operating income ($M)", Reference(ws, min_col=14, max_col=15, min_row=36, max_row=39),
          Reference(ws, min_col=13, min_row=37, max_row=39), f"F{dash['bul_end'] + 1}")

    # ================================================================ Checks
    ws = W["Checks"]
    title(ws, "Checks", "Every check must show OK. Difference = how far the two sides are apart.")
    widths(ws, {"A": 6, "B": 70, "C": 16, "D": 12, "E": 10, "F": 50})
    for col, h in zip("ABCDEF", ["#", "Check", "Difference", "Tolerance", "Status", "What it proves"]):
        put(ws, f"{col}4", h, bold=True, color="FFFFFF", fill=F_HEAD)
    rng_m = lambda sheet, r_: f"{sheet}!${FIRST}${r_}:${LAST}${r_}"
    abs_sum = lambda expr: f"=SUMPRODUCT(ABS({expr}))"
    wf_checks = "+".join(
        f"SUMPRODUCT(ABS(ARR!{FIRST}{arr[s]['beg']}:{LAST}{arr[s]['beg']}+ARR!{FIRST}{arr[s]['new']}:{LAST}{arr[s]['new']}+ARR!{FIRST}{arr[s]['exp']}:{LAST}{arr[s]['exp']}+ARR!{FIRST}{arr[s]['loss']}:{LAST}{arr[s]['loss']}-ARR!{FIRST}{arr[s]['end']}:{LAST}{arr[s]['end']}))"
        for s in SEGS)
    roll = "+".join(f"SUMPRODUCT(ABS(ARR!{MC[1]}{arr[s]['beg']}:{LAST}{arr[s]['beg']}-ARR!{FIRST}{arr[s]['end']}:{MC[-2]}{arr[s]['end']}))" for s in SEGS)
    newflow = "+".join(f"SUMPRODUCT(ABS(ARR!{MC[1]}{arr[s]['new']}:{LAST}{arr[s]['new']}-{SC}!{FIRST}{sc['seg'][s]['book']}:{MC[-2]}{sc['seg'][s]['book']}))" for s in SEGS)
    err = lambda sh, rng_: f"SUMPRODUCT(--ISERROR({sh}!{rng_}))"
    sheets_err = "+".join(err(s_, r_) for s_, r_ in [
        ("'Sales Capacity'", f"A1:{FY}{sc['book_tot']}"), ("ARR", f"A1:{FY}{arr['kept']}"), ("Headcount", f"A1:{FY}{max(hc['pay'].values())}"),
        ("'P&L'", f"A1:{FY}{pl['OM']}"), ("Commissions", f"A1:{FY}{max(cm['q']['Enterprise'].values())}"), ("Metrics", f"A1:E{max(K.values())}"),
        ("Scenarios", f"A1:G{max(scn.values())}"), ("Dashboard", "A1:P40"), ("Assumptions", "A1:Q120"), ("'Starting Point'", "A1:O200")])
    dt_ = SCN_ROWS[0]
    checks = [
        ("Sales Capacity tab is built (bookings flow out of it)", f"=IF({SC}!{FY}{sc['book_tot']}>0,0,1)", 0, "Your tab: total FY2027 bookings are above zero"),
        ("Commissions tab is built (commission expense flows to the P&L)", f"=IF(Commissions!{FY}{cm['all_tot']}>0,0,1)", 0, "Your tab: commission expense is above zero"),
        ("ARR waterfall bridges, every month and segment", "=" + wf_checks, 0.01, "Beginning + new + expansion + churn = ending"),
        ("Each month's beginning ARR = prior month's ending ARR", "=" + roll, 0.01, "No ARR appears or disappears between months"),
        ("January 2027 beginning ARR = December 2026 forecast", f"=ARR!{FIRST}{arr['tot']['beg']}-{SP}!E{sp['dec_arr']}", 0.01, "The plan starts exactly where the FY2026 forecast ends"),
        ("December 2026 forecast ARR = FY2026 outlook ending ARR", f"={SP}!E{sp['dec_arr']}-{SP}!C{sp['outlook']['Ending ARR (December)']}", 1, "Starting Point ties to data/marts/fy2026_outlook.csv"),
        ("FY2026 ARR waterfall ends at the December 2026 forecast", f"={SP}!E{sp['wf']['end']}-{SP}!E{sp['dec_arr']}", 1, "The FY2026 waterfall pieces add up"),
        ("FY2026 LE revenue = FY2026 outlook", f"={SP}!N{sp['le']['Revenue']}-{SP}!C{sp['outlook']['Revenue']}", 1, "Monthly LE ties to the published outlook"),
        ("FY2026 LE operating income = FY2026 outlook", f"={SP}!N{sp['le_oi']}-{SP}!C{sp['outlook']['Operating income']}", 1, ""),
        ("Bookings start service the next month (Feb to Dec new ARR = Jan to Nov bookings)", "=" + newflow, 0.01, "Bookings flow from Sales Capacity into ARR"),
        ("Total ARR = sum of segments (FY ending)", f"=ARR!{FY}{arr['tot']['end']}-ARR!{LAST}{arr['tot']['end']}", 0.01, "Company waterfall bridges to December"),
        ("Revenue = ending ARR / 12, every month", f"=SUMPRODUCT(ABS(ARR!{FIRST}{arr['tot']['rev']}:{LAST}{arr['tot']['rev']}-ARR!{FIRST}{arr['tot']['end']}:{LAST}{arr['tot']['end']}/12))", 0.01, "Same revenue convention as the actuals"),
        ("Bookings by channel add up to total bookings", f"=ARR!{FY}{arr['inb']}+ARR!{FY}{arr['prt']}+ARR!{FY}{arr['out']}-{SC}!{FY}{sc['book_tot']}", 0.01, ""),
        ("P&L revenue = ARR tab revenue", f"='P&L'!{FY}{pl['Revenue']}-ARR!{FY}{arr['tot']['rev']}", 0.01, ""),
        ("Functional P&L = account detail (all expense lines)", f"='P&L'!{FY}{pl['COGS']}+'P&L'!{FY}{pl['OPEX']}-(SUM('P&L'!{FY}{pl['d0']}:{FY}{pl['d1']})-'P&L'!{FY}{pl['rev']})", 0.01, "Every account line lands in exactly one function"),
        ("Operating income = revenue - cost of revenue - operating expenses", f"='P&L'!{FY}{pl['OI']}-('P&L'!{FY}{pl['Revenue']}-'P&L'!{FY}{pl['COGS']}-'P&L'!{FY}{pl['OPEX']})", 0.01, ""),
        ("P&L commissions = Commissions tab", f"=SUMIF('P&L'!$A${pl['d0']}:$A${pl['d1']},\"6100*\",'P&L'!{FY}${pl['d0']}:{FY}${pl['d1']})-Commissions!{FY}{cm['all_tot']}", 0.01, ""),
        ("Base commission = bookings x base rate", "=Commissions!{0}{1}-(".format(FY, cm["all_base"]) + "+".join(f"{SC}!{FY}{sc['seg'][s]['book']}*Assumptions!{'BCD'[j]}{a['comm']}" for j, s in enumerate(SEGS)) + ")", 0.01, ""),
        ("Commission quarterly summary = monthly detail", "=" + "+".join(f"ABS(Commissions!H{cm['q'][s]['tot']}-Commissions!{FY}{cm[s]['tot']})" for s in SEGS), 0.01, ""),
        ("Headcount: departments add up to the total", f"=Headcount!{FY}{hc['total']}-SUM(Headcount!{FY}{hc['dept']['Sales']}:{FY}{hc['dept']['G&A']})", 0, ""),
        ("Starting headcount = October 2026 actual by department", "=" + "+".join(f"ABS(Headcount!C{hc['dept'][d_]}-{SP}!C{sp['hc_dept'][d_]})" for d_ in depts), 0, "Role counts from employees.csv tie to headcount_monthly.csv"),
        ("AE roster = 33 AEs on staff in January (from sales_reps.csv)", f"={SC}!{FIRST}{sc['aes_tot']}-COUNTA({SP}!A{sp['roster0']}:A{sp['roster1']})", 0, ""),
        ("Drivers reproduce the December 2026 payroll run rate (before the merit raise)",
         f"=SUMPRODUCT({SP}!C{sp['role']['AE SMB']}:C{sp['role']['G&A Staff']},{SP}!D{sp['role']['AE SMB']}:D{sp['role']['G&A Staff']})/12*(1+Payroll_Load)-SUMPRODUCT(({SP}!A{sp['fc0']}:A{sp['fc1']}=5100)+({SP}!A{sp['fc0']}:A{sp['fc1']}=6000)+({SP}!A{sp['fc0']}:A{sp['fc1']}=6010),{SP}!E{sp['fc0']}:E{sp['fc1']})",
         5, "Headcount x salary x (1 + 23% load) = the ledger's payroll in fc_pnl.csv"),
        ("Drivers reproduce December 2026 software, rent and travel",
         f"=({SP}!C{sp['hc_total']}*(Software_Per_Head+Rent_Per_Head)+COUNTA({SP}!A{sp['roster0']}:A{sp['roster1']})*Travel_Per_AE)-SUMPRODUCT(({SP}!A{sp['fc0']}:A{sp['fc1']}=6300)+({SP}!A{sp['fc0']}:A{sp['fc1']}=6400)+({SP}!A{sp['fc0']}:A{sp['fc1']}=6600),{SP}!E{sp['fc0']}:E{sp['fc1']})",
         1, "The per-head cost drivers match the actual run rate"),
        ("Cash: ending cash = December 2026 cash + FY2027 free cash flow", f"=Metrics!{FY}{mt['cash']}-(Metrics!C{mt['cash']}+Metrics!{FY}{mt['fcf']})", 0.01, ""),
        ("Scenario table: active column = live model", f"=SUMPRODUCT(ABS(Scenarios!B{dt_ + 1}:B{max(scn.values())}-INDEX(Scenarios!C{dt_ + 1}:E{max(scn.values())},0,Scenario)))", 0.5,
         "Switching scenarios recomputes the whole model"),
        ("Scenario ordering: Downside < Base < Upside ending ARR", f"=IF(AND(Scenarios!D{scn['Ending ARR (December 2027)']}<Scenarios!C{scn['Ending ARR (December 2027)']},Scenarios!C{scn['Ending ARR (December 2027)']}<Scenarios!E{scn['Ending ARR (December 2027)']}),0,1)", 0, "The levers move the plan in the expected direction"),
        ("No #REF!, #DIV/0!, #VALUE! or other errors on any tab", "=" + sheets_err, 0, ""),
    ]
    row = 5
    for i, (lbl, f, tol, why) in enumerate(checks, 1):
        put(ws, f"A{row}", i, "0", kind="label"); put(ws, f"B{row}", lbl)
        put(ws, f"C{row}", f, '#,##0.00;(#,##0.00);"-"'); put(ws, f"D{row}", tol, '#,##0.00')
        put(ws, f"E{row}", f'=IF(ABS(C{row})<=D{row},"OK","CHECK")', bold=True)
        put(ws, f"F{row}", why, kind="note")
        row += 1
    last_chk = row - 1
    put(ws, "B2", "Overall", bold=True)
    put(ws, "C2", f'=IF(COUNTIF(E5:E{last_chk},"OK")={last_chk - 4},"ALL OK",COUNTIF(E5:E{last_chk},"CHECK")&" to fix")', bold=True)
    from openpyxl.formatting.rule import CellIsRule
    ws.conditional_formatting.add(f"E5:E{last_chk}", CellIsRule(operator="equal", formula=['"OK"'], font=Font(color="008000", bold=True)))
    ws.conditional_formatting.add(f"E5:E{last_chk}", CellIsRule(operator="equal", formula=['"CHECK"'], font=Font(color="C00000", bold=True)))
    ws.freeze_panes = "A5"

    # ================================================================ Cover
    ws = W["Cover"]
    widths(ws, {"A": 3, "B": 26, "C": 100})
    put(ws, "B2", "Fieldstone Software: FY2027 operating plan", bold=True, size=16)
    put(ws, "B3", "A driver-based plan built on the FY2026 latest estimate. Fieldstone Software and all of its data are fictional.", kind="note")
    r_ = 5
    put(ws, f"B{r_}", "How to use it", bold=True, size=12); r_ += 1
    for t in ["Pick a scenario on the Scenarios tab (cell B3: 1 Base, 2 Downside, 3 Upside). Every tab recalculates.",
              "Change any blue number on Assumptions or Scenarios; never type over a black or green cell.",
              "Checks must all show OK (Checks tab, cell C2 = ALL OK)."]:
        put(ws, f"C{r_}", t); r_ += 1
    r_ += 1
    put(ws, f"B{r_}", "Colour code", bold=True, size=12); r_ += 1
    for t, col, fill in [("Blue: an input or a value pasted from the project's data", BLUE, None), ("Black: a formula", BLACK, None),
                         ("Green: a link to another tab", GREEN, None), ("Yellow fill: a key planning lever", BLACK, F_KEY),
                         ("Orange fill: a cell you build yourself (shell version only)", BLACK, F_BUILD)]:
        put(ws, f"C{r_}", t, color=col, fill=fill); r_ += 1
    r_ += 1
    put(ws, f"B{r_}", "Tabs", bold=True, size=12); r_ += 1
    for t, d_ in [("Dashboard", "FY2027 plan vs FY2026 latest estimate, what the plan shows, charts"),
                  ("Scenarios", "The scenario switch, four levers, and a live comparison of all three scenarios"),
                  ("Assumptions", "Every input, with its source: quotas, ramp, attainment, retention rates with one-offs removed, cost drivers, hiring plan"),
                  ("Starting Point", "Where FY2026 lands, copied from data/marts and data/raw (each row names its source file)"),
                  ("Sales Capacity", "AE roster and hiring plan, ramp, ramped quota, attainment, seasonality: bookings by segment and month" + ("  [YOUR TAB]" if SHELL else "")),
                  ("ARR", "ARR waterfall by segment, revenue, bookings by channel"),
                  ("Headcount", "Headcount by role from planning ratios, and salaries"),
                  ("P&L", "Account detail by department and the functional P&L"),
                  ("Commissions", "Base commission plus quarterly accelerator, by segment and quarter" + ("  [YOUR TAB]" if SHELL else "")),
                  ("Metrics", "ARR growth, NRR, GRR, gross margin, CAC payback, magic number, Rule of 40, burn multiple, cash"),
                  ("Checks", "Tie-outs that prove the model is internally consistent and starts from the FY2026 numbers")]:
        put(ws, f"B{r_}", t, bold=True); put(ws, f"C{r_}", d_); r_ += 1
    r_ += 1
    put(ws, f"B{r_}", "Lessons from FY2026 built into this plan", bold=True, size=12); r_ += 1
    for t in ["1. Sales capacity uses realistic start dates: every hire starts the hiring-slip months after its planned date (2026 hires were 2 to 4 months late).",
              "2. Enterprise attainment is a range (scenario lever), not a single number: 49% in 2026, 124% in 2025.",
              "3. Retention rates exclude one-time events: the August 2026 Halvorsen Freight churn is removed; the 2025 price increase is outside the window.",
              "4. Marketing dollars move from Inbound toward Partner (Partner customers keep 112% of revenue vs 92%).",
              "5. Headcount is planned to the company's ratios, so the 2026 savings from unfilled roles are not banked as a run rate."]:
        put(ws, f"C{r_}", t); r_ += 1
    r_ += 1
    put(ws, f"B{r_}", "Source", bold=True, size=12); r_ += 1
    put(ws, f"C{r_}", "github.com/rilozano2/saas-fpa-sql-excel: the SQL builds every number on the Starting Point tab; excel/build_plan.py lays out this workbook.")

    # print setup and tab colours
    for t, colr in [("Scenarios", "FFC000"), ("Assumptions", "0070C0"), ("Starting Point", "0070C0"), ("Checks", "00B050"),
                    ("Dashboard", "1F3864"), ("Sales Capacity", "C55A11" if SHELL else "7F7F7F"), ("Commissions", "C55A11" if SHELL else "7F7F7F")]:
        W[t].sheet_properties.tabColor = colr
    for ws in W.values():
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToWidth = 1
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.page_setup.fitToHeight = 0
    W["Dashboard"].page_setup.fitToHeight = 1      # the dashboard prints on one page
    wb.active = 1
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"wrote {OUT} ({'shell' if SHELL else 'full'})")


if __name__ == "__main__":
    main()
