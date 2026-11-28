"""Render the README charts from fieldstone.duckdb into docs/charts/.

    .venv/bin/python charts.py

Palette: categorical slots 1-3 (blue, orange, aqua) validated all-pairs for color vision deficiency;
status green/red only where a bar means favorable/unfavorable, and always with a value label.
"""

from pathlib import Path

import duckdb
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
import numpy as np  # noqa: E402
from matplotlib.colors import LinearSegmentedColormap, TwoSlopeNorm  # noqa: E402

ROOT = Path(__file__).resolve().parent
OUT = ROOT / "docs" / "charts"
OUT.mkdir(parents=True, exist_ok=True)
con = duckdb.connect(str(ROOT / "fieldstone.duckdb"), read_only=True)

SURFACE, INK, INK2, MUTED, GRID, AXIS = "#fcfcfb", "#0b0b0b", "#52514e", "#898781", "#e1e0d9", "#c3c2b7"
SERIES = {"SMB": "#2a78d6", "Mid-Market": "#eb6834", "Enterprise": "#1baf7a"}   # fixed by entity
CHANNEL = {"Inbound": "#2a78d6", "Outbound": "#eb6834", "Partner": "#1baf7a"}
GOOD, BAD, TOTAL = "#0ca30c", "#d03b3b", "#52514e"

plt.rcParams.update({
    "font.family": ["Helvetica Neue", "Arial", "DejaVu Sans"], "font.size": 10, "text.color": INK,
    "axes.facecolor": SURFACE, "figure.facecolor": SURFACE, "axes.edgecolor": AXIS, "axes.labelcolor": INK2,
    "axes.grid": True, "axes.grid.axis": "y", "grid.color": GRID, "grid.linewidth": 0.6, "axes.axisbelow": True,
    "xtick.color": MUTED, "ytick.color": MUTED, "axes.spines.top": False, "axes.spines.right": False,
    "axes.spines.left": False, "axes.titlesize": 12, "axes.titleweight": "bold", "axes.titlelocation": "left",
    "axes.titlepad": 26, "legend.frameon": False, "savefig.dpi": 200, "savefig.bbox": "tight",
    "text.parse_math": False,   # titles contain dollar amounts, not math
})


def df(sql):
    return con.execute(sql).df()


def money(x, _=None, decimals=0):
    sign = "-" if x < 0 else ""
    x = abs(x)
    if x == 0:
        return "$0"
    return f"{sign}${x / 1e6:,.{decimals}f}M" if x >= 1e6 else f"{sign}${x / 1e3:,.0f}K"


def subtitle(ax, text):
    ax.text(0, 1.015, text, transform=ax.transAxes, color=INK2, fontsize=9, va="bottom")


# 1. ARR by segment, quarterly ----------------------------------------------------------------
d = df("""SELECT c.quarter_label AS q, w.segment, w.ending_arr FROM arr_waterfall w JOIN calendar c USING (month)
          WHERE month(w.month) % 3 = 0 OR w.month = (SELECT max(month) FROM calendar) ORDER BY 1""")
d = d.pivot(index="q", columns="segment", values="ending_arr")[list(SERIES)]
fig, ax = plt.subplots(figsize=(10, 4.6))
x = np.arange(len(d))
bottom = np.zeros(len(d))
for seg, color in SERIES.items():
    ax.bar(x, d[seg], bottom=bottom, color=color, width=0.72, edgecolor=SURFACE, linewidth=2, label=seg)
    bottom += d[seg].values
for i in (0, 7, 11, 15, len(d) - 1):
    ax.text(x[i], bottom[i] + 6e5, money(bottom[i], decimals=1), ha="center", fontsize=9, color=INK)
ax.set_xticks(x, [q.replace("-", "\n") if i % 2 == 0 else "" for i, q in enumerate(d.index)], fontsize=8)
ax.yaxis.set_major_formatter(money)
ax.set_title("ARR grew from $5.6M to $47.8M; Mid-Market and Enterprise carry it")
subtitle(ax, "Ending ARR by segment, each quarter (2026-Q4 is October)")
ax.legend(ncol=3, loc="upper left", bbox_to_anchor=(0, 0.98))
fig.savefig(OUT / "arr_by_segment.png")
plt.close(fig)

# 2. Net and gross revenue retention ------------------------------------------------------------
d = df("SELECT month, nrr, grr FROM retention_ttm_rates WHERE segment = 'Total' ORDER BY month")
fig, ax = plt.subplots(figsize=(10, 4.2))
ax.axhline(1.0, color=AXIS, linewidth=1)
ax.plot(d["month"], d["nrr"], color=SERIES["SMB"], linewidth=2, label="Net revenue retention")
ax.plot(d["month"], d["grr"], color=SERIES["Mid-Market"], linewidth=2, label="Gross revenue retention")
for col, color in (("nrr", SERIES["SMB"]), ("grr", SERIES["Mid-Market"])):
    ax.text(d["month"].iloc[-1], d[col].iloc[-1], f"  {d[col].iloc[-1]:.1%}", va="center", fontsize=9, color=INK)
for when, text, offset in (("2025-02-01", "January 2025 price increase", (-175, 12)),
                           ("2026-08-01", "Largest customer churns\n(August 2026)", (-150, 30))):
    row = d[d["month"] == np.datetime64(when)].iloc[0]
    ax.annotate(text, xy=(row["month"], row["grr"] if "churn" in text else row["nrr"]), xytext=offset,
                textcoords="offset points", fontsize=9, color=INK2,
                arrowprops={"arrowstyle": "-", "color": MUTED, "linewidth": 0.8})
ax.yaxis.set_major_formatter(lambda v, _: f"{v:.0%}")
ax.set_ylim(0.84, 1.08)
ax.set_title("Pricing pushed net retention above 100%; churn kept gross retention near 90%")
subtitle(ax, "Trailing 12 months, all customers")
ax.legend(loc="upper left", bbox_to_anchor=(0, 0.98))
fig.savefig(OUT / "retention.png")
plt.close(fig)


# 3 + 4. Waterfall bridges ------------------------------------------------------------------------
def waterfall(steps, title, sub, fname, higher_is_better=True):
    """steps: list of (label, value, kind) with kind 'total' or 'delta'."""
    fig, ax = plt.subplots(figsize=(10, 4.4))
    running, lows, highs = 0.0, [0.0], [0.0]
    pad = max(abs(s[1]) for s in steps) * 0.025
    for i, (label, value, kind) in enumerate(steps):
        if kind == "total":
            ax.bar(i, value, color=TOTAL, width=0.6)
            running = value
            # Label beyond the bar's far end: below a negative total, above a positive one.
            ax.text(i, value + (pad if value >= 0 else -pad), money(value, decimals=1), ha="center",
                    va="bottom" if value >= 0 else "top", fontsize=9, color=INK)
            lows.append(value)
            highs.append(value)
        else:
            good = (value > 0) == higher_is_better
            ax.bar(i, value, bottom=running, color=GOOD if good else BAD, width=0.6)
            top = max(running, running + value)
            ax.text(i, top + pad, ("+" if value > 0 else "") + money(value, decimals=1), ha="center", va="bottom",
                    fontsize=9, color=INK)
            running += value
            lows.append(running)
            highs.append(top)
    ax.set_ylim(min(lows) - pad * 4, max(highs) + pad * 4)
    ax.set_xticks(range(len(steps)), [s[0] for s in steps], fontsize=9)
    ax.yaxis.set_major_formatter(money)
    ax.axhline(0, color=AXIS, linewidth=1)
    ax.set_title(title)
    subtitle(ax, sub)
    fig.savefig(OUT / fname)
    plt.close(fig)


b = df("SELECT line_item, budget, actual FROM bva_income_statement_ytd").set_index("line_item")
op_b, op_a = b.loc["Operating income", "budget"], b.loc["Operating income", "actual"]
waterfall([
    ("Budget\noperating income", op_b, "total"),
    ("Revenue", b.loc["Revenue", "actual"] - b.loc["Revenue", "budget"], "delta"),
    ("Cost of\nrevenue", -(b.loc["Cost of revenue", "actual"] - b.loc["Cost of revenue", "budget"]), "delta"),
    ("Sales and\nmarketing", -(b.loc["Sales and marketing", "actual"] - b.loc["Sales and marketing", "budget"]), "delta"),
    ("R&D", -(b.loc["Research and development", "actual"] - b.loc["Research and development", "budget"]), "delta"),
    ("G&A", -(b.loc["General and administrative", "actual"] - b.loc["General and administrative", "budget"]), "delta"),
    ("Actual\noperating income", op_a, "total"),
], "Missed on revenue, beat on profit: operating loss $2.9M better than budget",
   "FY2026 January to October. Green helps operating income, red hurts it.", "opinc_bridge_fy2026.png")

k = df("SELECT * FROM bookings_bva_ytd").set_index("segment")
late = k["of_which_late_hiring"].sum()
other_cap = k["capacity_effect"].sum() - late
waterfall([
    ("Budget\nnew ARR", k["budget_bookings"].sum(), "total"),
    ("Late AE\nhiring", late, "delta"),
    ("Other capacity\n(attrition)", other_cap, "delta"),
    ("Enterprise\nproductivity", k.loc["Enterprise", "productivity_effect"], "delta"),
    ("SMB and Mid-Market\nproductivity", k.loc[["SMB", "Mid-Market"], "productivity_effect"].sum(), "delta"),
    ("Actual\nnew ARR", k["actual_bookings"].sum(), "total"),
], "Bookings missed by $3.3M: a third from late hiring, the rest from Enterprise deals",
   "FY2026 January to October new-logo ARR booked. Capacity = ramped AE-months; productivity = bookings per ramped AE-month.",
   "bookings_bridge_fy2026.png")

# 5. Cohort net dollar retention heatmap --------------------------------------------------------
d = df("""SELECT cohort, months_since_start AS m, net_dollar_retention AS ndr FROM cohort_retention
          WHERE months_since_start IN (0, 3, 6, 9, 12, 15, 18, 21, 24, 30, 36) AND cohort < '2026'""")
d = d.pivot(index="cohort", columns="m", values="ndr")
fig, ax = plt.subplots(figsize=(10, 6))
cmap = LinearSegmentedColormap.from_list("div", ["#d03b3b", "#f0efec", "#2a78d6"])   # red - neutral - blue
ax.imshow(d.values, cmap=cmap, norm=TwoSlopeNorm(vmin=0.7, vcenter=1.0, vmax=1.3), aspect="auto")
for i in range(d.shape[0]):
    for j in range(d.shape[1]):
        v = d.values[i, j]
        if not np.isnan(v):
            ax.text(j, i, f"{v:.0%}", ha="center", va="center", fontsize=7.5, color=INK)
ax.set_xticks(range(d.shape[1]), [f"M{m}" for m in d.columns])
ax.set_yticks(range(d.shape[0]), d.index)
ax.grid(False)
ax.set_title("Cohorts diverge: two years in, they keep anywhere from 76% to 117% of starting revenue")
subtitle(ax, "Net dollar retention by acquisition quarter vs month-0 MRR. Blue above 100%, red below.")
fig.savefig(OUT / "cohort_retention.png")
plt.close(fig)

# 6. Channel economics: CAC payback (left) and retention (right), two panels, no shared axis ----
cac = df("SELECT fiscal_year, channel, cac_payback_months FROM unit_economics_channel WHERE fiscal_year >= 2024")
ret = df("SELECT channel, nrr, grr FROM retention_by_channel WHERE month = DATE '2025-10-01'")
fig, (a1, a2) = plt.subplots(1, 2, figsize=(11, 4.2), gridspec_kw={"width_ratios": [1.4, 1]})
years = sorted(cac["fiscal_year"].unique())
w = 0.26
for j, (ch, color) in enumerate(CHANNEL.items()):
    vals = [cac[(cac.fiscal_year == y) & (cac.channel == ch)]["cac_payback_months"].iloc[0] for y in years]
    xs = np.arange(len(years)) + (j - 1) * (w + 0.02)
    a1.bar(xs, vals, width=w, color=color, label=ch)
    for xx, v in zip(xs, vals):
        a1.text(xx, v + 0.5, f"{v:.0f}", ha="center", fontsize=8, color=INK)
a1.set_xticks(range(len(years)), [str(y) if y < 2026 else "2026 YTD" for y in years])
a1.set_title("CAC payback (months)")
a1.legend(ncol=3, loc="upper left")
a1.set_ylim(0, 32)
ret = ret.set_index("channel").loc[list(CHANNEL)]
xs = np.arange(len(ret))
a2.bar(xs, ret["nrr"], width=0.55, color=[CHANNEL[c] for c in ret.index])
for xx, v in zip(xs, ret["nrr"]):
    a2.text(xx, v + 0.01, f"{v:.0%}", ha="center", fontsize=9, color=INK)
a2.axhline(1.0, color=AXIS, linewidth=1)
a2.set_xticks(xs, ret.index)
a2.set_ylim(0.6, 1.2)
a2.yaxis.set_major_formatter(lambda v, _: f"{v:.0%}")
a2.set_title("Net revenue retention, Oct 2025 to Oct 2026")
fig.suptitle("Inbound is the costliest channel to acquire through; partner customers retain best",
             x=0.01, ha="left", fontsize=12, fontweight="bold", y=1.10)
fig.savefig(OUT / "channel_economics.png")
plt.close(fig)

print(f"Wrote {len(list(OUT.glob('*.png')))} charts to docs/charts/")
