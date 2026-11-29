"""Generate the raw data for Fieldstone Software, a fictional B2B SaaS company.

    .venv/bin/python generate/generate_data.py

Everything is simulated from one causal chain, so the numbers tie out the way a real company's do:

    sales reps (hired, ramped, some leave)
      -> opportunities (won, lost, still open)
      -> customers and subscription events (new, expansion, contraction, churn)
      -> invoices, revenue recognition, deferred revenue, collections
      -> payroll, commissions, vendor spend
      -> a double-entry general ledger

The FY2026 budget is built the way an FP&A team would build it in December 2025: from the hiring plan,
quotas, an attainment assumption and FY2025 retention rates. The 2026 actuals then diverge from it for
reasons the analysis should be able to find (see STORIES below).

All data is made up. Seeded, so every run produces identical files.
"""

from __future__ import annotations

import math
from collections import defaultdict
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path(__file__).resolve().parent.parent
RAW = ROOT / "data" / "raw"
rng = np.random.default_rng(20261128)

# ------------------------------------------------------------------ calendar
START = pd.Period("2022-01", "M")
LAST_ACTUAL = pd.Period("2026-10", "M")          # books closed through October 2026
N_ACT = (LAST_ACTUAL - START).n + 1              # 58 months of actuals
BUDGET_YEAR = 2026
BUDGET_T0 = (pd.Period(f"{BUDGET_YEAR}-01", "M") - START).n


def month(t: int) -> pd.Period:
    return START + t


def year(t: int) -> int:
    return month(t).year


def month_end(t: int) -> pd.Timestamp:
    return month(t).to_timestamp(how="end").normalize()


# ------------------------------------------------------------------ go-to-market assumptions
@dataclass(frozen=True)
class Segment:
    name: str
    acv_mean: float          # average first-year contract value of a new customer
    acv_sigma: float         # lognormal spread of deal sizes
    quota: float             # annual new-ARR quota per fully ramped AE
    win_rate: float          # share of opportunities won
    cycle_days: float        # average days from opportunity created to closed
    annual_billing: bool     # True: invoiced 12 months up front; False: invoiced monthly
    churn: float             # SMB: monthly churn hazard; annual plans: churn probability at renewal
    upsell_p: float          # monthly probability of a mid-term upsell
    upsell_size: float       # upsell as a share of current MRR
    downsell_p: float        # probability of a contraction (monthly for SMB, at renewal otherwise)
    downsell_size: float
    commission_rate: float   # commission on first-year ACV booked
    ae_salary: float
    channel_mix: tuple       # (Inbound, Outbound, Partner)


SEGMENTS = {
    "SMB": Segment("SMB", 9_500, 0.45, 430_000, 0.28, 35, False, 0.018, 0.014, 0.25, 0.004, 0.20, 0.10, 78_000, (0.65, 0.20, 0.15)),
    "Mid-Market": Segment("Mid-Market", 42_000, 0.50, 720_000, 0.22, 80, True, 0.09, 0.028, 0.24, 0.08, 0.15, 0.09, 98_000, (0.40, 0.40, 0.20)),
    "Enterprise": Segment("Enterprise", 160_000, 0.55, 1_100_000, 0.17, 160, True, 0.05, 0.035, 0.22, 0.07, 0.12, 0.08, 135_000, (0.15, 0.60, 0.25)),
}
CHANNELS = ("Inbound", "Outbound", "Partner")
CHURN_MULT = {"Inbound": 1.0, "Outbound": 1.15, "Partner": 0.75}   # partner-sourced customers stick better
UPSELL_MULT = {"Inbound": 1.0, "Outbound": 0.9, "Partner": 1.2}

RAMP = [0.0, 0.15, 0.35, 0.60, 0.80]          # productivity in months 0-4 after hire, 1.0 after
SEASON = np.array([0.75, 0.85, 1.15, 0.85, 0.95, 1.15, 0.80, 0.90, 1.15, 0.95, 1.05, 1.45])
SEASON = SEASON / SEASON.mean()               # quarter-end and year-end pushes
MACRO = {2022: 1.00, 2023: 0.86, 2024: 1.00, 2025: 1.04, 2026: 0.97}   # 2023: buyers froze budgets
BUDGET_ATTAINMENT = 0.85                      # FY2026 budget assumes AEs hit 85% of ramped quota (their track record)

PRICE_INCREASE = pd.Period("2025-01", "M")    # list price +7% for SMB; +5% uplift at annual renewals from 2025
SMB_PRICE_INCREASE = 0.07
RENEWAL_UPLIFT = 0.05

PARTNER_FEE = 0.15                            # referral fee on first-year ACV of partner-sourced deals
MARKETING_PROGRAMS = 0.14                     # programs spend as a share of trailing revenue
MARKETING_SPLIT = {"Inbound": 0.75, "Outbound": 0.15, "Partner": 0.10}
ACCELERATOR = 1.5                             # commission multiplier on bookings above quarterly quota

# ------------------------------------------------------------------ people and cost assumptions
ROLE_DEPT_SALARY = {
    "AE SMB": ("Sales", 78_000), "AE Mid-Market": ("Sales", 98_000), "AE Enterprise": ("Sales", 135_000),
    "SDR": ("Sales", 62_000), "Sales Manager": ("Sales", 155_000), "Sales Ops": ("Sales", 110_000),
    "Marketer": ("Marketing", 105_000), "CSM": ("Customer Success", 88_000),
    "Support Engineer": ("Support", 70_000), "Engineer": ("R&D", 155_000), "G&A Staff": ("G&A", 115_000),
}
AE_ROLE = {"SMB": "AE SMB", "Mid-Market": "AE Mid-Market", "Enterprise": "AE Enterprise"}
# Non-sales headcount targets as a function of ARR in $M (the planning ratios the company uses).
HC_TARGET = {
    "Marketer": (4, 2.6), "CSM": (2, 1.5), "Support Engineer": (2, 1.8), "Engineer": (16, 0.85), "G&A Staff": (5, 2.8),
}
PAYROLL_LOAD = 0.23                           # payroll taxes and benefits on top of salary
MERIT_RAISE = 0.04                            # every January
ATTRITION = {"AE": 0.015, "other": 0.010}     # monthly hazard
FILL_RATE = 0.5                               # share of open non-sales roles filled each month
SOFTWARE_PER_HEAD = 300                       # monthly, charged to the employee's department
RENT_PER_HEAD = 700                           # monthly, charged to G&A
TRAVEL_PER_AE = 1_500                         # monthly, Sales
PROF_FEES = 35_000                            # monthly G&A, plus an audit each March
AUDIT_FEE = 120_000
HOSTING_PCT, HOSTING_FIXED = 0.11, 40_000     # cost of revenue

# AE hiring plan: (segment, planned hire month). 2026 hires ran 2-4 months late (STORIES).
AE_PLAN = (
    [("SMB", "2022-04"), ("Mid-Market", "2022-03"), ("Mid-Market", "2022-09"), ("Enterprise", "2022-06")]
    + [("Mid-Market", "2023-05")]
    + [("SMB", m) for m in ("2024-03", "2024-08")] + [("Mid-Market", m) for m in ("2024-02", "2024-07")] + [("Enterprise", "2024-05")]
    + [("SMB", m) for m in ("2025-02", "2025-07")] + [("Mid-Market", m) for m in ("2025-01", "2025-04", "2025-09")]
    + [("Enterprise", m) for m in ("2025-03", "2025-08")]
    + [("SMB", m) for m in ("2026-01", "2026-03", "2026-05")] + [("Mid-Market", m) for m in ("2026-01", "2026-02", "2026-04", "2026-06")]
    + [("Enterprise", m) for m in ("2026-02", "2026-04")]
)
FUNDING = {pd.Period("2024-03", "M"): 45_000_000}   # Series B
OPENING_CASH = 30_000_000

# The stories the analysis should surface. Kept in one place so the README can be checked against them.
STORIES = {
    "slowdown_2023": "Buyers froze budgets in 2023 (MACRO 0.86), so bookings dipped and hiring slowed.",
    "price_increase_2025": "January 2025 price increase: SMB +7% and a 5% uplift at annual renewals, lifting NRR.",
    "late_ae_hires_2026": "Every 2026 AE hire started 2-4 months late, so ramped capacity and bookings missed budget.",
    "enterprise_churn_2026": "Halvorsen Freight, the largest Enterprise customer ($620K ARR in 2022, $865K by 2026), churned at its August 2026 renewal.",
    "rd_freeze_2026": "R&D froze hiring from July 2026 after the bookings miss, so opex came in under budget.",
    "marketing_slip_2026": "A Q1 2026 campaign slipped: marketing programs ran at 70% of plan in Q1 and 120% in Q2.",
}


# ------------------------------------------------------------------ entities
@dataclass
class Rep:
    rep_id: str
    segment: str
    hire_t: int
    skill: float
    term_t: int | None = None
    planned_t: int | None = None

    def ramp(self, t: int) -> float:
        k = t - self.hire_t
        if k < 0 or (self.term_t is not None and t >= self.term_t):
            return 0.0
        return RAMP[k] if k < len(RAMP) else 1.0


@dataclass
class Customer:
    customer_id: str
    name: str
    segment: str
    channel: str
    rep_id: str | None
    signed_t: int            # month the deal closed (-1 for customers acquired before 2022)
    start_t: int             # first month of service and revenue
    acquired: str            # acquisition month label (cohort)
    mrr: float
    renewal_t: int | None = None
    active: bool = True
    churn_t: int | None = None


@dataclass
class Employee:
    employee_id: str
    role: str
    hire_t: int
    salary: float
    term_t: int | None = None
    rep_id: str | None = None

    @property
    def department(self) -> str:
        return ROLE_DEPT_SALARY[self.role][0]

    def active(self, t: int) -> bool:
        return self.hire_t <= t and (self.term_t is None or t < self.term_t)


# ------------------------------------------------------------------ helpers
ADJ = ["Apex", "Blue", "Cedar", "Summit", "North", "Iron", "Silver", "Harbor", "Granite", "Bright", "Clear", "Pioneer",
       "Atlas", "Union", "Coastal", "Prairie", "Keystone", "Evergreen", "Liberty", "Redwood", "Meridian", "Beacon", "Crescent", "Lakeside"]
NOUN = ["Logistics", "Health", "Foods", "Builders", "Dental", "Freight", "Labs", "Retail", "Energy", "Capital", "Studios", "Clinics",
        "Manufacturing", "Hospitality", "Analytics", "Media", "Supply", "Motors", "Pharma", "Holdings", "Partners", "Systems", "Farms", "Realty"]
_names: set[str] = set()


def company_name() -> str:
    while True:
        n = f"{rng.choice(ADJ)} {rng.choice(NOUN)}"
        if n in _names:
            n = f"{n} {rng.choice(['Group', 'Co', 'Inc', 'LLC', 'Corp'])}"
        if n not in _names:
            _names.add(n)
            return n


def deal_acv(seg: Segment) -> float:
    mu = math.log(seg.acv_mean) - seg.acv_sigma**2 / 2
    return float(round(rng.lognormal(mu, seg.acv_sigma), -2))


def pick_channel(seg: Segment) -> str:
    return str(rng.choice(CHANNELS, p=seg.channel_mix))


def arr_m(customers) -> float:
    return sum(c.mrr for c in customers if c.active) * 12 / 1e6


# ------------------------------------------------------------------ simulation state
reps: list[Rep] = []
employees: list[Employee] = []
customers: list[Customer] = []
events: list[dict] = []          # subscription events: one row per MRR change
invoices: list[dict] = []
opps: list[dict] = []
gl: list[dict] = []
_je = [0]
_ids = defaultdict(int)


def new_id(prefix: str, width: int = 5) -> str:
    _ids[prefix] += 1
    return f"{prefix}-{_ids[prefix]:0{width}d}"


def post(t: int, source: str, memo: str, lines: list[tuple]):
    """lines: (account, debit, credit, department, segment). Every journal entry must balance."""
    _je[0] += 1
    d = round(sum(l[1] for l in lines), 2)
    c = round(sum(l[2] for l in lines), 2)
    assert abs(d - c) < 0.01, f"unbalanced JE {source} {memo}: {d} vs {c}"
    for acct, dr, cr, dept, seg in lines:
        if round(dr, 2) == 0 and round(cr, 2) == 0:
            continue
        gl.append({"je_id": f"JE-{_je[0]:06d}", "posting_date": month_end(t).date(), "period": str(month(t)), "account_id": acct,
                   "department": dept, "segment": seg, "debit": round(dr, 2), "credit": round(cr, 2), "source": source, "memo": memo})


def hire(role: str, t: int, rep_id: str | None = None) -> Employee:
    base = ROLE_DEPT_SALARY[role][1] * (1 + MERIT_RAISE) ** max(0, year(t) - 2022)
    e = Employee(new_id("EMP", 4), role, t, round(base * rng.uniform(0.92, 1.08), -2), rep_id=rep_id)
    employees.append(e)
    return e


def hire_ae(seg_name: str, t: int, planned_t: int | None = None) -> Rep:
    r = Rep(new_id("REP", 3), seg_name, t, float(rng.lognormal(-0.19, 0.25)), planned_t=planned_t)
    reps.append(r)
    hire(AE_ROLE[seg_name], t, r.rep_id)
    return r


def headcount(role: str, t: int) -> int:
    return sum(1 for e in employees if e.role == role and e.active(t))


# ------------------------------------------------------------------ opening state (January 2022)
def seed():
    # Customers acquired 2019-2021, about $5.2M ARR, plus one large Enterprise account (STORIES).
    counts = {"SMB": 150, "Mid-Market": 48, "Enterprise": 9}
    for seg_name, n in counts.items():
        seg = SEGMENTS[seg_name]
        for _ in range(n):
            acq = pd.Period(f"{rng.integers(2019, 2022)}-{rng.integers(1, 13):02d}", "M")
            c = Customer(new_id("CUS"), company_name(), seg_name, pick_channel(seg), None, -1, 0, str(acq), deal_acv(seg) / 12)
            if seg.annual_billing:
                c.renewal_t = (acq.month - 1) % 12   # next anniversary within 2022 (0 = January 2022)
            customers.append(c)
    halv = Customer(new_id("CUS"), "Halvorsen Freight", "Enterprise", "Outbound", None, -1, 0, "2020-08", 620_000 / 12, renewal_t=7)
    customers.append(halv)
    for c in customers:
        events.append({"customer_id": c.customer_id, "period": str(month(0)), "event_type": "opening", "mrr_change": round(c.mrr, 2)})

    # Opening balance sheet: cash, plus deferred revenue on annual contracts billed before 2022.
    deferred = sum(c.mrr * c.renewal_t for c in customers if c.renewal_t is not None)
    post(0, "opening", "Opening balances", [("1000", OPENING_CASH + deferred, 0, None, None), ("2200", 0, deferred, None, None),
                                            ("3000", 0, OPENING_CASH, None, None)])

    # Team on day one: fully ramped AEs plus the rest of the company sized to ARR.
    for seg_name, n in {"SMB": 3, "Mid-Market": 3, "Enterprise": 2}.items():
        for _ in range(n):
            hire_ae(seg_name, -int(rng.integers(8, 30)))
    a = arr_m(customers)
    for role, (base, per) in HC_TARGET.items():
        for _ in range(round(base + a / per)):
            hire(role, -int(rng.integers(3, 30)))
    sync_sales_support(0)


def sync_sales_support(t: int, fill: float = 1.0):
    """SDRs, managers and sales ops scale with the AE team."""
    aes = [r for r in reps if r.hire_t <= t and (r.term_t is None or t < r.term_t)]
    big = sum(1 for r in aes if r.segment != "SMB")
    need = {"SDR": math.ceil(0.5 * big), "Sales Manager": math.ceil(len(aes) / 7), "Sales Ops": 1 + len(aes) // 15}
    for role, n in need.items():
        gap = n - headcount(role, t)
        for _ in range(max(0, gap)):
            if fill >= 1 or rng.random() < fill:
                hire(role, t)


# ------------------------------------------------------------------ monthly simulation
def simulate():
    plan = sorted(((pd.Period(m, "M") - START).n, s) for s, m in AE_PLAN)
    backfills: list[tuple[int, str]] = []
    rev_hist: list[float] = []
    q_book = defaultdict(float)       # (rep, quarter) -> bookings, for the accelerator true-up
    ap_due = defaultdict(float)       # month -> vendor payments due
    comm_due = defaultdict(float)     # month -> commissions payable
    ar_due = defaultdict(float)       # month -> collections due
    plan_rows = []

    for t in range(N_ACT):
        y = year(t)
        # ---- AE hiring (plan, with 2026 delays) and backfills for AEs who left
        for pt, seg_name in [p for p in plan if p[0] == t]:
            delay = int(rng.integers(2, 5)) if y == 2026 else int(rng.integers(0, 2))
            backfills.append((pt + delay, seg_name, pt))
            plan_rows.append({"segment": seg_name, "planned_period": str(month(pt)), "actual_period": str(month(pt + delay)) if pt + delay < N_ACT else None})
        for bt, seg_name, pt in [b for b in backfills if b[0] == t]:
            hire_ae(seg_name, t, planned_t=pt)
        backfills = [b for b in backfills if b[0] != t]
        for r in reps:
            if r.hire_t < t and r.term_t is None and rng.random() < ATTRITION["AE"]:
                r.term_t = t
                for e in employees:
                    if e.rep_id == r.rep_id:
                        e.term_t = t
                backfills.append((t + 2, r.segment, None))

        # ---- non-sales attrition and hiring to the planning ratios
        a = arr_m(customers)
        for e in employees:
            if e.rep_id is None and e.term_t is None and e.hire_t < t and rng.random() < ATTRITION["other"]:
                e.term_t = t
        for role, (base, per) in HC_TARGET.items():
            gap = round(base + a / per) - headcount(role, t)
            fill = 0.0 if (role == "Engineer" and month(t) >= pd.Period("2026-07", "M")) else FILL_RATE
            for _ in range(max(0, gap)):
                if rng.random() < fill:
                    hire(role, t)
        sync_sales_support(t, fill=FILL_RATE)
        if month(t).month == 1 and t > 0:
            for e in employees:
                if e.active(t):
                    e.salary = round(e.salary * (1 + MERIT_RAISE), -2)

        # ---- bookings: each active AE closes deals against ramped quota
        new_by_channel = defaultdict(float)
        for r in reps:
            ramp = r.ramp(t)
            if ramp == 0:
                continue
            seg = SEGMENTS[r.segment]
            expected = seg.quota / 12 * ramp * r.skill * SEASON[month(t).month - 1] * MACRO[y]
            n_won = rng.poisson(expected / seg.acv_mean)
            q = f"{y}Q{month(t).quarter}"
            for _ in range(n_won):
                acv = deal_acv(seg)
                ch = pick_channel(seg)
                cust = Customer(new_id("CUS"), company_name(), r.segment, ch, r.rep_id, t, t + 1, str(month(t)), acv / 12)
                if seg.annual_billing:
                    cust.renewal_t = t + 13
                customers.append(cust)
                close = month(t).to_timestamp() + pd.Timedelta(days=int(rng.integers(0, month(t).days_in_month)))
                created = close - pd.Timedelta(days=int(rng.gamma(4, seg.cycle_days / 4)))
                opps.append({"opportunity_id": new_id("OPP", 6), "rep_id": r.rep_id, "segment": r.segment, "channel": ch,
                             "created_date": created.date(), "close_date": close.date(), "stage": "Closed Won",
                             "arr": acv, "customer_id": cust.customer_id})
                q_book[(r.rep_id, q)] += acv
                new_by_channel[ch] += acv
                # Commission accrues at the base rate in the month booked; partner fee owed on partner deals.
                comm = acv * seg.commission_rate
                post(t, "commissions", f"Commission accrual {r.rep_id}", [("6100", comm, 0, "Sales", r.segment), ("2100", 0, comm, None, None)])
                comm_due[t + 1] += comm
                if ch == "Partner":
                    fee = acv * PARTNER_FEE
                    post(t, "partner_fees", f"Referral fee {cust.customer_id}", [("6210", fee, 0, "Sales", r.segment), ("2000", 0, fee, None, None)])
                    ap_due[t + 1] += fee
            # Lost opportunities, at the segment's win rate
            n_lost = rng.poisson(max(n_won, expected / seg.acv_mean) * (1 - seg.win_rate) / seg.win_rate)
            for _ in range(n_lost):
                close = month(t).to_timestamp() + pd.Timedelta(days=int(rng.integers(0, month(t).days_in_month)))
                created = close - pd.Timedelta(days=int(rng.gamma(3, seg.cycle_days / 3)))
                opps.append({"opportunity_id": new_id("OPP", 6), "rep_id": r.rep_id, "segment": r.segment, "channel": pick_channel(seg),
                             "created_date": created.date(), "close_date": close.date(), "stage": "Closed Lost",
                             "arr": deal_acv(seg), "customer_id": None})
            # Quarter end: accelerator true-up on bookings above ramped quarterly quota.
            if month(t).month % 3 == 0:
                q_quota = sum(seg.quota / 12 * r.ramp(t - k) for k in range(3))
                over = q_book[(r.rep_id, q)] - q_quota
                if over > 0:
                    extra = over * seg.commission_rate * (ACCELERATOR - 1)
                    post(t, "commissions", f"Accelerator true-up {r.rep_id} {q}", [("6100", extra, 0, "Sales", r.segment), ("2100", 0, extra, None, None)])
                    comm_due[t + 1] += extra

        # ---- existing customers: starts, renewals, expansion, contraction, churn
        for c in customers:
            if not c.active or c.start_t > t:
                continue
            seg = SEGMENTS[c.segment]
            bill = 0.0
            if c.start_t == t and c.signed_t >= 0:
                events.append({"customer_id": c.customer_id, "period": str(month(t)), "event_type": "new", "mrr_change": round(c.mrr, 2)})
                bill = c.mrr * (12 if seg.annual_billing else 1)
            elif seg.annual_billing and c.renewal_t == t:
                forced = c.name == "Halvorsen Freight" and y == 2026
                if forced or rng.random() < seg.churn * CHURN_MULT[c.channel]:
                    churn(c, t)
                    continue
                change = 0.0
                if rng.random() < seg.downsell_p:
                    change -= c.mrr * seg.downsell_size
                if month(t) >= PRICE_INCREASE:
                    change += (c.mrr + change) * RENEWAL_UPLIFT
                if change:
                    log(c, t, "contraction" if change < 0 else "expansion", change)
                c.renewal_t = t + 12
                bill = c.mrr * 12
            elif not seg.annual_billing and c.start_t < t:
                if rng.random() < seg.churn * CHURN_MULT[c.channel]:
                    churn(c, t)
                    continue
                if month(t) == PRICE_INCREASE:
                    log(c, t, "expansion", c.mrr * SMB_PRICE_INCREASE)
                elif rng.random() < seg.downsell_p:
                    log(c, t, "contraction", -c.mrr * seg.downsell_size)
            # Mid-term upsell (not in a start or renewal month)
            if c.start_t < t and c.renewal_t != t + 12 and rng.random() < seg.upsell_p * UPSELL_MULT[c.channel]:
                delta = c.mrr * seg.upsell_size * rng.uniform(0.5, 1.5)
                log(c, t, "expansion", delta)
                # Annual plans co-term the upsell: bill the added MRR for the months left in the term.
                bill += delta * ((c.renewal_t - t) if seg.annual_billing and c.renewal_t is not None else 1)
            if not seg.annual_billing:
                bill = c.mrr     # monthly plans are invoiced every month at the current MRR
            if bill > 0:
                inv = new_id("INV", 6)
                invoices.append({"invoice_id": inv, "customer_id": c.customer_id, "period": str(month(t)), "amount": round(bill, 2),
                                 "billing": "annual" if seg.annual_billing else "monthly"})
                post(t, "billing", inv, [("1100", bill, 0, None, c.segment), ("2200", 0, bill, None, c.segment)])
                if seg.annual_billing:      # net 30: most pays next month, some later
                    for k, share in ((1, 0.70), (2, 0.25), (3, 0.05)):
                        ar_due[t + k] += bill * share
                else:
                    ar_due[t] += bill       # card on file

        # ---- revenue recognition: one month of MRR for every customer in service
        rev_by_seg = defaultdict(float)
        for c in customers:
            if c.active and c.start_t <= t:
                rev_by_seg[c.segment] += c.mrr
        for s, amt in rev_by_seg.items():
            post(t, "revenue", f"Revenue recognition {s}", [("2200", amt, 0, None, s), ("4000", 0, amt, None, s)])
        revenue = sum(rev_by_seg.values())
        rev_hist.append(revenue)

        # ---- payroll
        by_dept = defaultdict(float)
        for e in employees:
            if e.active(t):
                by_dept[e.department] += e.salary / 12
        for dept, sal in by_dept.items():
            acct = "5100" if dept == "Support" else "6000"
            post(t, "payroll", f"Payroll {dept}", [(acct, sal, 0, dept, None), ("6010", sal * PAYROLL_LOAD, 0, dept, None),
                                                    ("1000", 0, sal * (1 + PAYROLL_LOAD), None, None)])

        # ---- vendor spend (paid the following month)
        heads = defaultdict(int)
        for e in employees:
            if e.active(t):
                heads[e.department] += 1
        aes_active = sum(1 for r in reps if r.hire_t <= t and (r.term_t is None or t < r.term_t))
        trailing = np.mean(rev_hist[-3:])
        mkt_mult = {1: 0.70, 2: 1.20}.get(month(t).quarter, 1.0) if y == 2026 else 1.0
        vendor = [("5000", revenue * HOSTING_PCT + HOSTING_FIXED, "R&D", "Hosting")]
        for ch, share in MARKETING_SPLIT.items():
            vendor.append(("6200", trailing * MARKETING_PROGRAMS * share * mkt_mult, "Marketing", f"Programs {ch}"))
        for dept, n in heads.items():
            vendor.append(("6300", n * SOFTWARE_PER_HEAD, dept, "Software"))
        vendor.append(("6400", sum(heads.values()) * RENT_PER_HEAD, "G&A", "Rent"))
        vendor.append(("6500", PROF_FEES + (AUDIT_FEE if month(t).month == 3 else 0), "G&A", "Professional fees"))
        vendor.append(("6600", aes_active * TRAVEL_PER_AE, "Sales", "Travel"))
        for acct, amt, dept, memo in vendor:
            post(t, "vendor", memo, [(acct, amt, 0, dept, None), ("2000", 0, amt, None, None)])
            ap_due[t + 1] += amt

        # ---- cash: collections, vendor payments, commission payouts, funding
        if ar_due[t]:
            post(t, "collections", "Customer collections", [("1000", ar_due[t], 0, None, None), ("1100", 0, ar_due[t], None, None)])
        if ap_due[t]:
            post(t, "ap_payments", "Vendor payments", [("2000", ap_due[t], 0, None, None), ("1000", 0, ap_due[t], None, None)])
        if comm_due[t]:
            post(t, "commission_payout", "Commission payout", [("2100", comm_due[t], 0, None, None), ("1000", 0, comm_due[t], None, None)])
        if month(t) in FUNDING:
            post(t, "financing", "Series B", [("1000", FUNDING[month(t)], 0, None, None), ("3000", 0, FUNDING[month(t)], None, None)])

    # ---- open pipeline at the end of October 2026, expected to close in November and December
    for r in reps:
        if r.term_t is not None or r.hire_t > N_ACT - 1:
            continue
        seg = SEGMENTS[r.segment]
        for k in (1, 2):
            t = N_ACT - 1 + k
            ramp = RAMP[t - r.hire_t] if t - r.hire_t < len(RAMP) else 1.0
            expected = seg.quota / 12 * ramp * SEASON[month(t).month - 1]
            for _ in range(rng.poisson(3.0 * expected / seg.acv_mean)):
                close = month(t).to_timestamp() + pd.Timedelta(days=int(rng.integers(0, month(t).days_in_month)))
                opps.append({"opportunity_id": new_id("OPP", 6), "rep_id": r.rep_id, "segment": r.segment, "channel": pick_channel(seg),
                             "created_date": (close - pd.Timedelta(days=int(rng.gamma(4, seg.cycle_days / 4)))).date(),
                             "close_date": close.date(), "stage": "Open", "arr": deal_acv(seg), "customer_id": None})
    return plan_rows


def log(c: Customer, t: int, kind: str, delta: float):
    c.mrr += delta
    events.append({"customer_id": c.customer_id, "period": str(month(t)), "event_type": kind, "mrr_change": round(delta, 2)})


def churn(c: Customer, t: int):
    events.append({"customer_id": c.customer_id, "period": str(month(t)), "event_type": "churn", "mrr_change": round(-c.mrr, 2)})
    c.mrr, c.active, c.churn_t = 0.0, False, t


# ------------------------------------------------------------------ FY2026 budget (built in December 2025)
def build_budget() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    """A driver-based budget, as FP&A would have built it before the year started: the AE hiring plan on its
    planned dates, ramped quota at the budget attainment rate, FY2025 retention rates, headcount from the
    planning ratios, and the same cost drivers the company runs on. Nothing from 2026 leaks in."""
    t0 = BUDGET_T0
    ev = pd.DataFrame(events)
    ev["t"] = ev["period"].map(lambda p: (pd.Period(p, "M") - START).n)
    seg_of = {c.customer_id: c.segment for c in customers}
    ev["segment"] = ev["customer_id"].map(seg_of)
    mrr_hist = ev[ev["t"] < t0].groupby(["segment", "t"])["mrr_change"].sum().groupby(level=0).cumsum()

    rates = {}
    for s in SEGMENTS:
        opening = mrr_hist[s]
        fy = ev[(ev["segment"] == s) & (ev["t"].between(t0 - 12, t0 - 1))]
        avg_open = np.mean([opening.get(t - 1, 0) for t in range(t0 - 12, t0)])
        lost = -fy[fy["event_type"].isin(["churn", "contraction"])]["mrr_change"].sum() / 12 / avg_open
        exp = fy[fy["event_type"] == "expansion"]["mrr_change"].sum() / 12 / avg_open
        rates[s] = (lost, exp)

    # AE roster for 2026: everyone employed at the end of 2025, plus planned hires on their planned dates.
    roster = [(r.segment, r.hire_t) for r in reps if r.hire_t <= t0 - 1 and (r.term_t is None or r.term_t >= t0)]
    roster += [(s, (pd.Period(m, "M") - START).n) for s, m in AE_PLAN if pd.Period(m, "M").year == BUDGET_YEAR]

    def ramp(hire_t, t):
        k = t - hire_t
        return 0.0 if k < 0 else (RAMP[k] if k < len(RAMP) else 1.0)

    mrr = {s: mrr_hist[s].iloc[-1] for s in SEGMENTS}
    # Bookings closed in December 2025 start in January 2026 (known when the budget is set).
    dec = pd.DataFrame(opps)
    dec = dec[(dec["stage"] == "Closed Won") & (pd.to_datetime(dec["close_date"]).dt.to_period("M") == month(t0 - 1))]
    new_prev = {s: dec.loc[dec["segment"] == s, "arr"].sum() / 12 for s in SEGMENTS}
    metrics, pnl, heads = [], [], []
    emp = [(e.role, e.salary * (1 + MERIT_RAISE)) for e in employees if e.active(t0 - 1)]   # January merit raise
    rev_hist = []
    for t in range(t0 - 3, t0):
        rev_hist.append(sum(mrr_hist[s].get(t, 0) for s in SEGMENTS))
    for t in range(t0, t0 + 12):
        m = month(t)
        aes = [(s, h) for s, h in roster if h <= t]
        new_arr = {s: sum(SEGMENTS[s].quota / 12 * ramp(h, t) for ss, h in aes if ss == s) * SEASON[m.month - 1] * BUDGET_ATTAINMENT for s in SEGMENTS}
        for s in SEGMENTS:
            lost, exp = rates[s]
            start_mrr = mrr[s]
            mrr[s] = start_mrr + new_prev[s] - start_mrr * lost + start_mrr * exp
            metrics.append({"period": str(m), "segment": s, "new_arr": new_arr[s],
                            "expansion_arr": start_mrr * exp * 12, "churn_contraction_arr": -start_mrr * lost * 12,
                            "ending_arr": mrr[s] * 12, "ae_count": sum(1 for ss, h in aes if ss == s),
                            "ramped_ae_capacity": sum(ramp(h, t) for ss, h in aes if ss == s)})
            new_prev[s] = new_arr[s] / 12
        revenue = sum(mrr.values())
        rev_hist.append(revenue)
        arr = revenue * 12 / 1e6
        # Headcount: AEs from the plan, everyone else at the planning ratios, filled on time.
        hc = defaultdict(int)
        sal = defaultdict(float)
        for role, s in emp:
            if not role.startswith("AE"):
                hc[role] += 1
                sal[role] += s
        for s, h in aes:
            role = AE_ROLE[s]
            hc[role] += 1
            sal[role] += SEGMENTS[s].ae_salary * (1 + MERIT_RAISE) ** (BUDGET_YEAR - 2022)
        big = sum(1 for s, h in aes if s != "SMB")
        targets = {role: round(b + arr / per) for role, (b, per) in HC_TARGET.items()}
        targets.update({"SDR": math.ceil(0.5 * big), "Sales Manager": math.ceil(len(aes) / 7), "Sales Ops": 1 + len(aes) // 15})
        for role, n in targets.items():
            if n > hc[role]:
                avg = sal[role] / hc[role] if hc[role] else ROLE_DEPT_SALARY[role][1] * (1 + MERIT_RAISE) ** (BUDGET_YEAR - 2022)
                sal[role] += avg * (n - hc[role])
                hc[role] = n
        dept_sal, dept_hc = defaultdict(float), defaultdict(int)
        for role, n in hc.items():
            d = ROLE_DEPT_SALARY[role][0]
            dept_sal[d] += sal[role] / 12
            dept_hc[d] += n
        comm = sum(new_arr[s] * SEGMENTS[s].commission_rate for s in SEGMENTS)
        partner = sum(new_arr[s] * SEGMENTS[s].channel_mix[2] * PARTNER_FEE for s in SEGMENTS)
        rows = [("4000", None, revenue), ("5000", "R&D", revenue * HOSTING_PCT + HOSTING_FIXED)]
        for d, s in dept_sal.items():
            rows.append(("5100" if d == "Support" else "6000", d, s))
            rows.append(("6010", d, s * PAYROLL_LOAD))
            rows.append(("6300", d, dept_hc[d] * SOFTWARE_PER_HEAD))
        rows += [("6100", "Sales", comm), ("6210", "Sales", partner),
                 ("6200", "Marketing", np.mean(rev_hist[-3:]) * MARKETING_PROGRAMS),
                 ("6400", "G&A", sum(dept_hc.values()) * RENT_PER_HEAD),
                 ("6500", "G&A", PROF_FEES + (AUDIT_FEE if m.month == 3 else 0)),
                 ("6600", "Sales", len(aes) * TRAVEL_PER_AE)]
        for acct, dept, amt in rows:
            pnl.append({"period": str(m), "account_id": acct, "department": dept, "amount": round(amt, 2)})
        for d, n in dept_hc.items():
            heads.append({"period": str(m), "department": d, "headcount": n})
    return pd.DataFrame(pnl), pd.DataFrame(metrics), pd.DataFrame(heads)


# ------------------------------------------------------------------ write
ACCOUNTS = [
    ("1000", "Cash", "Asset", "Balance sheet"), ("1100", "Accounts receivable", "Asset", "Balance sheet"),
    ("2000", "Accounts payable", "Liability", "Balance sheet"), ("2100", "Accrued commissions", "Liability", "Balance sheet"),
    ("2200", "Deferred revenue", "Liability", "Balance sheet"), ("3000", "Paid-in capital", "Equity", "Balance sheet"),
    ("4000", "Subscription revenue", "Revenue", "Revenue"),
    ("5000", "Hosting", "Expense", "Cost of revenue"), ("5100", "Support payroll", "Expense", "Cost of revenue"),
    ("6000", "Salaries and wages", "Expense", "Operating expenses"), ("6010", "Payroll taxes and benefits", "Expense", "Operating expenses"),
    ("6100", "Sales commissions", "Expense", "Operating expenses"), ("6200", "Marketing programs", "Expense", "Operating expenses"),
    ("6210", "Partner referral fees", "Expense", "Operating expenses"), ("6300", "Software and tools", "Expense", "Operating expenses"),
    ("6400", "Rent and facilities", "Expense", "Operating expenses"), ("6500", "Professional fees", "Expense", "Operating expenses"),
    ("6600", "Travel", "Expense", "Operating expenses"),
]


def main():
    seed()
    plan_rows = simulate()
    budget_pnl, budget_metrics, budget_headcount = build_budget()
    RAW.mkdir(parents=True, exist_ok=True)

    def save(name, df):
        df.to_csv(RAW / f"{name}.csv", index=False)
        print(f"  {name:<22} {len(df):>7,} rows")

    print("Writing data/raw:")
    save("accounts", pd.DataFrame(ACCOUNTS, columns=["account_id", "account_name", "account_type", "statement_section"]))
    save("customers", pd.DataFrame([{"customer_id": c.customer_id, "customer_name": c.name, "segment": c.segment, "channel": c.channel,
                                     "rep_id": c.rep_id, "acquired_period": c.acquired,
                                     "start_period": str(month(c.start_t)) if c.signed_t >= 0 else None,
                                     "billing": "annual" if SEGMENTS[c.segment].annual_billing else "monthly"} for c in customers]))
    save("subscription_events", pd.DataFrame(events))
    save("invoices", pd.DataFrame(invoices))
    save("opportunities", pd.DataFrame(opps).sort_values("close_date"))
    save("sales_reps", pd.DataFrame([{"rep_id": r.rep_id, "segment": r.segment, "hire_period": str(month(r.hire_t)),
                                      "termination_period": str(month(r.term_t)) if r.term_t is not None else None,
                                      "planned_hire_period": str(month(r.planned_t)) if r.planned_t is not None else None,
                                      "annual_quota": SEGMENTS[r.segment].quota} for r in reps]))
    save("employees", pd.DataFrame([{"employee_id": e.employee_id, "role": e.role, "department": e.department,
                                     "hire_period": str(month(e.hire_t)), "termination_period": str(month(e.term_t)) if e.term_t is not None else None,
                                     "current_salary": e.salary, "rep_id": e.rep_id} for e in employees]))
    save("gl_journal", pd.DataFrame(gl))
    save("budget_pnl", budget_pnl)
    save("budget_metrics", budget_metrics)
    save("budget_headcount", budget_headcount)
    save("ae_hiring_plan", pd.DataFrame(plan_rows))
    save("commission_plan", pd.DataFrame([{"segment": s.name, "commission_rate": s.commission_rate, "accelerator": ACCELERATOR,
                                           "annual_quota": s.quota} for s in SEGMENTS.values()]))


if __name__ == "__main__":
    main()
