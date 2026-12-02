"""Project-finance engine for the solar + storage site planner.

``run_finance(project, case)`` is a pure-Python annual model that mirrors, line for line,
the live-formula Excel workbook built by ``core.excel_model.build_workbook``. Keep the two
in sync: every quantity below has a named row in the workbook.

Conventions
-----------
* All money in nominal currency units (label: ``currency``); operating year 1 = ``cod_year``.
* Percent inputs in ``finance_inputs`` are stored as percent numbers (``4.0`` == 4%), as in
  ``core.schema.DEFAULT_FINANCE``; they are divided by 100 here.
* Time 0 = COD. Construction costs (incl. capitalized interest) are refinanced at COD by
  term debt + ITC transfer proceeds + tax equity + sponsor equity. The sponsor's equity is
  a single outflow at t=0.
* Debt service, tax and cash flows are annual, in arrears.

Model summary
-------------
Capex      PV $/Wdc (+tracker adder) + BESS $/kWh + interconnection (fixed + gen-tie per mile)
           + development % and contingency % of hard costs + land purchase.
Construction  S-curve monthly draws F(m) = (1 - cos(pi m / N)) / 2; the construction loan
           funds ``construction_loan_pct`` of each draw; interest on the prior-month balance
           is capitalized (IDC). Fee = fee % x commitment (loan % x capex).
Energy     selected-case year-1 MWh x (1 - degradation)^(t-1).
Revenue    PV: PPA (escalated) during term then merchant (curve overrides); RECs only in
           merchant years (PPA bundled). BESS: toll during toll term then arbitrage.
Opex       PV O&M, BESS O&M, augmentation, land lease (0 if land bought), property tax.
Debt       Sculpted on P50 and P99 CFADS (= EBITDA, excludes tax credits) / target DSCR over
           the tenor; capacity = NPV(rate, DS); term debt = min(P50, P99, max gearing x project
           cost before term-debt fee, funding need = that cost - ITC transfer proceeds).
Incentives ``incentive_regime`` "US IRA" or "None".
           ITC: (itc_pct + 10 pts per adder) x eligible % x basis. Basis = capex ex land when PV
           takes the ITC; when PV takes the PTC only the BESS-allocated capex (BESS hard cost x
           (1 + dev% + contingency%)) is ITC basis. Depreciable basis is reduced by 50% of ITC.
           PTC (PV only): energy x ptc_rate x (1+esc)^(t-1) x (1 + 0.10 per adder) for
           ``ptc_term_yrs``.
Tax structure ("Transfer" | "Self-use" | "Tax equity partnership flip")
           Transfer: ITC sold at COD at ``itc_transfer_price`` (source of funds); PTC sold each
           year at ``ptc_transfer_price`` (cash to sponsor equity). Sponsor pays tax on
           taxable income (losses usable).
           Self-use: ITC (year 1) and PTC (annual) reduce sponsor tax (negative = benefit).
           Tax equity flip: pre-flip (t <= flip year) TE takes ``te_pre_flip_alloc_pct`` of
           taxable income/loss and credits and ``te_pre_flip_cash_pct`` of CFADS;
           post-flip ``te_post_flip_pct`` of both. TE stream_t = alloc_tax x (credits
           - tax_rate x taxable income) + alloc_cash x CFADS. ITC is a year-1 credit.
           TE investment at COD = MAX(0, MIN(NPV(te_target_irr, stream), te_max_pct_of_cost x
           total project cost, remaining funding need)) -> TE IRR = target unless a cap binds;
           no circularity. Sponsor takes the remaining shares; sponsor equity >= 0.
           Debt with TE is back-leverage behind TE: TE cash share is taken from CFADS first
           and debt is sized / serviced (and DSCR measured) on (1 - TE cash share) x CFADS.
Warnings   summary["warnings"]: thin sponsor equity (< equity_warning_pct of cost), sponsor
           IRR undefined or > 30%, TE capped, min DSCR < 1.0x.
Depreciation  "5-yr MACRS" (optional bonus) or "Straight-line (years)".
Returns    Sponsor equity CF: t0 = -sponsor equity; t = CFADS - TE cash - DS
           + PTC transfer proceeds - sponsor share of (tax - credits used).
           Unlevered pre-tax: t0 = -capex; t = EBITDA. Unlevered after-tax: t0 = -capex +
           ITC transfer proceeds; t = EBITDA - tax x (EBITDA - depreciation) + credit value
           (transfer: PTC proceeds; otherwise ITC face in year 1 + PTC face).
           LCOE (simple): (capex - ITC value + NPV(opex) - NPV(PTC value)) / NPV(energy).
"""
from __future__ import annotations

import copy
import math
from typing import Iterable, Sequence


import pandas as pd

try:  # schema lives next to this module
    from core.schema import DEFAULT_FINANCE
except ImportError:  # pragma: no cover - allows `python core/finance.py`
    from schema import DEFAULT_FINANCE  # type: ignore

CASES = ("P50", "P75", "P90", "P99")
MACRS_5YR = (0.20, 0.32, 0.192, 0.1152, 0.1152, 0.0576)
TRACKER = "Single-axis tracker"
MAX_LIFE_YRS = 50            # the Excel workbook carries 50 annual columns
MAX_CONSTRUCTION_MONTHS = 48  # the Excel workbook carries 48 monthly rows


# --------------------------------------------------------------------------------------
# Small numeric helpers (no numpy_financial dependency)
# --------------------------------------------------------------------------------------
def npv(rate: float, cashflows: Iterable[float]) -> float:
    """Excel-style NPV: first value is discounted one full period."""
    return sum(cf / (1.0 + rate) ** (i + 1) for i, cf in enumerate(cashflows))


def npv0(rate: float, cashflows: Sequence[float]) -> float:
    """NPV with the first cash flow at t=0 (undiscounted)."""
    return sum(cf / (1.0 + rate) ** i for i, cf in enumerate(cashflows))


IRR_GRID = (-0.99, -0.9, -0.75, -0.5, -0.3, -0.2, -0.1, -0.05, 0.0, 0.025, 0.05, 0.075, 0.1,
            0.15, 0.2, 0.3, 0.5, 1.0, 2.0, 5.0, 10.0)


def irr(cashflows: Sequence[float], guess: float = 0.1, tol: float = 1e-10,
        max_iter: int = 500) -> float | None:
    """IRR by bisection. Returns None when the cash flows never change sign or no root is
    bracketed in [-99%, 1000%]. With several roots (cash flows that change sign more than
    once), returns the one nearest ``guess``, like Excel's IRR started from its 10% guess."""
    cfs = list(cashflows)
    if not any(c > 0 for c in cfs) or not any(c < 0 for c in cfs):
        return None
    vals = [npv0(g, cfs) for g in IRR_GRID]
    brackets = [(a, b, fa) for (a, fa), (b, fb) in zip(zip(IRR_GRID, vals),
                                                         zip(IRR_GRID[1:], vals[1:]))
                if fa * fb <= 0]
    if not brackets:
        return None
    lo, hi, f_lo = min(brackets, key=lambda x: abs(0.5 * (x[0] + x[1]) - guess))
    for _ in range(max_iter):
        mid = 0.5 * (lo + hi)
        f_mid = npv0(mid, cfs)
        if abs(f_mid) < tol or (hi - lo) < tol:
            return mid
        if f_lo * f_mid < 0:
            hi = mid
        else:
            lo, f_lo = mid, f_mid
    return 0.5 * (lo + hi)


# --------------------------------------------------------------------------------------
# Input handling
# --------------------------------------------------------------------------------------
def finance_inputs(project: dict) -> dict:
    """DEFAULT_FINANCE overlaid with the project's ``finance_inputs``."""
    fi = dict(DEFAULT_FINANCE)
    fi.update({k: v for k, v in (project.get("finance_inputs") or {}).items()})
    return fi


def case_energy(project: dict, case: str) -> float:
    """Year-1 net AC MWh for a production case (P50/P75/P90/P99)."""
    case = case.upper()
    if case not in CASES:
        raise ValueError(f"case must be one of {CASES}, got {case!r}")
    prod = project.get("production", {})
    val = prod.get(f"{case.lower()}_mwh")
    if val is None:
        raise ValueError(f"production.{case.lower()}_mwh missing")
    return float(val)


def _storage(project: dict) -> tuple[bool, float, float]:
    st = project.get("storage") or {}
    enabled = bool(st.get("enabled"))
    mw = float(st.get("mw") or 0.0) if enabled else 0.0
    mwh = float(st.get("mwh") or 0.0) if enabled else 0.0
    return enabled and (mw > 0 or mwh > 0), mw, mwh


QTY_METHOD = "Quantity build-up"


def pv_build_up(project: dict) -> dict:
    """PV EPC line items ($) from layout quantities, or {} when $/Wdc pricing applies.

    Mirrors the Excel Capex sheet "PV EPC build-up" block."""
    fi = finance_inputs(project)
    d = project.get("design", {})
    q = d.get("quantities") or {}
    if fi.get("capex_method", QTY_METHOD) != QTY_METHOD or not (q.get("units") or 0) > 0:
        return {}
    w = float(d.get("mwdc", 0.0)) * 1e6
    rack = fi["racking_tracker_per_wdc"] if d.get("technology") == TRACKER else fi["racking_fixed_per_wdc"]
    return {
        "Modules": fi["module_price_per_wdc"] * w,
        "Racking / trackers (ex piles)": rack * w,
        "Piles": fi["pile_cost_each"] * float(q.get("piles") or 0),
        "Inverters / MV skids": fi["inverter_per_wac"] * float(q.get("power_blocks") or 0)
                                * float(q.get("inverter_mwac") or 0) * 1e6,
        "DC collection": fi["dc_cable_per_m"] * float(q.get("dc_cable_km") or 0) * 1000,
        "MV collection": fi["mv_cable_per_m"] * float(q.get("mv_cable_km") or 0) * 1000,
        "Roads": fi["road_per_km"] * float(q.get("road_km") or 0),
        "Fence": fi["fence_per_km"] * float(q.get("fence_km") or 0),
        "Install, civil, engineering, EPC margin": fi["pv_install_other_per_wdc"] * w,
    }


def capex_breakdown(project: dict) -> dict:
    """Capex line items in $ (construction costs before financing costs)."""
    fi = finance_inputs(project)
    design = project.get("design", {})
    mwdc = float(design.get("mwdc", 0.0))
    is_tracker = design.get("technology") == TRACKER
    _, _, mwh = _storage(project)
    dist = float((project.get("interconnection") or {}).get("distance_mi") or 0.0)

    bu = pv_build_up(project)
    if bu:
        pv_modules_bos, tracker = sum(bu.values()), 0.0
    else:
        pv_modules_bos = fi["pv_capex_per_wdc"] * mwdc * 1e6
        tracker = (fi["tracker_adder_per_wdc"] * mwdc * 1e6) if is_tracker else 0.0
    bess = fi["bess_capex_per_kwh"] * mwh * 1000.0
    ic_fixed = float(fi["interconnection_fixed"])
    gen_tie = fi["gen_tie_per_mile"] * dist
    hard = pv_modules_bos + tracker + bess + ic_fixed + gen_tie
    dev = fi["dev_cost_pct"] / 100.0 * hard
    cont = fi["contingency_pct"] / 100.0 * hard
    land = float(fi["land_purchase"])
    return {
        "pv_epc": pv_modules_bos,
        "tracker_adder": tracker,
        "bess": bess,
        "interconnection_fixed": ic_fixed,
        "gen_tie": gen_tie,
        "hard_costs": hard,
        "development": dev,
        "contingency": cont,
        "land_purchase": land,
        "total_capex": hard + dev + cont + land,
        # BESS share of capex incl. its pro-rata soft costs (ITC basis when PV takes the PTC)
        "bess_allocated": bess * (1 + fi["dev_cost_pct"] / 100.0 + fi["contingency_pct"] / 100.0),
    }


def construction_schedule(total_capex: float, months: int, loan_pct: float, rate: float,
                          equity_funding: str = "Upfront (pro-rata)",
                          bridge_amount: float = 0.0, bridge_rate: float = 0.0) -> pd.DataFrame:
    """Monthly S-curve draws, construction loan, optional ITC bridge, capitalized interest.

    ``loan_pct``, ``rate`` and ``bridge_rate`` are fractions (annual rates; monthly = /12).
    Equity commitment = (1 - loan_pct) x capex, drawn
      * "Upfront (pro-rata)": (1 - loan_pct) of each draw;
      * "Equity first": 100% of draws until the commitment is used up, then the loan;
      * "Back-ended (LC-backed)": none during construction (loan funds 100%; equity at COD).
    The bridge (if ``bridge_amount`` > 0) funds the equity share of draws first, up to
    ``bridge_amount``. Interest on both loans accrues on the prior-month balance only.
    """
    n = max(int(months), 1)
    commit = (1 - loan_pct) * total_capex
    rows, bal, bbal, cum_eq, cum_br = [], 0.0, 0.0, 0.0, 0.0
    for m in range(1, n + 1):
        cum = (1 - math.cos(math.pi * m / n)) / 2
        prev = (1 - math.cos(math.pi * (m - 1) / n)) / 2
        draw = total_capex * (cum - prev)
        if equity_funding == "Equity first":
            eq = min(draw, max(0.0, commit - cum_eq))
        elif equity_funding == "Back-ended (LC-backed)":
            eq = 0.0
        else:
            eq = (1 - loan_pct) * draw
        br = min(eq, max(0.0, bridge_amount - cum_br))
        loan_draw = draw - eq
        interest = bal * rate / 12.0
        b_int = bbal * bridge_rate / 12.0
        opening = bal
        bal = bal + loan_draw + interest
        bbal = bbal + br + b_int
        cum_eq += eq
        cum_br += br
        rows.append({"month": m, "cum_pct": cum, "draw": draw, "equity_share": eq,
                     "bridge_draw": br, "equity_draw": eq - br, "loan_draw": loan_draw,
                     "opening_balance": opening, "interest": interest,
                     "closing_balance": bal, "bridge_interest": b_int, "bridge_closing": bbal})
    return pd.DataFrame(rows)


DS_PROJECT = "Project-level term loan"
DS_HOLDCO = "HoldCo back-leverage"
DS_BOTH = "Both (OpCo senior + HoldCo back-leverage)"
DEBT_STRUCTURES = (DS_PROJECT, DS_HOLDCO, DS_BOTH)
TAKEOUT_REFI = "Refinanced at COD"
TAKEOUT_CONVERSION = "Term conversion"
EQ_PRORATA = "Upfront (pro-rata)"
EQ_FIRST = "Equity first"
EQ_BACKENDED = "Back-ended (LC-backed)"
EQUITY_FUNDING = (EQ_PRORATA, EQ_FIRST, EQ_BACKENDED)


TS_TRANSFER = "Transfer"
TS_SELF = "Self-use"
TS_TE = "Tax equity partnership flip"
TAX_STRUCTURES = (TS_TRANSFER, TS_TE, TS_SELF)
FLIP_YIELD = "Target IRR (yield-based)"
FLIP_FIXED = "Fixed year"
FLIP_MODES = (FLIP_YIELD, FLIP_FIXED)
FLIP_TOL = 1e-4            # flip once the TE IRR is within 0.01% of target (Excel IRR precision)
PV_PIS_DEADLINE = 2027     # OBBBA: solar must begin construction by 7/4/2026 or be in service by end-2027
DEP_MACRS = "5-yr MACRS"
DEP_SL = "Straight-line (years)"


def tax_structure(project: dict) -> str:
    """Resolve the tax-credit monetization structure.

    ``tax_structure`` wins, except that the legacy ``itc_monetization == "Self-use"``
    still selects Self-use while ``tax_structure`` is left at its default "Transfer".
    """
    raw = project.get("finance_inputs") or {}
    ts = raw.get("tax_structure") or TS_TRANSFER
    legacy_self = str(raw.get("itc_monetization", "")).lower().startswith("self")
    if ts == TS_TRANSFER and legacy_self:
        ts = TS_SELF   # backward compat: older UIs only set itc_monetization
    if ts not in TAX_STRUCTURES:
        raise ValueError(f"tax_structure must be one of {TAX_STRUCTURES}, got {ts!r}")
    return ts


def te_flip_year(fi: dict, pv_ptc: bool) -> int:
    """Target flip year (last pre-flip year); blank/None = the PTC term for PV PTC projects
    (10), else 6 (ITC: five-year recapture period plus one)."""
    v = fi.get("te_flip_year")
    if v is None or v == "":
        return int(fi["ptc_term_yrs"]) if pv_ptc else 6
    return int(v)


# --------------------------------------------------------------------------------------
# Main model
# --------------------------------------------------------------------------------------
def _amortize(amount: float, ds_sched: Sequence[float], rate: float):
    """Interest / principal / closing balance for a sculpted debt-service schedule."""
    bal, it, pr, cl = amount, [], [], []
    for d in ds_sched:
        i = bal * rate
        it.append(i)
        pr.append(d - i)
        bal = bal - (d - i)
        cl.append(bal)
    return it, pr, cl


def _min_key(caps: dict) -> tuple[float, str]:
    """Smallest cap and its label (first label wins ties, like the Excel IF chain)."""
    key = min(caps, key=caps.get)
    return caps[key], key


TE_SIZING_PASSES = 2        # fixed-point passes, then an Aitken step (exact within a regime)


def _ca_step(ca: float, bal: float, raw: float, dist: float, itc_adj: float, room: float):
    """One year of the TE 704(b) capital account.

    room = DRO + TE share of partnership minimum gain (how far the account may go negative).
    Income first charges back earlier reallocations (allocated to the sponsor up to ``bal``).
    The TE's allocation is then floored so the account never ends below -room: losses beyond
    it go to the sponsor, and if cash / ITC adjustments alone would breach it, income is
    allocated to the TE (qualified income offset). Both shifts add to ``bal``.
    Returns (ca_close, bal_close, allocated income, reallocation, chargeback).
    """
    cb = min(raw, bal) if raw > 0 else 0.0
    base = raw - cb
    inc = max(base, -(ca - dist - itc_adj + room))
    realloc = inc - base
    return ca - dist - itc_adj + inc, bal - cb + realloc, inc, realloc, cb


def _tax_equity(df: pd.DataFrame, fi: dict, is_te: bool, pv_ptc: bool, tax_rate: float,
                cap_pct: float, cap_need: float, dep_basis: float, land: float) -> dict:
    """Partnership flip: sizing, yield-based flip, 704(b) capital accounts with DRO and
    minimum-gain limits, loss reallocation / chargeback and optional buyout. Adds ``te_*``
    columns to df.

    Capital account  CA_t = CA_t-1 - cash distributed - 50% x allocated ITC + allocated income.
                     Allocated losses may take CA down to -(DRO + TE share of minimum gain),
                     DRO = te_dro_pct x investment, minimum gain = MAX(0, OpCo debt balance -
                     book value of the assets), TE share = its pre-flip tax allocation. Losses
                     beyond that go to the sponsor (income goes to the TE if distributions alone
                     breach it: QIO) and are charged back first out of later income.
    Sizing           pass 0: NPV(target, pre-flip allocations of credits - tax on income + cash
                     share of CAD, through the target flip year), capped. Passes 1..3 re-run the
                     same stream with the capital-account limits at the previous pass's
                     investment (converges; the yield-based flip absorbs any residual).
    Flip             yield-based: pre_t = 1 until the TE's cumulative IRR reaches the target on
                     or after the target flip year (fixed mode: t <= flip year).
    TE cash flow     -tax rate x allocated income + allocated credits + cash + buyout.
    Buyout           optional: the sponsor buys the TE's post-flip interest in the first
                     post-flip year at NPV(target) of the TE's post-flip share of
                     (credits - tax + CAD); post-flip allocations are then zero.
    """
    pct = lambda k: float(fi[k]) / 100.0  # noqa: E731
    n = len(df)
    tgt = pct("te_target_irr_pct")
    flip_tgt = te_flip_year(fi, pv_ptc)
    mode = fi.get("te_flip_mode") or FLIP_YIELD
    if mode not in FLIP_MODES:
        raise ValueError(f"te_flip_mode must be one of {FLIP_MODES}, got {mode!r}")
    buyout_on = bool(fi.get("te_buyout")) and is_te
    dro_pct = pct("te_dro_pct")
    pre_a, pre_c, post = (pct("te_pre_flip_alloc_pct"), pct("te_pre_flip_cash_pct"),
                          pct("te_post_flip_pct"))
    on = 1.0 if is_te else 0.0
    ti = df["taxable_income"].tolist()
    tax_pre = df["tax_before_credits"].tolist()
    itc = df["itc_face"].tolist()
    cred = (df["itc_face"] + df["ptc"]).tolist()
    cad = df["cad"].tolist()
    t_arr = df["op_year"].tolist()
    book = (dep_basis + land - df["depreciation"].cumsum()).tolist()
    mg = [max(0.0, d - b) for d, b in zip(df["debt_balance"].tolist(), book)]
    df["book_value"] = book
    df["minimum_gain"] = mg

    # ---- sizing ----
    flag = [on * float(t <= flip_tgt) for t in t_arr]
    caps = {"Max % of project cost": cap_pct, "Remaining funding need": cap_need}

    def _size(npv_val):
        val, key = _min_key({"Target-IRR NPV": npv_val, **caps})
        return (max(0.0, val) if is_te else 0.0), key

    sizing = [flag[i] * (pre_a * (-tax_pre[i] + cred[i]) + pre_c * cad[i]) for i in range(n)]
    te_npv = npv(tgt, sizing) if is_te else 0.0
    inv, key = _size(te_npv)
    mg_room = [on * pre_a * m for m in mg]      # TE share of minimum gain (pre-flip share)

    def _pass(x):
        ca, bal, stream = x, 0.0, []
        for i in range(n):
            dist, itc_adj, raw = (flag[i] * pre_c * cad[i], flag[i] * 0.5 * pre_a * itc[i],
                                  flag[i] * pre_a * ti[i])
            if flag[i]:
                ca, bal, inc, _, _ = _ca_step(ca, bal, raw, dist, itc_adj, dro_pct * x + mg_room[i])
            else:
                inc = 0.0
            stream.append(-tax_rate * inc + flag[i] * pre_a * cred[i] + dist)
        return stream
    passes = [inv]
    for _ in range(TE_SIZING_PASSES):
        sizing = _pass(inv)
        te_npv = npv(tgt, sizing) if is_te else 0.0
        inv, key = _size(te_npv)
        passes.append(inv)
    # Aitken step: NPV is linear in the investment while the same years are DRO-limited,
    # so x* = x1 + (x2 - x1) / (1 - slope) with slope = (x2 - x1) / (x1 - x0).
    x0, x1, x2 = passes
    d1, d2 = x1 - x0, x2 - x1
    if is_te and abs(d1) > 1e-6 and abs(1 - d2 / d1) > 1e-9:
        inv = max(0.0, min(x2, x1 + d2 / (1 - d2 / d1)))
        if key != "Target-IRR NPV":
            inv = x2
        passes.append(inv)
    binding = (key if inv > 0 else "None") if is_te else "n/a"
    dro = dro_pct * inv

    # ---- operations: flip, capital account, buyout ----
    asif = [on * post * (-tax_pre[i] + cred[i] + cad[i]) for i in range(n)]
    cols = {k: [] for k in ("te_pre_flip", "te_tax_alloc", "te_cash_alloc", "te_cash",
                            "te_itc_adjustment", "te_income_raw", "te_income",
                            "te_loss_reallocated", "te_chargeback", "te_realloc_balance",
                            "te_capital_account", "te_dro_used", "te_buyout", "te_tax_benefit",
                            "te_credits", "te_cf", "te_cum_irr")}
    ca, bal, prev_pre, prev_irr = inv, 0.0, 1, -1.0
    cfs = [-inv]
    for i in range(n):
        t = t_arr[i]
        if mode == FLIP_YIELD:
            pre = int(prev_pre == 1 and not (t - 1 >= flip_tgt and prev_irr >= tgt - FLIP_TOL))
        else:
            pre = int(t <= flip_tgt)
        post_share = 0.0 if buyout_on else post
        a_tax = on * (pre_a if pre else post_share)
        a_cash = on * (pre_c if pre else post_share)
        dist = a_cash * cad[i]
        itc_adj = 0.5 * a_tax * itc[i]
        raw = a_tax * ti[i]
        if buyout_on and not pre:            # TE has exited: no further allocations
            inc = realloc = cb = 0.0
        else:
            ca, bal, inc, realloc, cb = _ca_step(ca, bal, raw, dist, itc_adj, dro + mg_room[i])
        buy = (npv(tgt, asif[i:]) * (1 + tgt)
               if (buyout_on and prev_pre == 1 and pre == 0) else 0.0)
        benefit = -tax_rate * inc
        credits = a_tax * cred[i]
        cf = benefit + credits + dist + buy
        cfs.append(cf)
        r = irr(cfs) if is_te else None
        r = -1.0 if r is None else r
        for k, v in (("te_pre_flip", pre), ("te_tax_alloc", a_tax), ("te_cash_alloc", a_cash),
                     ("te_cash", dist), ("te_itc_adjustment", itc_adj), ("te_income_raw", raw),
                     ("te_income", inc), ("te_loss_reallocated", realloc),
                     ("te_chargeback", cb), ("te_realloc_balance", bal),
                     ("te_capital_account", ca),
                     ("te_dro_used", max(0.0, -ca - mg_room[i])),
                     ("te_buyout", buy), ("te_tax_benefit", benefit), ("te_credits", credits),
                     ("te_cf", cf), ("te_cum_irr", r)):
            cols[k].append(v)
        prev_pre, prev_irr = pre, r
    for k, v in cols.items():
        df[k] = v
    df["te_sizing_stream"] = sizing
    df["te_asif_post"] = asif

    pre_s = df["te_pre_flip"]
    flipped = is_te and n > 0 and int(pre_s.iloc[-1]) == 0
    flip_year = int(pre_s.sum()) if flipped else None
    flip_irr = (float(df["te_cum_irr"].iloc[flip_year - 1]) if flip_year
                else (irr(cfs) if is_te else None))
    pre_mask = pre_s == 1
    return {
        "investment": inv, "binding": binding, "npv": te_npv, "cap_pct": cap_pct,
        "sizing_passes": passes,
        "mode": mode, "flip_target": flip_tgt, "flip_year": flip_year, "flip_irr": flip_irr,
        "dro_limit": dro,
        "dro_peak": float(df.loc[pre_mask, "te_dro_used"].max()) if pre_mask.any() else 0.0,
        "deficit_peak": (float((-df.loc[pre_mask, "te_capital_account"]).clip(lower=0).max())
                         if pre_mask.any() else 0.0),
        "dro_years": int(((df["te_loss_reallocated"] > 1e-6) & pre_mask).sum()),
        "loss_realloc": float(df.loc[pre_mask, "te_loss_reallocated"].sum()),
        "buyout_price": float(df["te_buyout"].sum()),
        "post_flip_qio": float(df.loc[~pre_mask, "te_loss_reallocated"].sum()) if is_te else 0.0,
        "pre_flip_cash": float(df.loc[pre_mask, "te_cash"].sum()) if is_te else 0.0,
        "pre_flip_tax": float((df.loc[pre_mask, "te_tax_benefit"]
                               + df.loc[pre_mask, "te_credits"]).sum()) if is_te else 0.0,
    }


def _sponsor_capital_account(df: pd.DataFrame, opening: float) -> list:
    """Memo 704(b) capital account of the sponsor (Class B) member."""
    out, ca = [], opening
    for _, r in df.iterrows():
        ca = (ca - (r["cad"] - r["te_cash"]) - 0.5 * (1 - r["te_tax_alloc"]) * r["itc_face"]
              + (r["taxable_income"] - r["te_income"]))
        out.append(ca)
    return out


def run_finance(project: dict, case: str = "P50") -> dict:
    """Run the annual project-finance model.

    Parameters
    ----------
    project : dict shaped like ``core.schema.sample_project()``.
    case : production case driving operating energy: "P50", "P75", "P90" or "P99".
        Debt sizing always uses P50 and P99 (the lender cases) regardless of ``case``;
        DSCR / tax / credits / returns are reported on the selected case.

    Returns
    -------
    {"annual": DataFrame (one row per operating year), "summary": dict,
     "construction": DataFrame (monthly)}
    """
    fi = finance_inputs(project)
    raw = project.get("finance_inputs") or {}
    pct = lambda k: float(fi[k]) / 100.0  # noqa: E731

    life = int(fi["project_life_yrs"])
    if not 1 <= life <= MAX_LIFE_YRS:
        raise ValueError(f"project_life_yrs must be 1..{MAX_LIFE_YRS}")
    months = int(fi["construction_months"])
    if not 1 <= months <= MAX_CONSTRUCTION_MONTHS:
        raise ValueError(f"construction_months must be 1..{MAX_CONSTRUCTION_MONTHS}")
    ts = tax_structure(project)
    is_te = ts == TS_TE
    is_transfer = ts == TS_TRANSFER
    dstruct = fi.get("debt_structure") or DS_PROJECT
    if dstruct not in DEBT_STRUCTURES:
        raise ValueError(f"debt_structure must be one of {DEBT_STRUCTURES}, got {dstruct!r}")
    opco_on = dstruct in (DS_PROJECT, DS_BOTH)
    bl_on = dstruct in (DS_HOLDCO, DS_BOTH)
    conversion = fi.get("construction_takeout") == TAKEOUT_CONVERSION
    eq_mode = fi.get("equity_funding") or EQ_PRORATA
    if eq_mode not in EQUITY_FUNDING:
        raise ValueError(f"equity_funding must be one of {EQUITY_FUNDING}, got {eq_mode!r}")
    back_ended = eq_mode == EQ_BACKENDED
    dscr_c = float(raw.get("dscr_contracted", fi["dscr_target_p50"]))
    dscr_m = float(fi["dscr_merchant"])
    haircut = pct("merchant_haircut_pct")

    design = project.get("design", {})
    mwdc = float(design.get("mwdc", 0.0))
    st_on, bess_mw, bess_mwh = _storage(project)
    gross_acres = float((project.get("site") or {}).get("gross_acres") or 0.0)
    ppa_mode = fi["revenue_mode"] == "PPA then merchant"
    ppa_term = int(fi["ppa_term_yrs"])
    tenor_cap = min(life, ppa_term) if (bool(fi.get("tenor_within_ppa")) and ppa_mode) else life
    tenor = min(int(fi["debt_tenor_yrs"]), tenor_cap)
    bl_tenor = min(int(fi["bl_tenor_yrs"]), tenor_cap)

    # ---------------- Capex & incentives ----------------
    cb = capex_breakdown(project)
    capex = cb["total_capex"]
    ira = fi.get("incentive_regime", "US IRA") == "US IRA"
    # OBBBA (2025): wind/solar credits need construction begun by 7/4/2026 or placed in service
    # by 12/31/2027. COD year = first full operating year, so in service by Dec 31 of the prior year.
    pv_ok = ira and (bool(fi.get("solar_construction_started", True))
                     or int(fi["cod_year"]) - 1 <= PV_PIS_DEADLINE)
    pv_ptc = pv_ok and fi.get("pv_credit_type", "ITC") == "PTC"
    n_adders = int(bool(fi["itc_energy_community"])) + int(bool(fi["itc_domestic_content"]))
    itc_rate = pct("itc_pct") + 0.10 * n_adders
    ptc_mult = 1.0 + 0.10 * n_adders
    itc_basis = pct("itc_eligible_pct") * (
        cb["bess_allocated"] if (pv_ptc or not pv_ok) else capex - cb["land_purchase"])
    itc_amount = itc_rate * itc_basis if ira else 0.0
    itc_proceeds = itc_amount * float(fi["itc_transfer_price"]) if is_transfer else 0.0
    if not ira:
        credit_type = "None"
    elif not pv_ok:
        credit_type = "ITC (BESS only)" if st_on else "None"
    elif pv_ptc:
        credit_type = "PTC + ITC (BESS)" if st_on else "PTC"
    else:
        credit_type = "ITC"

    # ---------------- Construction ----------------
    loan_pct = pct("construction_loan_pct")
    bridge_amt = (itc_amount * float(fi["itc_transfer_price"])
                  if (bool(fi.get("itc_bridge")) and ts != TS_SELF) else 0.0)
    cons = construction_schedule(capex, months, loan_pct, pct("construction_loan_rate_pct"),
                                 equity_funding=eq_mode, bridge_amount=bridge_amt,
                                 bridge_rate=pct("bridge_rate_pct"))
    loan_interest = float(cons["interest"].sum())
    bridge_interest = float(cons["bridge_interest"].sum())
    idc = loan_interest + bridge_interest
    equity_commit = (1 - loan_pct) * capex
    loan_commit = capex * (1.0 if back_ended else loan_pct)
    cons_fee = pct("construction_fee_pct") * loan_commit
    lc_fee = (pct("equity_lc_fee_pct") * equity_commit * months / 12.0) if back_ended else 0.0
    cons_loan_at_cod = float(cons["closing_balance"].iloc[-1])
    bridge_at_cod = float(cons["bridge_closing"].iloc[-1])
    tpc_pre_fee = capex + idc + cons_fee + lc_fee     # project cost before debt fees/reserves
    dep_basis = capex - cb["land_purchase"] + idc + cons_fee + lc_fee - 0.5 * itc_amount

    # ---------------- Operating years ----------------
    years = list(range(1, life + 1))
    deg = pct("degradation_pct")
    e1 = {c: case_energy(project, c) for c in ("P50", "P90", "P99")}
    e_sel1 = case_energy(project, case)
    toll_mode = fi["bess_revenue_mode"] == "Tolling / capacity"
    curve = fi.get("merchant_curve") or []
    tax_rate = pct("tax_rate_pct")
    macrs_dep = fi.get("depreciation_method", DEP_MACRS) == DEP_MACRS
    bonus = pct("macrs_bonus_pct")
    sl_years = max(int(fi.get("depreciation_years") or 1), 1)
    lease_on = float(fi["land_purchase"]) <= 0

    rows = []
    for t in years:
        f_deg = (1 - deg) ** (t - 1)
        in_ppa = ppa_mode and t <= ppa_term
        in_toll = st_on and toll_mode and t <= int(fi["bess_toll_term_yrs"])
        ppa_price = fi["ppa_price_mwh"] * (1 + pct("ppa_escalator_pct")) ** (t - 1)
        override = curve[t - 1] if t - 1 < len(curve) else None
        merch_price = float(override) if override is not None else \
            fi["merchant_price_mwh"] * (1 + pct("merchant_escalator_pct")) ** (t - 1)
        pv_price = ppa_price if in_ppa else merch_price
        rec_price = 0.0 if in_ppa else float(fi["rec_price_mwh"])
        unit_rev = pv_price + rec_price

        bess_esc = (1 + pct("bess_revenue_escalator_pct")) ** (t - 1)
        bess_toll = (fi["bess_toll_per_kw_month"] * bess_mw * 1000 * 12 * bess_esc
                     if in_toll else 0.0)
        bess_arb = (bess_mwh * fi["bess_cycles_per_yr"] * pct("bess_rte_pct")
                    * fi["bess_merchant_spread_mwh"] * bess_esc
                    if (st_on and not in_toll) else 0.0)

        o_esc = (1 + pct("opex_escalator_pct")) ** (t - 1)
        pv_om = fi["pv_opex_per_kwdc_yr"] * mwdc * 1000 * o_esc
        bess_om = fi["bess_opex_per_kwh_yr"] * bess_mwh * 1000 * o_esc
        bess_aug = fi["bess_augmentation_per_kwh_yr"] * bess_mwh * 1000 * o_esc
        lease = fi["land_lease_per_acre_yr"] * gross_acres * o_esc if lease_on else 0.0
        ptax = pct("property_tax_pct_capex") * capex * o_esc
        opex = pv_om + bess_om + bess_aug + lease + ptax

        energy = e_sel1 * f_deg
        pv_rev = energy * pv_price
        rec_rev = energy * rec_price
        bess_rev = bess_toll + bess_arb
        revenue = pv_rev + rec_rev + bess_rev
        ebitda = revenue - opex
        merch_rev = (0.0 if in_ppa else pv_rev + rec_rev) + bess_arb
        m_share = merch_rev / revenue if revenue > 0 else 0.0

        # project CFADS by case (no haircut) for reported DSCRs
        cf_case = {c: e1[c] * f_deg * unit_rev + bess_rev - opex for c in e1}
        # lender cases: merchant revenue haircut
        pv_h = 1.0 if in_ppa else 1 - haircut
        lender = {}
        for c in ("P50", "P99"):
            rev_l = e1[c] * f_deg * unit_rev * pv_h + bess_toll + bess_arb * (1 - haircut)
            mer_l = (0.0 if in_ppa else e1[c] * f_deg * unit_rev * (1 - haircut)) \
                + bess_arb * (1 - haircut)
            lender[c] = (rev_l - opex, mer_l / rev_l if rev_l > 0 else 0.0)

        if macrs_dep:
            macrs = MACRS_5YR[t - 1] if t <= len(MACRS_5YR) else 0.0
            dep_rate = (bonus if t == 1 else 0.0) + (1 - bonus) * macrs
        else:
            dep_rate = 1.0 / sl_years if t <= sl_years else 0.0
        ptc = (energy * fi["ptc_rate_mwh"] * (1 + pct("ptc_escalator_pct")) ** (t - 1) * ptc_mult
               if pv_ptc and t <= int(fi["ptc_term_yrs"]) else 0.0)
        tv = (float(fi["terminal_value_multiple"]) * ebitda - float(fi["decom_cost"])
              if t == life else 0.0)

        rows.append({
            "year": int(fi["cod_year"]) + t - 1, "op_year": t,
            "energy_mwh": energy, "ppa_flag": int(in_ppa), "pv_price_mwh": pv_price,
            "merchant_price_mwh": merch_price, "rec_price_mwh": rec_price,
            "pv_revenue": pv_rev, "rec_revenue": rec_rev,
            "bess_toll_revenue": bess_toll, "bess_merchant_revenue": bess_arb,
            "bess_revenue": bess_rev, "total_revenue": revenue,
            "merchant_revenue": merch_rev, "merchant_share": m_share,
            "pv_om": pv_om, "bess_om": bess_om, "bess_augmentation": bess_aug,
            "land_lease": lease, "property_tax": ptax, "opex": opex,
            "ebitda": ebitda, "cfads": ebitda,
            "cfads_p50": cf_case["P50"], "cfads_p90": cf_case["P90"], "cfads_p99": cf_case["P99"],
            "lender_cfads_p50": lender["P50"][0], "lender_merchant_share_p50": lender["P50"][1],
            "lender_cfads_p99": lender["P99"][0],
            "depreciation_rate": dep_rate, "depreciation": dep_basis * dep_rate,
            "itc_face": itc_amount if t == 1 else 0.0,
            "ptc": ptc, "terminal_value": tv,
        })
    df = pd.DataFrame(rows)
    t_arr = df["op_year"]

    # ---------------- OpCo senior debt: sculpted sizing ----------------
    r = pct("debt_rate_pct")
    debt_flag = (t_arr <= tenor).astype(float) * float(opco_on)
    m50 = df["lender_merchant_share_p50"]
    ds50 = debt_flag * df["lender_cfads_p50"].clip(lower=0) * ((1 - m50) / dscr_c + m50 / dscr_m)
    ds99 = debt_flag * df["lender_cfads_p99"].clip(lower=0) / float(fi["dscr_target_p99"])
    debt_p50 = npv(r, ds50)
    debt_p99 = npv(r, ds99)
    gearing_cap = pct("max_gearing_pct") * tpc_pre_fee
    funding_cap = tpc_pre_fee - itc_proceeds
    caps = {"P50 DSCR": debt_p50, "P99 DSCR": debt_p99,
            "Max gearing": gearing_cap, "Funding need": funding_cap,
            "Construction loan balance": cons_loan_at_cod if conversion else debt_p50}
    cap_val, binding = _min_key(caps)
    term_debt = max(0.0, cap_val) if opco_on else 0.0
    bind_sched = ds50 if debt_p50 <= debt_p99 else ds99
    bind_pv = min(debt_p50, debt_p99)
    scale = term_debt / bind_pv if bind_pv > 0 else 0.0
    ds_sched = bind_sched * scale
    _, sched_prin, _ = _amortize(term_debt, ds_sched, r)

    # actual amortization with optional merchant-period cash sweep
    sweep_pct = pct("cash_sweep_pct_merchant")
    bal, opening, interest, principal, sweep, closing = term_debt, [], [], [], [], []
    for i_t, row in df.iterrows():
        op = bal
        it = op * r
        pr = min(sched_prin[i_t], op)
        avail = row["cfads"] - it - pr
        sw = min(sweep_pct * max(avail, 0.0) * (1 - row["ppa_flag"]), op - pr)
        bal = op - pr - sw
        opening.append(op); interest.append(it); principal.append(pr)
        sweep.append(sw); closing.append(bal)
    df["target_ds_p50"] = ds50
    df["target_ds_p99"] = ds99
    df["scheduled_ds"] = ds_sched
    df["debt_opening"] = opening
    df["interest"] = interest
    df["principal"] = principal
    df["cash_sweep"] = sweep
    df["debt_balance"] = closing
    df["debt_service"] = df["interest"] + df["principal"]
    ds = df["debt_service"]

    def _ratio(num):
        return [n / d if d > 0 else float("nan") for n, d in zip(num, ds)]
    df["dscr"] = _ratio(df["cfads"])
    df["dscr_p50"] = _ratio(df["cfads_p50"])
    df["dscr_p90"] = _ratio(df["cfads_p90"])
    df["dscr_p99"] = _ratio(df["cfads_p99"])

    opco_fee = (pct("conversion_fee_pct") if conversion else pct("debt_fee_pct")) * term_debt

    # ---------------- Reserves ----------------
    res_r = pct("reserve_interest_pct")
    dsra = float(fi["dsra_months"]) / 12.0 * float(ds.iloc[0])
    om_res = float(fi["om_reserve_months"]) / 12.0 * float(df["opex"].iloc[0])
    in_tenor = (t_arr <= tenor).astype(float)
    df["reserve_interest"] = res_r * (dsra * in_tenor + om_res)
    df["reserve_release"] = dsra * (t_arr == tenor).astype(float) \
        + om_res * (t_arr == life).astype(float)
    uses_pre_bl = tpc_pre_fee + opco_fee + dsra + om_res

    # ---------------- Tax & credits (project level) ----------------
    df["taxable_income"] = (df["ebitda"] - df["interest"] - df["depreciation"]
                            + df["reserve_interest"])
    df["tax_before_credits"] = tax_rate * df["taxable_income"]
    df["ptc_proceeds"] = df["ptc"] * float(fi["ptc_transfer_price"]) if is_transfer else 0.0
    df["credits_used"] = 0.0 if is_transfer else df["itc_face"] + df["ptc"]

    # ---------------- Cash available for distribution & tax equity ----------------
    df["cad"] = (df["cfads"] - df["debt_service"] - df["cash_sweep"]
                 + df["reserve_interest"] + df["reserve_release"])
    te = _tax_equity(df, fi, is_te, pv_ptc, tax_rate,
                     cap_pct=pct("te_max_pct_of_cost") * uses_pre_bl,
                     cap_need=uses_pre_bl - term_debt - itc_proceeds,
                     dep_basis=dep_basis, land=cb["land_purchase"])
    te_investment, te_binding = te["investment"], te["binding"]
    df["sponsor_distributions"] = df["cad"] - df["te_cash"]

    # ---------------- HoldCo back-leverage ----------------
    bl_r = pct("bl_rate_pct")
    bl_flag = (t_arr <= bl_tenor).astype(float) * float(bl_on)
    share = 1 - df["te_cash_alloc"]
    df["bl_cfads_p50"] = share * (df["lender_cfads_p50"] - df["debt_service"])
    df["bl_cfads_p99"] = share * (df["lender_cfads_p99"] - df["debt_service"])
    bl_ds50 = bl_flag * df["bl_cfads_p50"].clip(lower=0) / float(fi["bl_dscr_target"])
    bl_ds99 = bl_flag * df["bl_cfads_p99"].clip(lower=0) / float(fi["bl_dscr_p99"])
    bl_p50, bl_p99 = npv(bl_r, bl_ds50), npv(bl_r, bl_ds99)
    bl_fee_rate = pct("bl_fee_pct")
    bl_caps = {"P50 DSCR": bl_p50, "P99 DSCR": bl_p99,
               "Max % of project cost": pct("bl_max_pct_of_cost") * tpc_pre_fee,
               "Funding need": (uses_pre_bl - term_debt - itc_proceeds - te_investment)
               / (1 - bl_fee_rate)}
    bl_val, bl_key = _min_key(bl_caps)
    bl_amount = max(0.0, bl_val) if bl_on else 0.0
    bl_binding = (bl_key if bl_amount > 0 else "None") if bl_on else "n/a"
    bl_bind_pv = min(bl_p50, bl_p99)
    bl_scale = bl_amount / bl_bind_pv if bl_bind_pv > 0 else 0.0
    bl_ds = (bl_ds50 if bl_p50 <= bl_p99 else bl_ds99) * bl_scale
    bl_int, bl_prin, bl_close = _amortize(bl_amount, bl_ds, bl_r)
    df["bl_debt_service"] = bl_ds
    df["bl_interest"] = bl_int
    df["bl_principal"] = bl_prin
    df["bl_balance"] = bl_close
    df["bl_dscr"] = [n / d if d > 0 else float("nan")
                     for n, d in zip(df["sponsor_distributions"], bl_ds)]
    bl_fee = bl_fee_rate * bl_amount
    total_uses = uses_pre_bl + bl_fee

    # ---------------- Sponsor ----------------
    sponsor_equity = total_uses - term_debt - itc_proceeds - te_investment - bl_amount
    sponsor_equity_pre_bl = uses_pre_bl - term_debt - itc_proceeds - te_investment
    df["sponsor_tax_pre_bl"] = (tax_rate * (df["taxable_income"] - df["te_income"])
                                - (1 - df["te_tax_alloc"]) * df["credits_used"])
    df["sponsor_capital_account"] = _sponsor_capital_account(df, sponsor_equity_pre_bl)
    df["bl_tax_shield"] = tax_rate * df["bl_interest"]
    df["tax"] = df["sponsor_tax_pre_bl"] - df["bl_tax_shield"]
    df["sponsor_cash"] = df["sponsor_distributions"] - df["bl_debt_service"]
    df["equity_cf"] = (df["sponsor_cash"] + df["ptc_proceeds"] - df["tax"]
                       + df["terminal_value"] - df["te_buyout"])
    df["equity_cf_pre_bl"] = (df["sponsor_distributions"] + df["ptc_proceeds"]
                              - df["sponsor_tax_pre_bl"] + df["terminal_value"]
                              - df["te_buyout"])

    # ---------------- Unlevered & valuation ----------------
    df["ptc_value"] = df["ptc_proceeds"] if is_transfer else df["ptc"]
    df["credit_value"] = df["ptc_value"] + (0.0 if is_transfer else df["itc_face"])
    df["unlevered_cf"] = df["ebitda"] + df["terminal_value"]
    df["unlevered_tax"] = tax_rate * (df["ebitda"] - df["depreciation"])
    df["unlevered_cf_after_tax"] = (df["ebitda"] - df["unlevered_tax"] + df["credit_value"]
                                    + df["terminal_value"])
    df["contracted_cf"] = df["ebitda"] * (1 - df["merchant_share"])
    df["merchant_cf"] = df["ebitda"] * df["merchant_share"] + df["terminal_value"]
    npv_c = npv(pct("discount_rate_contracted_pct"), df["contracted_cf"])
    npv_m = npv(pct("discount_rate_merchant_pct"), df["merchant_cf"])
    project_value = npv_c + npv_m
    blended_rate = irr([-project_value] + df["unlevered_cf"].tolist())

    disc = pct("discount_rate_pct")
    eq_cfs = [-sponsor_equity] + df["equity_cf"].tolist()
    eq_cfs_pre = [-sponsor_equity_pre_bl] + df["equity_cf_pre_bl"].tolist()
    pre_cfs = [-capex] + df["unlevered_cf"].tolist()
    post_cfs = [-capex + itc_proceeds] + df["unlevered_cf_after_tax"].tolist()
    te_cfs = [-te_investment] + df["te_cf"].tolist()
    itc_value = itc_proceeds if is_transfer else itc_amount
    pv_energy = npv(disc, df["energy_mwh"])
    lcoe = ((capex - itc_value + npv(disc, df["opex"]) - npv(disc, df["ptc_value"])) / pv_energy
            if pv_energy > 0 else None)

    # ---------------- Debt metrics ----------------
    has_ds = df["debt_service"] > 0

    def _mn(col, mask):
        v = df.loc[mask, col]
        return float(v.min()) if len(v) else None

    def _av(col, mask):
        v = df.loc[mask, col]
        return float(v.mean()) if len(v) else None
    has_bl = df["bl_debt_service"] > 0
    llcr = npv(r, df["cfads"] * in_tenor) / term_debt if term_debt > 0 else None
    plcr = npv(r, df["cfads"]) / term_debt if term_debt > 0 else None
    bl_in = (t_arr <= bl_tenor).astype(float)
    bl_llcr = (npv(bl_r, df["sponsor_distributions"] * bl_in) / bl_amount
               if bl_amount > 0 else None)
    lock_dscr = float(fi["lockup_dscr"])
    if term_debt > 0:
        lockup_years = int(((df["dscr"] < lock_dscr) & has_ds).sum())
    else:
        lockup_years = int(((df["bl_dscr"] < lock_dscr) & has_bl).sum())
    min_dscr = _mn("dscr", has_ds)

    equity_irr = irr(eq_cfs)
    equity_irr_pre_bl = irr(eq_cfs_pre)
    te_irr = irr(te_cfs) if is_te else None
    eq_pct = sponsor_equity / total_uses if total_uses else 0.0
    warn_pct = pct("equity_warning_pct")
    warnings = []
    if eq_pct < warn_pct:
        warnings.append(
            f"Sponsor equity is {eq_pct:.1%} of total project cost (below the {warn_pct:.0%} "
            "threshold): the sponsor IRR is on a thin equity check and is not meaningful.")
    if equity_irr is None:
        warnings.append("Sponsor equity IRR is undefined (cash flows never change sign).")
    elif equity_irr > 0.30:
        warnings.append(f"Sponsor equity IRR of {equity_irr:.1%} is above 30%: check the "
                        "capital structure (debt + tax equity vs project cost).")
    if is_te and te_binding != "Target-IRR NPV":
        warnings.append(f"Tax equity investment limited by '{te_binding}'; the TE reaches its "
                        "target sooner and the flip may come earlier than the target year.")
    if is_te and te_investment > 0:
        if te["flip_year"] is None:
            warnings.append("Tax equity never reaches its target IRR (no flip within the project "
                            "life): raise the pre-flip cash share or DRO, or lower the investment.")
        elif te["flip_year"] > te["flip_target"]:
            warnings.append(f"Flip delayed to year {te['flip_year']} (target year "
                            f"{te['flip_target']}): losses beyond the TE capital account + DRO "
                            "were reallocated to the sponsor, slowing the TE's return.")
    if is_te and te["loss_realloc"] > 1:
        warnings.append(f"{te['loss_realloc'] / 1e6:,.1f}M of pre-flip tax items were reallocated to "
                        f"the sponsor in {te['dro_years']} year(s): the TE capital account hit its DRO + "
                        "minimum-gain limit (charged back from later income). Consider a higher DRO.")
    if is_te and te["post_flip_qio"] > 0.05 * te_investment:
        warnings.append(f"After the flip, {te['post_flip_qio'] / 1e6:,.1f}M of income is allocated to "
                        "the TE to keep its capital account within DRO + minimum gain (QIO / "
                        "minimum-gain chargeback: phantom income); TE life IRR "
                        f"{'n/a' if te_irr is None else f'{te_irr:.1%}'}."
                        + (" Tax equity is usually paired with HoldCo back-leverage rather than "
                           "OpCo debt for this reason." if term_debt > 0 else ""))
    if ira and not pv_ok:
        warnings.append("PV tax credits excluded: solar construction not started by 7/4/2026 and "
                        f"placed in service after {PV_PIS_DEADLINE} (OBBBA). BESS keeps the ITC. "
                        "Confirm with tax counsel.")
    if min_dscr is not None and min_dscr < 1.0:
        warnings.append(f"Minimum DSCR {min_dscr:.2f}x is below 1.00x in the {case.upper()} case.")
    if lockup_years:
        warnings.append(f"{lockup_years} year(s) below the {lock_dscr:.2f}x lock-up DSCR "
                        "(distributions would be trapped; not modelled).")

    def _pct_of(x):
        return 100.0 * x / total_uses if total_uses else 0.0
    cap_struct = {
        "OpCo senior debt": term_debt, "HoldCo back-leverage": bl_amount,
        "Tax equity": te_investment, "Credit transfer proceeds": itc_proceeds,
        "Sponsor equity": sponsor_equity,
    }
    summary = {
        "case": case.upper(),
        "currency": fi.get("currency", "USD"),
        "total_capex": capex,
        "capex_breakdown": cb,
        "pv_build_up": pv_build_up(project),
        "idc": idc,
        "construction_loan_interest": loan_interest,
        "bridge_interest": bridge_interest,
        "bridge_amount": bridge_amt,
        "bridge_balance_at_cod": bridge_at_cod,
        "equity_funding": eq_mode,
        "equity_lc_fee": lc_fee,
        "construction_fee": cons_fee,
        "construction_loan_commitment": loan_commit,
        "construction_loan_amount": cons_loan_at_cod,
        "construction_takeout": TAKEOUT_CONVERSION if conversion else TAKEOUT_REFI,
        "conversion_fee": opco_fee if conversion else 0.0,
        "project_cost_before_debt_fee": tpc_pre_fee,
        "term_debt_fee": opco_fee,
        "dsra_amount": dsra,
        "om_reserve_amount": om_res,
        "uses_before_bl_fee": uses_pre_bl,
        "total_project_cost": total_uses,
        "debt_structure": dstruct,
        "term_debt": term_debt,
        "opco_tenor_yrs": tenor if opco_on else 0,
        "debt_by_p50": debt_p50,
        "debt_by_p99": debt_p99,
        "debt_by_gearing": gearing_cap,
        "debt_by_funding_need": funding_cap,
        "debt_binding_constraint": binding if term_debt > 0 else "No debt",
        "bl_amount": bl_amount,
        "bl_fee": bl_fee,
        "bl_by_p50": bl_p50,
        "bl_by_p99": bl_p99,
        "bl_binding_constraint": bl_binding,
        "bl_tenor_yrs": bl_tenor if bl_on else 0,
        "bl_min_dscr": _mn("bl_dscr", has_bl),
        "bl_avg_dscr": _av("bl_dscr", has_bl),
        "bl_llcr": bl_llcr,
        "sponsor_equity": sponsor_equity,
        "sponsor_equity_pre_bl": sponsor_equity_pre_bl,
        "incentive_regime": "US IRA" if ira else "None",
        "credit_type": credit_type,
        "tax_structure": ts,
        "itc_rate": itc_rate if ira else 0.0,
        "itc_basis": itc_basis if ira else 0.0,
        "itc_amount": itc_amount,
        "itc_proceeds": itc_proceeds,
        "ptc_total_nominal": float(df["ptc"].sum()),
        "ptc_proceeds_total_nominal": float(df["ptc_proceeds"].sum()),
        "depreciation_method": DEP_MACRS if macrs_dep else DEP_SL,
        "depreciable_basis": dep_basis,
        "pv_credits_eligible": bool(pv_ok),
        "te_investment": te_investment,
        "te_flip_mode": te["mode"] if is_te else None,
        "te_flip_target_year": te["flip_target"] if is_te else None,
        "te_flip_year": te["flip_year"] if is_te else None,
        "te_flip_irr": te["flip_irr"] if is_te else None,
        "te_irr": te_irr,
        "te_npv_at_target": te["npv"],
        "te_sizing_passes": te["sizing_passes"],
        "te_max_by_pct_of_cost": te["cap_pct"],
        "te_binding_constraint": te_binding,
        "te_dro_limit": te["dro_limit"],
        "te_dro_peak_used": te["dro_peak"],
        "te_capital_deficit_peak": te["deficit_peak"],
        "te_dro_binding_years": te["dro_years"],
        "te_losses_reallocated": te["loss_realloc"],
        "te_buyout_price": te["buyout_price"],
        "te_pre_flip_cash": te["pre_flip_cash"],
        "te_pre_flip_tax_benefits": te["pre_flip_tax"],
        "dscr_basis": "Project CFADS (OpCo senior); HoldCo DSCR on sponsor distributions",
        "sponsor_equity_pct": 100.0 * eq_pct,
        "capital_structure": {k: {"amount": v, "pct": _pct_of(v)} for k, v in cap_struct.items()},
        "warnings": warnings,
        "sources_uses": {
            "uses": {"Capex": capex, "IDC (incl. bridge interest)": idc,
                     "Construction loan fee": cons_fee, "Equity LC fee": lc_fee,
                     "Term debt / conversion fee": opco_fee, "DSRA funding": dsra,
                     "O&M reserve funding": om_res, "Back-leverage fee": bl_fee,
                     "Total": total_uses},
            "sources": {"Term debt": term_debt, "ITC transfer proceeds": itc_proceeds,
                        "Tax equity": te_investment, "HoldCo back-leverage": bl_amount,
                        "Sponsor equity": sponsor_equity,
                        "Total": term_debt + itc_proceeds + te_investment + bl_amount
                        + sponsor_equity},
        },
        "gearing_pct": 100.0 * term_debt / total_uses if total_uses else 0.0,
        "total_debt_gearing_pct": 100.0 * (term_debt + bl_amount) / total_uses
        if total_uses else 0.0,
        "min_dscr": min_dscr,
        "avg_dscr": _av("dscr", has_ds),
        "min_dscr_p50": _mn("dscr_p50", has_ds),
        "min_dscr_p90": _mn("dscr_p90", has_ds),
        "min_dscr_p99": _mn("dscr_p99", has_ds),
        "avg_dscr_p50": _av("dscr_p50", has_ds),
        "avg_dscr_p99": _av("dscr_p99", has_ds),
        "llcr": llcr,
        "plcr": plcr,
        "lockup_years": lockup_years,
        "cash_sweep_total": float(df["cash_sweep"].sum()),
        "project_irr_pre_tax": irr(pre_cfs),
        "project_irr_after_tax": irr(post_cfs),
        "equity_irr": equity_irr,
        "sponsor_equity_irr": equity_irr,
        "equity_irr_pre_bl": equity_irr_pre_bl,
        "bl_irr_effect": (equity_irr - equity_irr_pre_bl
                          if equity_irr is not None and equity_irr_pre_bl is not None
                          else None),
        "equity_npv": npv0(disc, eq_cfs),
        "npv_contracted": npv_c,
        "npv_merchant": npv_m,
        "project_value": project_value,
        "blended_discount_rate": blended_rate,
        "terminal_value": float(df["terminal_value"].sum()),
        "lcoe_mwh": lcoe,
        "year1_energy_mwh": float(df["energy_mwh"].iloc[0]),
        "year1_revenue": float(df["total_revenue"].iloc[0]),
        "year1_ebitda": float(df["ebitda"].iloc[0]),
    }
    return {"annual": df, "summary": summary, "construction": cons}


# --------------------------------------------------------------------------------------
# Sensitivities (Python only; the workbook shows them as static values)
# --------------------------------------------------------------------------------------
CAPEX_KEYS = ("pv_capex_per_wdc", "tracker_adder_per_wdc", "bess_capex_per_kwh",
              "interconnection_fixed", "gen_tie_per_mile", "land_purchase")


def sensitivity_table(project: dict, case: str = "P50",
                      steps: Sequence[float] = (-0.10, 0.0, 0.10)) -> dict:
    """Sponsor equity IRR on a grid of PPA price x capex changes.

    Returns {"ppa_steps": [...], "capex_steps": [...], "irr": [[...]]}, where
    irr[i][j] is the IRR with PPA price x (1 + ppa_steps[i]) and every capex unit-cost input
    x (1 + capex_steps[j]). None where the IRR is undefined.
    """
    base = finance_inputs(project)
    grid = []
    for dp in steps:
        row = []
        for dc in steps:
            p = copy.deepcopy(project)
            fi = p.setdefault("finance_inputs", {})
            fi["ppa_price_mwh"] = base["ppa_price_mwh"] * (1 + dp)
            for k in CAPEX_KEYS:
                fi[k] = base[k] * (1 + dc)
            row.append(run_finance(p, case)["summary"]["equity_irr"])
        grid.append(row)
    return {"ppa_steps": list(steps), "capex_steps": list(steps), "irr": grid}


if __name__ == "__main__":  # quick look
    from core.schema import sample_project
    out = run_finance(sample_project())
    for k, v in out["summary"].items():
        if not isinstance(v, dict):
            print(f"{k:32s} {v}")
