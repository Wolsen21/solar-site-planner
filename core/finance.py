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


def irr(cashflows: Sequence[float], lo: float = -0.99, hi: float = 10.0,
        tol: float = 1e-10, max_iter: int = 500) -> float | None:
    """IRR by bisection. Returns None when the cash flows never change sign or no root
    is bracketed in [lo, hi]."""
    cfs = list(cashflows)
    if not any(c > 0 for c in cfs) or not any(c < 0 for c in cfs):
        return None
    f_lo, f_hi = npv0(lo, cfs), npv0(hi, cfs)
    if f_lo * f_hi > 0:
        # try to bracket from a common starting point (most PF cash flows: one root)
        grid = [-0.9, -0.5, -0.2, 0.0, 0.05, 0.1, 0.2, 0.5, 1.0, 2.0, 5.0, 10.0]
        vals = [npv0(g, cfs) for g in grid]
        for (a, fa), (b, fb) in zip(zip(grid, vals), zip(grid[1:], vals[1:])):
            if fa * fb <= 0:
                lo, hi, f_lo = a, b, fa
                break
        else:
            return None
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


def capex_breakdown(project: dict) -> dict:
    """Capex line items in $ (construction costs before financing costs)."""
    fi = finance_inputs(project)
    design = project.get("design", {})
    mwdc = float(design.get("mwdc", 0.0))
    is_tracker = design.get("technology") == TRACKER
    _, _, mwh = _storage(project)
    dist = float((project.get("interconnection") or {}).get("distance_mi") or 0.0)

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


def construction_schedule(total_capex: float, months: int, loan_pct: float,
                          rate: float) -> pd.DataFrame:
    """Monthly S-curve draws with a construction loan and capitalized interest.

    ``loan_pct`` and ``rate`` are fractions (annual rate; monthly = rate / 12).
    Interest accrues on the prior-month closing balance only (no circularity).
    """
    n = max(int(months), 1)
    rows, bal = [], 0.0
    for m in range(1, n + 1):
        cum = (1 - math.cos(math.pi * m / n)) / 2
        prev = (1 - math.cos(math.pi * (m - 1) / n)) / 2
        draw = total_capex * (cum - prev)
        loan_draw = draw * loan_pct
        interest = bal * rate / 12.0
        opening = bal
        bal = bal + loan_draw + interest
        rows.append({"month": m, "cum_pct": cum, "draw": draw,
                     "equity_draw": draw - loan_draw, "loan_draw": loan_draw,
                     "opening_balance": opening, "interest": interest,
                     "closing_balance": bal})
    return pd.DataFrame(rows)




TS_TRANSFER = "Transfer"
TS_SELF = "Self-use"
TS_TE = "Tax equity partnership flip"
TAX_STRUCTURES = (TS_TRANSFER, TS_TE, TS_SELF)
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
    """Last pre-flip operating year; blank/None = 11 for PTC projects, 6 otherwise."""
    v = fi.get("te_flip_year")
    if v is None or v == "":
        return 11 if pv_ptc else 6
    return int(v)


# --------------------------------------------------------------------------------------
# Main model
# --------------------------------------------------------------------------------------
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
    pct = lambda k: float(fi[k]) / 100.0  # noqa: E731

    life = int(fi["project_life_yrs"])
    if not 1 <= life <= MAX_LIFE_YRS:
        raise ValueError(f"project_life_yrs must be 1..{MAX_LIFE_YRS}")
    months = int(fi["construction_months"])
    if not 1 <= months <= MAX_CONSTRUCTION_MONTHS:
        raise ValueError(f"construction_months must be 1..{MAX_CONSTRUCTION_MONTHS}")
    tenor = min(int(fi["debt_tenor_yrs"]), life)
    ts = tax_structure(project)
    is_te = ts == TS_TE
    is_transfer = ts == TS_TRANSFER

    design = project.get("design", {})
    mwdc = float(design.get("mwdc", 0.0))
    st_on, bess_mw, bess_mwh = _storage(project)
    gross_acres = float((project.get("site") or {}).get("gross_acres") or 0.0)

    # ---------------- Capex & construction ----------------
    cb = capex_breakdown(project)
    capex = cb["total_capex"]
    cons = construction_schedule(capex, months, pct("construction_loan_pct"),
                                 pct("construction_loan_rate_pct"))
    idc = float(cons["interest"].sum())
    loan_commit = pct("construction_loan_pct") * capex
    cons_fee = pct("construction_fee_pct") * loan_commit
    cons_loan_at_cod = float(cons["closing_balance"].iloc[-1])
    tpc_pre_fee = capex + idc + cons_fee           # project cost before term-debt fee

    # ---------------- Incentives ----------------
    ira = fi.get("incentive_regime", "US IRA") == "US IRA"
    pv_ptc = ira and fi.get("pv_credit_type", "ITC") == "PTC"
    n_adders = int(bool(fi["itc_energy_community"])) + int(bool(fi["itc_domestic_content"]))
    itc_rate = pct("itc_pct") + 0.10 * n_adders
    ptc_mult = 1.0 + 0.10 * n_adders
    itc_basis = pct("itc_eligible_pct") * (
        cb["bess_allocated"] if pv_ptc else capex - cb["land_purchase"])
    itc_amount = itc_rate * itc_basis if ira else 0.0
    itc_proceeds = itc_amount * float(fi["itc_transfer_price"]) if is_transfer else 0.0
    dep_basis = capex - cb["land_purchase"] + idc + cons_fee - 0.5 * itc_amount
    if not ira:
        credit_type = "None"
    elif pv_ptc:
        credit_type = "PTC + ITC (BESS)" if st_on else "PTC"
    else:
        credit_type = "ITC"

    # ---------------- Operating years ----------------
    years = list(range(1, life + 1))
    deg = pct("degradation_pct")
    e_sel1 = case_energy(project, case)
    e_p50_1 = case_energy(project, "P50")
    e_p99_1 = case_energy(project, "P99")
    ppa_mode = fi["revenue_mode"] == "PPA then merchant"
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
        in_ppa = ppa_mode and t <= int(fi["ppa_term_yrs"])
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
        cfads_p50 = e_p50_1 * f_deg * unit_rev + bess_rev - opex
        cfads_p99 = e_p99_1 * f_deg * unit_rev + bess_rev - opex

        if macrs_dep:
            macrs = MACRS_5YR[t - 1] if t <= len(MACRS_5YR) else 0.0
            dep_rate = (bonus if t == 1 else 0.0) + (1 - bonus) * macrs
        else:
            dep_rate = 1.0 / sl_years if t <= sl_years else 0.0

        ptc = (energy * fi["ptc_rate_mwh"] * (1 + pct("ptc_escalator_pct")) ** (t - 1) * ptc_mult
               if pv_ptc and t <= int(fi["ptc_term_yrs"]) else 0.0)

        rows.append({
            "year": int(fi["cod_year"]) + t - 1, "op_year": t,
            "energy_mwh": energy, "ppa_flag": int(in_ppa), "pv_price_mwh": pv_price,
            "merchant_price_mwh": merch_price, "rec_price_mwh": rec_price,
            "pv_revenue": pv_rev, "rec_revenue": rec_rev,
            "bess_toll_revenue": bess_toll, "bess_merchant_revenue": bess_arb,
            "bess_revenue": bess_rev, "total_revenue": revenue,
            "pv_om": pv_om, "bess_om": bess_om, "bess_augmentation": bess_aug,
            "land_lease": lease, "property_tax": ptax, "opex": opex,
            "ebitda": ebitda, "cfads": ebitda,
            "cfads_p50": cfads_p50, "cfads_p99": cfads_p99,
            "depreciation_rate": dep_rate, "depreciation": dep_basis * dep_rate,
            "itc_face": itc_amount if t == 1 else 0.0,
            "ptc": ptc,
        })
    df = pd.DataFrame(rows)

    # ---------------- Tax-equity allocations (inputs only; needed before debt sizing) -------
    flip = te_flip_year(fi, pv_ptc)
    pre = df["op_year"] <= flip
    if is_te:
        df["te_tax_alloc"] = [pct("te_pre_flip_alloc_pct") if p else pct("te_post_flip_pct")
                              for p in pre]
        df["te_cash_alloc"] = [pct("te_pre_flip_cash_pct") if p else pct("te_post_flip_pct")
                               for p in pre]
    else:
        df["te_tax_alloc"] = 0.0
        df["te_cash_alloc"] = 0.0
    # Lenders size on the cash the sponsor keeps after tax equity's cash share
    # (back-leverage behind TE). Without TE the share is 1 (plain project-level debt).
    df["lender_cfads_share"] = 1 - df["te_cash_alloc"]

    # ---------------- Debt sizing (sculpted) ----------------
    r = pct("debt_rate_pct")
    debt_flag = (df["op_year"] <= tenor).astype(float)
    share = df["lender_cfads_share"]
    ds50 = debt_flag * (share * df["cfads_p50"]).clip(lower=0) / float(fi["dscr_target_p50"])
    ds99 = debt_flag * (share * df["cfads_p99"]).clip(lower=0) / float(fi["dscr_target_p99"])
    debt_p50 = npv(r, ds50)
    debt_p99 = npv(r, ds99)
    gearing_cap = pct("max_gearing_pct") * tpc_pre_fee
    funding_cap = tpc_pre_fee - itc_proceeds
    caps = {"P50 DSCR": debt_p50, "P99 DSCR": debt_p99,
            "Max gearing": gearing_cap, "Funding need": funding_cap}
    term_debt = max(0.0, min(caps.values()))
    binding = min(caps, key=caps.get)
    bind_sched = ds50 if debt_p50 <= debt_p99 else ds99
    bind_pv = min(debt_p50, debt_p99)
    scale = term_debt / bind_pv if bind_pv > 0 else 0.0
    ds = bind_sched * scale

    bal, interest, principal, closing = term_debt, [], [], []
    for d in ds:
        i = bal * r
        interest.append(i)
        principal.append(d - i)
        bal = bal - (d - i)
        closing.append(bal)
    df["target_ds_p50"] = ds50
    df["target_ds_p99"] = ds99
    df["debt_service"] = ds
    df["interest"] = interest
    df["principal"] = principal
    df["debt_balance"] = closing
    df["sponsor_cfads"] = share * df["cfads"]
    df["dscr"] = [c / d if d > 0 else float("nan") for c, d in zip(df["sponsor_cfads"], ds)]

    # ---------------- Tax, credits, tax equity ----------------
    df["taxable_income"] = df["ebitda"] - df["interest"] - df["depreciation"]
    df["tax_before_credits"] = tax_rate * df["taxable_income"]
    df["ptc_proceeds"] = df["ptc"] * float(fi["ptc_transfer_price"]) if is_transfer else 0.0
    df["credits_used"] = 0.0 if is_transfer else df["itc_face"] + df["ptc"]

    df["te_tax_benefit"] = df["te_tax_alloc"] * -df["tax_before_credits"]
    df["te_credits"] = df["te_tax_alloc"] * (df["itc_face"] + df["ptc"])
    df["te_cash"] = df["te_cash_alloc"] * df["cfads"]
    df["te_cf"] = df["te_tax_benefit"] + df["te_credits"] + df["te_cash"]
    debt_fee = pct("debt_fee_pct") * term_debt
    total_uses = tpc_pre_fee + debt_fee
    te_npv = npv(pct("te_target_irr_pct"), df["te_cf"]) if is_te else 0.0
    te_caps = {"Target-IRR NPV": te_npv,
               "Max % of project cost": pct("te_max_pct_of_cost") * total_uses,
               "Remaining funding need": total_uses - term_debt - itc_proceeds}
    te_investment = max(0.0, min(te_caps.values())) if is_te else 0.0
    te_binding = (min(te_caps, key=te_caps.get) if te_investment > 0 else "None") \
        if is_te else "n/a"

    df["cash_after_ds"] = df["cfads"] - df["te_cash"] - df["debt_service"]
    sponsor_tax_share = 1 - df["te_tax_alloc"]
    df["tax"] = sponsor_tax_share * (df["tax_before_credits"] - df["credits_used"])
    df["sponsor_cash"] = df["cash_after_ds"]
    df["equity_cf"] = df["sponsor_cash"] + df["ptc_proceeds"] - df["tax"]

    sponsor_equity = total_uses - term_debt - itc_proceeds - te_investment

    # ---------------- Unlevered ----------------
    df["ptc_value"] = df["ptc_proceeds"] if is_transfer else df["ptc"]
    df["credit_value"] = df["ptc_value"] + (0.0 if is_transfer else df["itc_face"])
    df["unlevered_cf"] = df["ebitda"]
    df["unlevered_tax"] = tax_rate * (df["ebitda"] - df["depreciation"])
    df["unlevered_cf_after_tax"] = df["ebitda"] - df["unlevered_tax"] + df["credit_value"]

    disc = pct("discount_rate_pct")
    eq_cfs = [-sponsor_equity] + df["equity_cf"].tolist()
    pre_cfs = [-capex] + df["unlevered_cf"].tolist()
    post_cfs = [-capex + itc_proceeds] + df["unlevered_cf_after_tax"].tolist()
    te_cfs = [-te_investment] + df["te_cf"].tolist()
    itc_value = itc_proceeds if is_transfer else itc_amount
    pv_energy = npv(disc, df["energy_mwh"])
    lcoe = ((capex - itc_value + npv(disc, df["opex"]) - npv(disc, df["ptc_value"])) / pv_energy
            if pv_energy > 0 else None)

    dscr_vals = df.loc[df["debt_service"] > 0, "dscr"]
    equity_irr = irr(eq_cfs)
    te_irr = irr(te_cfs) if is_te else None
    min_dscr = float(dscr_vals.min()) if len(dscr_vals) else None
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
        warnings.append(f"Tax equity investment limited by '{te_binding}'; TE IRR "
                        f"({'n/a' if te_irr is None else f'{te_irr:.2%}'}) differs from target.")
    if min_dscr is not None and min_dscr < 1.0:
        warnings.append(f"Minimum DSCR {min_dscr:.2f}x is below 1.00x in the {case.upper()} case.")
    summary = {
        "case": case.upper(),
        "currency": fi.get("currency", "USD"),
        "total_capex": capex,
        "capex_breakdown": cb,
        "idc": idc,
        "construction_fee": cons_fee,
        "construction_loan_commitment": loan_commit,
        "construction_loan_amount": cons_loan_at_cod,
        "project_cost_before_debt_fee": tpc_pre_fee,
        "term_debt_fee": debt_fee,
        "total_project_cost": total_uses,
        "term_debt": term_debt,
        "debt_by_p50": debt_p50,
        "debt_by_p99": debt_p99,
        "debt_by_gearing": gearing_cap,
        "debt_by_funding_need": funding_cap,
        "debt_binding_constraint": binding if term_debt > 0 else "No debt",
        "sponsor_equity": sponsor_equity,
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
        "te_investment": te_investment,
        "te_flip_year": flip if is_te else None,
        "te_irr": te_irr,
        "te_npv_at_target": te_npv,
        "te_max_by_pct_of_cost": te_caps["Max % of project cost"],
        "te_binding_constraint": te_binding,
        "dscr_basis": ("Sponsor share of CFADS after TE cash (back-leverage)" if is_te
                       else "Project CFADS"),
        "sponsor_equity_pct": 100.0 * eq_pct,
        "warnings": warnings,
        "sources_uses": {
            "uses": {"Capex": capex, "IDC": idc, "Construction loan fee": cons_fee,
                     "Term debt fee": debt_fee, "Total": total_uses},
            "sources": {"Term debt": term_debt, "ITC transfer proceeds": itc_proceeds,
                        "Tax equity": te_investment, "Sponsor equity": sponsor_equity,
                        "Total": term_debt + itc_proceeds + te_investment + sponsor_equity},
        },
        "gearing_pct": 100.0 * term_debt / total_uses if total_uses else 0.0,
        "min_dscr": min_dscr,
        "avg_dscr": float(dscr_vals.mean()) if len(dscr_vals) else None,
        "project_irr_pre_tax": irr(pre_cfs),
        "project_irr_after_tax": irr(post_cfs),
        "equity_irr": equity_irr,
        "sponsor_equity_irr": equity_irr,
        "equity_npv": npv0(disc, eq_cfs),
        "lcoe_mwh": lcoe,
        "year1_energy_mwh": float(df["energy_mwh"].iloc[0]),
        "year1_revenue": float(df["total_revenue"].iloc[0]),
        "year1_ebitda": float(df["ebitda"].iloc[0]),
    }
    return {"annual": df, "summary": summary, "construction": cons}


if __name__ == "__main__":  # quick look
    from core.schema import sample_project
    out = run_finance(sample_project())
    for k, v in out["summary"].items():
        if not isinstance(v, dict):
            print(f"{k:32s} {v}")
