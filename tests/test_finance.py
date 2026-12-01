"""Tests for core.finance (Python model) and core.excel_model (live-formula workbook)."""
from __future__ import annotations

import math
import os
import shutil
import subprocess
import sys

import pytest

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

from core.finance import run_finance  # noqa: E402
from core.schema import sample_project  # noqa: E402


# --------------------------------------------------------------------------------------
# Project variants
# --------------------------------------------------------------------------------------
def _sample():
    return sample_project()


def _no_storage():
    p = sample_project()
    p["storage"]["enabled"] = False
    return p


def _merchant_only():
    p = sample_project()
    p["finance_inputs"]["revenue_mode"] = "Merchant only"
    p["finance_inputs"]["bess_revenue_mode"] = "Merchant arbitrage"
    return p


def _fixed_tilt():
    p = sample_project()
    p["design"]["technology"] = "Fixed tilt"
    p["design"]["tilt_deg"] = 25.0
    return p


def _zero_debt():
    p = sample_project()
    p["finance_inputs"]["max_gearing_pct"] = 0.0
    return p


def _self_use_curve():
    p = sample_project()
    fi = p["finance_inputs"]
    fi["itc_monetization"] = "Self-use"
    fi["itc_energy_community"] = True
    fi["merchant_curve"] = [40.0 + i for i in range(30)]
    fi["land_purchase"] = 2_000_000.0
    fi["macrs_bonus_pct"] = 40.0
    return p


def _with(**kw):
    p = sample_project()
    p["finance_inputs"].update(kw)
    return p


TE = "Tax equity partnership flip"


def _ptc_transfer():
    return _with(pv_credit_type="PTC", tax_structure="Transfer")


def _itc_te():
    return _with(pv_credit_type="ITC", tax_structure=TE)


def _ptc_te():
    return _with(pv_credit_type="PTC", tax_structure=TE)


def _none_sl():
    return _with(incentive_regime="None", depreciation_method="Straight-line (years)",
                 depreciation_years=20, currency="EUR")


def _te_need_cap():
    return _with(tax_structure=TE, pv_credit_type="PTC", te_max_pct_of_cost=95.0,
                 te_target_irr_pct=3.0)


BOTH = "Both (OpCo senior + HoldCo back-leverage)"


def _bl_te_ptc():
    return _with(pv_credit_type="PTC", tax_structure=TE, debt_structure="HoldCo back-leverage")


def _te_dro_buyout():
    return _with(tax_structure=TE, debt_structure="HoldCo back-leverage", te_buyout=True)


def _te_fixed_ineligible():
    return _with(tax_structure=TE, te_flip_mode="Fixed year", te_flip_year=7,
                 solar_construction_started=False, cod_year=2029)


def _both():
    return _with(debt_structure=BOTH)


def _conv_bridge():
    return _with(construction_takeout="Term conversion", itc_bridge=True)


def _backended():
    return _with(equity_funding="Back-ended (LC-backed)")


def _merchant_sweep():
    return _with(revenue_mode="Merchant only", bess_revenue_mode="Merchant arbitrage",
                 cash_sweep_pct_merchant=50.0, merchant_haircut_pct=10.0)


def _tenor_tv():
    return _with(tenor_within_ppa=True, ppa_term_yrs=15, terminal_value_multiple=5.0,
                 decom_cost=4_000_000.0)


QTY = {"units": 2400, "unit_label": "trackers", "modules": 201600, "piles": 34800, "power_blocks": 23,
       "inverter_mwac": 4.0, "road_km": 10.2, "dc_cable_km": 460.0, "mv_cable_km": 21.0, "fence_km": 5.1}


def _qty_capex():
    p = sample_project()
    p["design"]["quantities"] = dict(QTY)
    return p


def _qty_capex_fixed_te():
    p = _qty_capex()
    p["design"]["technology"] = "Fixed tilt"
    p["finance_inputs"].update(tax_structure=TE)
    return p


VARIANTS = {
    "sample": _sample,
    "no_storage": _no_storage,
    "merchant_only": _merchant_only,
    "fixed_tilt": _fixed_tilt,
    "zero_debt": _zero_debt,
    "self_use_curve": _self_use_curve,
    "ptc_transfer": _ptc_transfer,
    "te_need_cap": _te_need_cap,
    "itc_te": _itc_te,
    "ptc_te": _ptc_te,
    "none_sl": _none_sl,
    "bl_te_ptc": _bl_te_ptc,
    "te_dro_buyout": _te_dro_buyout,
    "te_fixed_ineligible": _te_fixed_ineligible,
    "both": _both,
    "conv_bridge": _conv_bridge,
    "backended": _backended,
    "merchant_sweep": _merchant_sweep,
    "tenor_tv": _tenor_tv,
    "qty_capex": _qty_capex,
    "qty_capex_fixed_te": _qty_capex_fixed_te,
}


def _check_invariants(out):
    s, df = out["summary"], out["annual"]
    su = s["sources_uses"]
    assert su["sources"]["Total"] == pytest.approx(su["uses"]["Total"], rel=1e-9)
    assert s["sponsor_equity"] >= 0
    assert s["term_debt"] <= min(s["debt_by_p50"], s["debt_by_p99"]) + 1e-6
    # loan fully repaid by end of tenor
    assert abs(df["debt_balance"].iloc[-1]) < 1.0
    assert len(df) == sample_project()["finance_inputs"]["project_life_yrs"]
    for col in ["year", "energy_mwh", "pv_revenue", "bess_revenue", "total_revenue", "opex",
                "ebitda", "cfads", "debt_service", "interest", "principal", "debt_balance",
                "dscr", "tax", "equity_cf", "unlevered_cf"]:
        assert col in df.columns
    for k in ["total_capex", "capex_breakdown", "idc", "construction_loan_amount", "term_debt",
              "debt_by_p50", "debt_by_p99", "sponsor_equity", "itc_amount", "itc_proceeds",
              "gearing_pct", "min_dscr", "avg_dscr", "project_irr_pre_tax",
              "project_irr_after_tax", "equity_irr", "equity_npv", "lcoe_mwh",
              "year1_revenue", "year1_ebitda"]:
        assert k in s


# --------------------------------------------------------------------------------------
# Python model
# --------------------------------------------------------------------------------------
def test_sample_project():
    out = run_finance(sample_project())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    # capex: PV (1.05+0.08)*80e6 + BESS 280*120e3 + IC 3e6 + 1.5e6*2.4, +9% soft costs
    hard = 1.13 * 80e6 + 280 * 120_000 + 3e6 + 1.5e6 * 2.4
    assert s["total_capex"] == pytest.approx(hard * 1.09)
    # year-1 revenue = P50 energy x PPA + BESS toll
    assert s["year1_revenue"] == pytest.approx(172_000 * 55 + 9 * 30_000 * 12)
    assert s["idc"] > 0 and s["construction_loan_amount"] > s["idc"]
    assert s["itc_amount"] == pytest.approx(0.30 * 0.95 * s["total_capex"])
    assert s["itc_proceeds"] == pytest.approx(0.92 * s["itc_amount"])
    # P50 sculpt binds -> DSCR on P50 equals the target in every debt year
    assert s["debt_binding_constraint"] == "P50 DSCR"
    assert s["min_dscr"] == pytest.approx(1.30, abs=1e-9)
    assert 0.05 < s["equity_irr"] < 0.25
    assert s["project_irr_after_tax"] > s["project_irr_pre_tax"]
    assert df["energy_mwh"].iloc[1] == pytest.approx(172_000 * 0.995)


def test_cases_order():
    irrs = [run_finance(sample_project(), c)["summary"]["equity_irr"]
            for c in ("P50", "P75", "P90", "P99")]
    assert irrs == sorted(irrs, reverse=True)
    p90 = run_finance(sample_project(), "P90")["summary"]
    assert p90["min_dscr"] < 1.30
    # debt sizing does not depend on the operating case
    assert p90["term_debt"] == pytest.approx(run_finance(sample_project())["summary"]["term_debt"])


def test_storage_disabled():
    base = run_finance(sample_project())["summary"]
    out = run_finance(_no_storage())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["capex_breakdown"]["bess"] == 0
    assert (df["bess_revenue"] == 0).all()
    assert (df["bess_om"] == 0).all() and (df["bess_augmentation"] == 0).all()
    assert s["total_capex"] < base["total_capex"]
    assert s["year1_revenue"] == pytest.approx(172_000 * 55)


def test_merchant_only():
    out = run_finance(_merchant_only())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert (df["ppa_flag"] == 0).all()
    assert (df["bess_toll_revenue"] == 0).all()
    y1_pv = 172_000 * (42 + 3)  # merchant + REC
    y1_bess = 120 * 330 * 0.86 * 45
    assert s["year1_revenue"] == pytest.approx(y1_pv + y1_bess)


def test_fixed_tilt():
    base = run_finance(sample_project())["summary"]
    s = run_finance(_fixed_tilt())["summary"]
    assert s["capex_breakdown"]["tracker_adder"] == 0
    assert base["total_capex"] - s["total_capex"] == pytest.approx(0.08 * 80e6 * 1.09)


def test_zero_debt():
    out = run_finance(_zero_debt())
    s, df = out["summary"], out["annual"]
    assert s["term_debt"] == 0
    assert s["min_dscr"] is None and s["avg_dscr"] is None
    assert (df["debt_service"] == 0).all()
    assert s["equity_irr"] is not None
    assert s["sponsor_equity"] == pytest.approx(s["total_project_cost"] - s["itc_proceeds"])


def test_self_use_and_merchant_curve():
    out = run_finance(_self_use_curve())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["itc_proceeds"] == 0
    assert s["itc_rate"] == pytest.approx(0.40)
    assert df["tax"].iloc[0] < -s["itc_amount"] * 0.99   # ITC lands in year 1
    assert df["merchant_price_mwh"].iloc[24] == pytest.approx(64.0)   # curve value, year 25
    assert (df["land_lease"] == 0).all()


def test_ptc_transfer():
    base = run_finance(sample_project())["summary"]
    out = run_finance(_ptc_transfer())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["credit_type"] == "PTC + ITC (BESS)"
    # ITC only on BESS-allocated capex: 280 x 120,000 x (1 + 4% + 5%)
    assert s["itc_amount"] == pytest.approx(0.30 * 0.95 * 280 * 120_000 * 1.09)
    assert df["ptc"].iloc[0] == pytest.approx(172_000 * 27.5)
    assert df["ptc"].iloc[1] == pytest.approx(172_000 * 0.995 * 27.5 * 1.02)
    assert (df["ptc"].iloc[10:] == 0).all()
    assert s["ptc_total_nominal"] == pytest.approx(df["ptc"].sum())
    assert df["ptc_proceeds"].iloc[0] == pytest.approx(0.95 * df["ptc"].iloc[0])
    assert s["depreciable_basis"] > base["depreciable_basis"]   # smaller ITC haircut
    assert s["term_debt"] == pytest.approx(base["term_debt"])   # sizing on CFADS only
    assert s["te_investment"] == 0 and s["te_irr"] is None


def test_ptc_adders():
    s0 = run_finance(_ptc_transfer())["annual"]["ptc"].iloc[0]
    p = _ptc_transfer()
    p["finance_inputs"].update(itc_energy_community=True, itc_domestic_content=True)
    out = run_finance(p)
    assert out["annual"]["ptc"].iloc[0] == pytest.approx(s0 * 1.2)
    assert out["summary"]["itc_rate"] == pytest.approx(0.50)


def test_itc_tax_equity():
    out = run_finance(_itc_te())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["tax_structure"] == TE and s["itc_proceeds"] == 0
    # yield-based flip at the target year, at exactly the target IRR; life IRR above it
    assert s["te_flip_target_year"] == 6 and s["te_flip_year"] == 6
    assert s["te_flip_irr"] == pytest.approx(0.07, abs=1e-6)
    # OpCo debt: the TE's deficit is backed by minimum gain, which is charged back to it as
    # income after the flip as the debt amortizes (phantom income) -> life IRR below the flip IRR
    assert s["te_irr"] < s["te_flip_irr"]
    assert any("minimum-gain chargeback" in w for w in s["warnings"])
    assert s["te_investment"] > 0.99 * s["itc_amount"] / 1.07   # at least the ITC
    assert s["sponsor_equity"] == pytest.approx(
        s["total_project_cost"] - s["term_debt"] - s["te_investment"])
    assert df["te_tax_alloc"].iloc[0] == pytest.approx(0.99)
    assert df["te_tax_alloc"].iloc[6] == pytest.approx(0.05)
    assert df["te_cash_alloc"].iloc[0] == pytest.approx(0.10)
    assert s["sponsor_equity_irr"] == s["equity_irr"]
    # capital account roll-forward: opening investment - cash - 50% ITC + allocated income
    ca = df["te_capital_account"]
    assert ca.iloc[0] == pytest.approx(s["te_investment"] - df["te_cash"].iloc[0]
                                       - 0.5 * 0.99 * s["itc_amount"] + df["te_income"].iloc[0])
    for i in range(1, 8):
        assert ca.iloc[i] == pytest.approx(ca.iloc[i - 1] - df["te_cash"].iloc[i]
                                           - df["te_itc_adjustment"].iloc[i] + df["te_income"].iloc[i])
    # with OpCo debt the deficit is covered by minimum gain: no loss reallocation
    assert s["te_losses_reallocated"] == pytest.approx(0.0)
    assert (ca.iloc[:6] + df["minimum_gain"].iloc[:6] * 0.99 + s["te_dro_limit"] >= -1e-3).all()
    # sponsor pays tax on what the TE is not allocated
    assert df["sponsor_tax_pre_bl"].iloc[2] == pytest.approx(
        0.25 * (df["taxable_income"].iloc[2] - df["te_income"].iloc[2])
        - 0.01 * df["credits_used"].iloc[2])


def test_ptc_tax_equity():
    out = run_finance(_ptc_te())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["te_flip_year"] == 10                  # auto target = PTC term
    assert df["te_credits"].iloc[1] == pytest.approx(0.99 * df["ptc"].iloc[1])
    # sample: TE sized at its target IRR
    assert s["te_binding_constraint"] == "Target-IRR NPV"
    assert s["te_flip_irr"] == pytest.approx(0.07, abs=1e-6)
    # a tighter cap binds -> TE reaches its target early; flips at the target year above target
    p = _ptc_te()
    p["finance_inputs"]["te_max_pct_of_cost"] = 30.0
    s2 = run_finance(p)["summary"]
    assert s2["te_binding_constraint"] == "Max % of project cost"
    assert s2["te_investment"] == pytest.approx(0.30 * s2["uses_before_bl_fee"])
    assert s2["te_flip_year"] == 10 and s2["te_flip_irr"] > 0.07
    assert any("Tax equity investment limited" in w for w in s2["warnings"])
    # fixed-year mode: explicit flip year is used as is
    p = _ptc_te()
    p["finance_inputs"].update(te_flip_year=8, te_flip_mode="Fixed year")
    s3 = run_finance(p)["summary"]
    assert s3["te_flip_year"] == 8 and s3["te_flip_irr"] == pytest.approx(0.07, abs=1e-6)


def test_tax_equity_dro_reallocation_and_chargeback():
    # no OpCo debt -> no minimum gain: losses beyond capital + DRO go to the sponsor
    p = _with(tax_structure=TE, debt_structure="HoldCo back-leverage")
    out = run_finance(p)
    s, df = out["summary"], out["annual"]
    assert s["te_losses_reallocated"] > 0 and s["te_dro_binding_years"] > 0
    assert s["te_dro_peak_used"] <= s["te_dro_limit"] + 1e-3
    assert any("reallocated to the sponsor" in w for w in s["warnings"])
    # sizing accounts for the limit: the TE still flips on time at its target
    assert s["te_flip_year"] == 6 and s["te_flip_irr"] == pytest.approx(0.07, abs=2e-4)
    # reallocated losses are charged back out of later income first
    assert df["te_chargeback"].sum() > 0
    bal = df["te_realloc_balance"]
    assert bal.iloc[-1] == pytest.approx(df["te_loss_reallocated"].sum() - df["te_chargeback"].sum())
    # a larger DRO absorbs more losses and supports a larger investment
    p2 = _with(tax_structure=TE, debt_structure="HoldCo back-leverage", te_dro_pct=60.0)
    s2 = run_finance(p2)["summary"]
    assert s2["te_losses_reallocated"] < s["te_losses_reallocated"]
    assert s2["te_investment"] > s["te_investment"]


def test_tax_equity_buyout():
    base = run_finance(_itc_te())
    p = _itc_te()
    p["finance_inputs"]["te_buyout"] = True
    out = run_finance(p)
    s, df = out["summary"], out["annual"]
    assert s["te_buyout_price"] > 0
    assert df["te_buyout"].iloc[6] == pytest.approx(s["te_buyout_price"])   # first post-flip year
    assert (df["te_tax_alloc"].iloc[6:] == 0).all() and (df["te_cash_alloc"].iloc[6:] == 0).all()
    assert df["equity_cf"].iloc[6] < base["annual"]["equity_cf"].iloc[6]
    # no allocations after the TE exits, so no post-flip minimum-gain chargeback to it
    assert (df["te_income"].iloc[6:] == 0).all()
    assert s["te_irr"] > base["summary"]["te_irr"]


def test_solar_credit_eligibility_obbba():
    p = _with(solar_construction_started=False, cod_year=2029)
    s = run_finance(p)["summary"]
    assert s["pv_credits_eligible"] is False and s["credit_type"] == "ITC (BESS only)"
    assert s["itc_amount"] == pytest.approx(0.30 * 0.95 * 280 * 120_000 * 1.09)
    assert any("OBBBA" in w for w in s["warnings"])
    # placed in service by end-2027 (COD 2028) keeps the PV credit
    assert run_finance(_with(solar_construction_started=False, cod_year=2028))["summary"][
        "pv_credits_eligible"] is True
    s = run_finance(_with(solar_construction_started=False, cod_year=2030,
                          pv_credit_type="PTC"))["summary"]
    assert s["ptc_total_nominal"] == 0


def test_tax_equity_senior_debt_and_equity_floor():
    base = run_finance(sample_project())["summary"]
    out = run_finance(_itc_te())
    s, df = out["summary"], out["annual"]
    # project-level debt is senior to tax equity: same sizing as without TE
    assert s["term_debt"] == pytest.approx(base["term_debt"])
    assert s["min_dscr"] == pytest.approx(1.30)
    assert df["te_cash"].iloc[0] == pytest.approx(0.10 * df["cad"].iloc[0])
    assert df["cad"].iloc[0] == pytest.approx(
        df["cfads"].iloc[0] - df["debt_service"].iloc[0] + df["reserve_interest"].iloc[0])
    # an aggressive TE (low target, high cap) is limited by the funding need: equity floors at 0
    out = run_finance(_te_need_cap())
    s = out["summary"]
    assert s["te_binding_constraint"] == "Remaining funding need"
    assert s["sponsor_equity"] == pytest.approx(0.0, abs=1e-3)
    assert s["sponsor_equity"] >= -1e-6
    assert any("Sponsor equity is" in w for w in s["warnings"])


def test_warnings_empty_for_sample():
    assert run_finance(sample_project())["summary"]["warnings"] == []


def test_no_incentives_straight_line():
    out = run_finance(_none_sl())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["credit_type"] == "None"
    assert s["itc_amount"] == 0 and s["ptc_total_nominal"] == 0 and s["itc_proceeds"] == 0
    assert df["depreciation"].iloc[0] == pytest.approx(s["depreciable_basis"] / 20)
    assert df["depreciation"].iloc[19] == pytest.approx(s["depreciable_basis"] / 20)
    assert df["depreciation"].iloc[20] == 0
    assert s["currency"] == "EUR"
    assert s["equity_irr"] < run_finance(sample_project())["summary"]["equity_irr"]


def test_legacy_itc_monetization_self_use():
    p = sample_project()
    p["finance_inputs"]["itc_monetization"] = "Self-use"
    assert run_finance(p)["summary"]["tax_structure"] == "Self-use"
    p["finance_inputs"].pop("tax_structure")
    assert run_finance(p)["summary"]["tax_structure"] == "Self-use"


# --------------------------------------------------------------------------------------
# Round 3: debt structures, construction financing, reserves, valuation
# --------------------------------------------------------------------------------------
def test_holdco_back_leverage_with_te_and_ptc():
    out = run_finance(_bl_te_ptc())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["term_debt"] == 0 and s["dsra_amount"] == 0
    assert s["bl_amount"] > 0 and s["te_investment"] > 0
    assert s["sponsor_equity"] == pytest.approx(
        s["total_project_cost"] - s["te_investment"] - s["bl_amount"])
    assert s["bl_fee"] == pytest.approx(0.02 * s["bl_amount"])
    # sized on sponsor distributions after the TE cash share; actual coverage >= target
    assert df["bl_cfads_p50"].iloc[0] == pytest.approx(0.90 * df["lender_cfads_p50"].iloc[0])
    assert s["bl_min_dscr"] >= 1.40 - 1e-9
    assert abs(df["bl_balance"].iloc[14]) < 1.0           # 15-year tenor
    assert s["bl_irr_effect"] == pytest.approx(s["equity_irr"] - s["equity_irr_pre_bl"])
    assert s["equity_irr"] > s["equity_irr_pre_bl"]
    assert s["capital_structure"]["HoldCo back-leverage"]["amount"] == s["bl_amount"]


def test_both_opco_and_holdco():
    base = run_finance(sample_project())["summary"]
    out = run_finance(_both())
    s = out["summary"]
    _check_invariants(out)
    assert s["term_debt"] == pytest.approx(base["term_debt"])
    assert s["bl_amount"] > 0
    assert sum(v["amount"] for v in s["capital_structure"].values()) == \
        pytest.approx(s["total_project_cost"])
    assert sum(v["pct"] for v in s["capital_structure"].values()) == pytest.approx(100.0)
    with pytest.raises(ValueError):
        run_finance(_with(debt_structure="Mezzanine"))


def test_term_conversion_and_itc_bridge():
    base = run_finance(sample_project())["summary"]
    s = run_finance(_conv_bridge())["summary"]
    assert s["bridge_amount"] == pytest.approx(base["itc_proceeds"])
    assert s["bridge_interest"] > 0
    assert s["idc"] == pytest.approx(base["idc"] + s["bridge_interest"])
    assert s["conversion_fee"] == pytest.approx(0.005 * s["term_debt"])
    # conversion caps the term loan at the construction loan balance
    p = _with(construction_takeout="Term conversion", construction_loan_pct=50.0, max_gearing_pct=90.0)
    s2 = run_finance(p)["summary"]
    assert s2["debt_binding_constraint"] == "Construction loan balance"
    assert s2["term_debt"] == pytest.approx(s2["construction_loan_amount"])


def test_equity_funding_timing():
    idc = {m: run_finance(_with(equity_funding=m))["summary"]
           for m in ("Upfront (pro-rata)", "Equity first", "Back-ended (LC-backed)")}
    assert idc["Equity first"]["idc"] < idc["Upfront (pro-rata)"]["idc"] < \
        idc["Back-ended (LC-backed)"]["idc"]
    assert idc["Upfront (pro-rata)"]["equity_lc_fee"] == 0
    s = idc["Back-ended (LC-backed)"]
    assert s["equity_lc_fee"] == pytest.approx(0.015 * 0.20 * s["total_capex"] * 12 / 12)
    assert s["construction_loan_commitment"] == pytest.approx(s["total_capex"])
    cons = run_finance(_with(equity_funding="Equity first"))["construction"]
    assert cons["equity_share"].sum() == pytest.approx(0.20 * s["total_capex"])
    assert cons["loan_draw"].iloc[0] == 0


def test_reserves():
    out = run_finance(sample_project())
    s, df = out["summary"], out["annual"]
    assert s["dsra_amount"] == pytest.approx(0.5 * df["debt_service"].iloc[0])
    assert s["om_reserve_amount"] == pytest.approx(0.25 * df["opex"].iloc[0])
    assert df["reserve_release"].iloc[17] == pytest.approx(s["dsra_amount"])   # 18-yr tenor
    assert df["reserve_release"].iloc[-1] == pytest.approx(s["om_reserve_amount"])
    assert df["reserve_interest"].iloc[0] == pytest.approx(
        0.03 * (s["dsra_amount"] + s["om_reserve_amount"]))
    # no reserves + single DSCR reproduces the round-2 sample results
    s0 = run_finance(_with(dsra_months=0, om_reserve_months=0, dscr_merchant=1.30))["summary"]
    assert s0["term_debt"] == pytest.approx(78_481_052.91, rel=1e-8)
    assert s0["equity_irr"] == pytest.approx(0.1257635, abs=1e-6)


def test_merchant_dscr_split_and_haircut():
    base = run_finance(sample_project())["summary"]
    flat = run_finance(_with(dscr_merchant=1.30))["summary"]
    cut = run_finance(_with(merchant_haircut_pct=20.0))["summary"]
    assert flat["term_debt"] > base["term_debt"] > cut["term_debt"]
    out = run_finance(_with(revenue_mode="Merchant only"))
    df = out["annual"]
    m = df["lender_merchant_share_p50"].iloc[0]
    assert m == pytest.approx(1 - 3_240_000 / df["total_revenue"].iloc[0])  # toll is contracted
    assert df["target_ds_p50"].iloc[0] == pytest.approx(
        df["lender_cfads_p50"].iloc[0] * ((1 - m) / 1.30 + m / 2.00))
    alias = run_finance(_with(dscr_contracted=1.40))["summary"]
    assert alias["term_debt"] < base["term_debt"]


def test_cash_sweep_and_lockup():
    out = run_finance(_merchant_sweep())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["cash_sweep_total"] > 0
    assert (df["debt_balance"] >= -1e-6).all()
    no_sweep = run_finance(_with(revenue_mode="Merchant only", bess_revenue_mode="Merchant arbitrage",
                                 merchant_haircut_pct=10.0))["annual"]
    assert df["interest"].sum() < no_sweep["interest"].sum()
    s2 = run_finance(_with(dscr_target_p50=1.05, dscr_merchant=1.05), "P90")["summary"]
    assert s2["lockup_years"] > 0
    assert any("lock-up" in w for w in s2["warnings"])


def test_tenor_within_ppa_and_terminal_value():
    out = run_finance(_tenor_tv())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["opco_tenor_yrs"] == 15
    assert (df["debt_service"].iloc[15:] == 0).all()
    tv = 5.0 * df["ebitda"].iloc[-1] - 4_000_000.0
    assert s["terminal_value"] == pytest.approx(tv)
    assert df["unlevered_cf"].iloc[-1] == pytest.approx(df["ebitda"].iloc[-1] + tv)


def test_valuation_and_coverage_ratios():
    s = run_finance(sample_project())["summary"]
    assert s["project_value"] == pytest.approx(s["npv_contracted"] + s["npv_merchant"])
    assert 0.07 < s["blended_discount_rate"] < 0.10
    assert s["llcr"] >= s["min_dscr"] - 1e-9
    assert s["plcr"] > s["llcr"]
    assert s["min_dscr_p99"] < s["min_dscr_p90"] < s["min_dscr_p50"]


def test_sensitivity_table():
    from core.finance import sensitivity_table
    t = sensitivity_table(sample_project())
    base = run_finance(sample_project())["summary"]["equity_irr"]
    assert t["irr"][1][1] == pytest.approx(base)
    assert t["irr"][0][1] < t["irr"][1][1] < t["irr"][2][1]      # higher PPA -> higher IRR
    assert t["irr"][1][0] > t["irr"][1][1] > t["irr"][1][2]      # higher capex -> lower IRR


def test_bad_case():
    with pytest.raises(ValueError):
        run_finance(sample_project(), "P95")


# --------------------------------------------------------------------------------------
# Excel workbook vs Python reconciliation
# --------------------------------------------------------------------------------------
SOFFICE = shutil.which("soffice") or ("/usr/bin/soffice" if os.path.exists("/usr/bin/soffice") else None)
ERRORS = ("#REF!", "#VALUE!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")

# summary key -> workbook range name
XL_NAMES = {
    "total_capex": "capex_total", "idc": "idc", "construction_loan_amount": "cons_loan_cod",
    "term_debt": "term_debt", "debt_by_p50": "debt_p50", "debt_by_p99": "debt_p99",
    "sponsor_equity": "sponsor_equity", "itc_amount": "itc_amount",
    "itc_proceeds": "itc_proceeds", "equity_irr": "equity_irr", "equity_npv": "equity_npv",
    "project_irr_pre_tax": "project_irr_pre_tax", "project_irr_after_tax": "project_irr_after_tax",
    "min_dscr": "min_dscr", "avg_dscr": "avg_dscr", "lcoe_mwh": "lcoe_mwh",
    "year1_revenue": "year1_revenue", "year1_ebitda": "year1_ebitda",
    "ptc_total_nominal": "ptc_total", "te_investment": "te_investment", "te_irr": "te_irr",
    "te_flip_year": "te_flip_actual", "te_flip_irr": "te_flip_irr", "te_npv_at_target": "te_npv_target",
    "te_dro_peak_used": "te_dro_peak", "te_losses_reallocated": "te_loss_realloc",
    "te_dro_binding_years": "te_dro_years", "te_buyout_price": "te_buyout_price",
    "te_capital_deficit_peak": "te_deficit_peak",
    "te_binding_constraint": "te_binding", "credit_type": "credit_type",
    "bridge_interest": "bridge_interest", "equity_lc_fee": "lc_fee", "term_debt_fee": "debt_fee",
    "dsra_amount": "dsra_amt", "om_reserve_amount": "om_reserve_amt",
    "total_project_cost": "total_uses", "debt_binding_constraint": "debt_binding",
    "bl_amount": "bl_amount", "bl_binding_constraint": "bl_binding", "bl_min_dscr": "bl_min_dscr",
    "bl_avg_dscr": "bl_avg_dscr", "bl_llcr": "bl_llcr", "sponsor_equity_pre_bl": "sponsor_equity_pre_bl",
    "equity_irr_pre_bl": "equity_irr_pre_bl", "bl_irr_effect": "bl_irr_effect",
    "min_dscr_p50": "min_dscr_p50", "avg_dscr_p50": "avg_dscr_p50", "min_dscr_p90": "min_dscr_p90",
    "min_dscr_p99": "min_dscr_p99", "avg_dscr_p99": "avg_dscr_p99", "llcr": "llcr", "plcr": "plcr",
    "lockup_years": "lockup_years", "cash_sweep_total": "sweep_total",
    "npv_contracted": "npv_contracted", "npv_merchant": "npv_merchant",
    "project_value": "project_value", "blended_discount_rate": "blended_discount_rate",
    "terminal_value": "terminal_total",
}


def _recalc(src: str, outdir: str) -> str:
    """Open + recalculate + save with LibreOffice headless; returns recalculated path."""
    env = dict(os.environ, HOME=outdir)  # isolated LibreOffice profile
    subprocess.run([SOFFICE, "--headless", "--calc", "--convert-to", "xlsx", "--outdir",
                    outdir, src], check=True, capture_output=True, timeout=180, env=env)
    return os.path.join(outdir, os.path.basename(src))


def _named_value(wb, name):
    (sheet, ref), = list(wb.defined_names[name].destinations)
    return wb[sheet][ref.replace("$", "")].value


@pytest.mark.skipif(SOFFICE is None, reason="LibreOffice (soffice) not installed")
@pytest.mark.parametrize("variant,case", [
    ("sample", "P50"), ("sample", "P90"), ("no_storage", "P50"), ("merchant_only", "P50"),
    ("fixed_tilt", "P50"), ("zero_debt", "P50"), ("self_use_curve", "P75"),
    ("ptc_transfer", "P50"), ("itc_te", "P50"), ("ptc_te", "P90"), ("none_sl", "P50"),
    ("te_need_cap", "P50"), ("bl_te_ptc", "P50"), ("conv_bridge", "P50"),
    ("merchant_sweep", "P50"), ("both", "P90"), ("backended", "P50"), ("tenor_tv", "P50"),
    ("te_dro_buyout", "P50"), ("te_fixed_ineligible", "P50"), ("qty_capex", "P50"),
    ("qty_capex_fixed_te", "P90"),
])
def test_excel_matches_python(tmp_path, variant, case):
    from openpyxl import load_workbook
    from core.excel_model import build_workbook

    project = VARIANTS[variant]()
    src_dir, out_dir = tmp_path / "src", tmp_path / "out"
    src_dir.mkdir(), out_dir.mkdir()
    src = build_workbook(project, str(src_dir / f"{variant}.xlsx"), case=case)

    # formulas, not values, in the written file
    wbf = load_workbook(src)
    assert wbf["Summary"]["F7"].value == "=equity_irr"
    n_formulas = sum(1 for ws in wbf.worksheets for row in ws.iter_rows() for c in row
                     if isinstance(c.value, str) and c.value.startswith("="))
    assert n_formulas > 3000

    calc = _recalc(src, str(out_dir))
    wb = load_workbook(calc, data_only=True)
    errors = [f"{ws.title}!{c.coordinate}={c.value}"
              for ws in wb.worksheets for row in ws.iter_rows() for c in row
              if isinstance(c.value, str) and c.value.startswith(ERRORS)]
    assert not errors, errors[:20]
    assert set(wb.sheetnames) >= {"Summary", "Inputs", "Capex", "Construction", "Debt",
                                  "BackLeverage", "CashFlow", "TaxEquity", "Assumptions"}

    s = run_finance(project, case)["summary"]
    for key, name in XL_NAMES.items():
        py, xl = s[key], _named_value(wb, name)
        if isinstance(py, str):
            assert xl == py, (key, py, xl)
            continue
        if py is None or (isinstance(py, float) and math.isnan(py)):
            assert xl in ("n/a", None, ""), (key, xl)
            continue
        assert isinstance(xl, (int, float)), (key, xl)
        assert xl == pytest.approx(py, rel=1e-3, abs=1e-4), (key, py, xl)


def test_quantity_build_up_capex():
    from core.finance import capex_breakdown, pv_build_up
    base, q = sample_project(), _qty_capex()
    assert pv_build_up(base) == {}                     # no quantities -> $/Wdc method
    bu = pv_build_up(q)
    cb = capex_breakdown(q)
    assert cb["pv_epc"] == pytest.approx(sum(bu.values())) and cb["tracker_adder"] == 0
    w = q["design"]["mwdc"] * 1e6
    assert bu["Piles"] == pytest.approx(300.0 * QTY["piles"])
    assert bu["Inverters / MV skids"] == pytest.approx(0.06 * 23 * 4e6)
    assert 0.85 < cb["pv_epc"] / w < 1.35               # lands in the all-in benchmark range
    # more piles / roads -> more capex; switching the method off restores $/Wdc pricing
    q2 = _qty_capex(); q2["design"]["quantities"]["piles"] *= 2
    assert capex_breakdown(q2)["pv_epc"] > cb["pv_epc"]
    q3 = _qty_capex(); q3["finance_inputs"]["capex_method"] = "$/Wdc all-in"
    assert capex_breakdown(q3)["pv_epc"] == pytest.approx(capex_breakdown(base)["pv_epc"])
