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
    assert s["te_flip_year"] == 6
    assert s["te_irr"] == pytest.approx(0.07, abs=1e-6)
    assert s["te_investment"] > 0.99 * s["itc_amount"] / 1.07   # at least the ITC
    assert s["sponsor_equity"] == pytest.approx(
        s["total_project_cost"] - s["term_debt"] - s["te_investment"])
    assert df["te_tax_alloc"].iloc[0] == pytest.approx(0.99)
    assert df["te_tax_alloc"].iloc[6] == pytest.approx(0.05)
    assert df["te_cash_alloc"].iloc[0] == pytest.approx(0.10)
    assert s["sponsor_equity_irr"] == s["equity_irr"]


def test_ptc_tax_equity():
    out = run_finance(_ptc_te())
    s, df = out["summary"], out["annual"]
    _check_invariants(out)
    assert s["te_flip_year"] == 11
    assert df["te_credits"].iloc[1] == pytest.approx(0.99 * df["ptc"].iloc[1])
    # sample: the 45%-of-cost cap binds, so TE earns more than its target
    assert s["te_binding_constraint"] == "Max % of project cost"
    assert s["te_investment"] == pytest.approx(0.45 * s["total_project_cost"])
    assert s["te_irr"] > 0.07
    assert any("Tax equity investment limited" in w for w in s["warnings"])
    # lift the cap -> TE sized at its target IRR
    p = _ptc_te()
    p["finance_inputs"]["te_max_pct_of_cost"] = 100.0
    s2 = run_finance(p)["summary"]
    assert s2["te_binding_constraint"] == "Target-IRR NPV"
    assert s2["te_irr"] == pytest.approx(0.07, abs=1e-6)
    # explicit flip year overrides the auto default
    p = _ptc_te()
    p["finance_inputs"]["te_flip_year"] = 8
    assert run_finance(p)["summary"]["te_flip_year"] == 8


def test_tax_equity_backleverage_and_equity_floor():
    base = run_finance(sample_project())["summary"]
    out = run_finance(_itc_te())
    s, df = out["summary"], out["annual"]
    # debt is back-leverage behind TE: sized on (1 - TE cash share) x CFADS
    assert s["term_debt"] < base["term_debt"]
    assert df["lender_cfads_share"].iloc[0] == pytest.approx(0.90)
    assert s["min_dscr"] == pytest.approx(1.30)
    assert df["dscr"].iloc[0] == pytest.approx(0.9 * df["cfads"].iloc[0] / df["debt_service"].iloc[0])
    assert df["te_cash"].iloc[0] == pytest.approx(0.10 * df["cfads"].iloc[0])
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
    "te_binding_constraint": "te_binding", "credit_type": "credit_type",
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
    ("te_need_cap", "P50"),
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
    assert wbf["Summary"]["E7"].value == "=equity_irr"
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
                                  "CashFlow", "Assumptions"}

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
