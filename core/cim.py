"""Confidential Information Memorandum (CIM) generator.

Builds an investor-facing teaser + project overview from the shared ``project`` dict
(see ``core.schema.sample_project``) and an optional finance result
(``core.finance.run_finance`` -> ``{"annual": DataFrame, "summary": dict}``).

Public API
----------
- ``render_site_png(project, path, rows_lonlat=None) -> str``
- ``build_cim_pdf(project, fin, path, site_png=None) -> str``   (reportlab)
- ``build_cim_docx(project, fin, path, site_png=None) -> str``  (python-docx)

Everything degrades gracefully: missing keys print "n/a", ``fin=None`` drops the
finance-dependent charts and shows "n/a" in the financial tables.
"""
from __future__ import annotations

import datetime as _dt
import math
import os
import tempfile
from typing import Any

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.patches import FancyArrow, Polygon as MplPolygon, Rectangle  # noqa: E402

NA = "n/a"

# Palette ------------------------------------------------------------------------------
NAVY = "#14284B"
NAVY_2 = "#1F3B6B"
TEAL = "#00A39A"          # series 1 (validated categorical set: teal / blue / amber)
BLUE = "#2D5FA8"          # series 2
AMBER = "#D0812A"         # series 3
TEAL_LIGHT = "#E3F4F2"
GRID = "#C9D1DC"
INK = "#1E2430"
INK_MUTED = "#5B6577"
BG_SOFT = "#F3F6FA"


# --------------------------------------------------------------------------------------
# Safe access + formatting
# --------------------------------------------------------------------------------------
def _g(d: Any, *keys, default=None):
    """Nested dict get that never raises."""
    cur = d
    for k in keys:
        if isinstance(cur, dict) and k in cur:
            cur = cur[k]
        else:
            return default
    return default if cur is None else cur


def _num(x) -> float | None:
    try:
        if x is None:
            return None
        v = float(x)
        if math.isnan(v) or math.isinf(v):
            return None
        return v
    except (TypeError, ValueError):
        return None


def _fmt(x, nd=0, suffix="", prefix="") -> str:
    v = _num(x)
    if v is None:
        return NA
    return f"{prefix}{v:,.{nd}f}{suffix}"


def _money(x, nd=1) -> str:
    """$ value -> '$123.4M' / '$1.23B' / '$450k'."""
    v = _num(x)
    if v is None:
        return NA
    a = abs(v)
    sign = "-" if v < 0 else ""
    if a >= 1e9:
        return f"{sign}${a / 1e9:,.2f}B"
    if a >= 1e6:
        return f"{sign}${a / 1e6:,.{nd}f}M"
    if a >= 1e3:
        return f"{sign}${a / 1e3:,.0f}k"
    return f"{sign}${a:,.0f}"


def _pct(x, nd=1) -> str:
    """Percent value. Accepts 0.123 (fraction) or 12.3 (percent)."""
    v = _num(x)
    if v is None:
        return NA
    if abs(v) <= 1.0:
        v *= 100.0
    return f"{v:.{nd}f}%"


def _x(x, nd=2) -> str:
    v = _num(x)
    return NA if v is None else f"{v:.{nd}f}x"


def _summary(fin) -> dict:
    s = _g(fin, "summary", default={})
    return s if isinstance(s, dict) else {}


def _annual_records(fin) -> list[dict]:
    """Return annual cash flows as a list of dicts (works for DataFrame or list)."""
    a = _g(fin, "annual")
    if a is None:
        return []
    try:
        import pandas as pd  # noqa: F401
        if hasattr(a, "to_dict"):
            return list(a.to_dict("records"))
    except Exception:  # pragma: no cover
        pass
    if isinstance(a, list):
        return [r for r in a if isinstance(r, dict)]
    return []


def _title_case_key(k: str) -> str:
    k = str(k).replace("_", " ").strip()
    repl = {"pv": "PV", "bess": "BESS", "epc": "EPC", "idc": "IDC", "itc": "ITC",
            "o&m": "O&M", "poi": "POI", "dev": "Development"}
    words = [repl.get(w.lower(), w.capitalize() if w.islower() else w) for w in k.split()]
    return " ".join(words)


# --------------------------------------------------------------------------------------
# Content model (shared by PDF and DOCX)
# --------------------------------------------------------------------------------------
def _revenue_structure(fi: dict) -> str:
    mode = _g(fi, "revenue_mode", default="")
    if "merchant only" in str(mode).lower():
        return (f"Fully merchant: ${_fmt(_g(fi, 'merchant_price_mwh'), 0)}/MWh yr-1 capture price, "
                f"{_fmt(_g(fi, 'merchant_escalator_pct'), 1)}%/yr escalator")
    if not fi:
        return NA
    return (f"{_fmt(_g(fi, 'ppa_term_yrs'), 0)}-yr PPA at ${_fmt(_g(fi, 'ppa_price_mwh'), 2)}/MWh "
            f"(+{_fmt(_g(fi, 'ppa_escalator_pct'), 1)}%/yr), then merchant tail at "
            f"${_fmt(_g(fi, 'merchant_price_mwh'), 0)}/MWh")


def _bess_revenue(project: dict) -> str:
    st = _g(project, "storage", default={})
    fi = _g(project, "finance_inputs", default={})
    if not _g(st, "enabled", default=False):
        return "No storage"
    mode = str(_g(fi, "bess_revenue_mode", default=""))
    if "toll" in mode.lower() or "capacity" in mode.lower():
        return (f"{_fmt(_g(fi, 'bess_toll_term_yrs'), 0)}-yr tolling / RA at "
                f"${_fmt(_g(fi, 'bess_toll_per_kw_month'), 2)}/kW-mo")
    if mode:
        return (f"Merchant arbitrage, ${_fmt(_g(fi, 'bess_merchant_spread_mwh'), 0)}/MWh avg spread, "
                f"{_fmt(_g(fi, 'bess_cycles_per_yr'), 0)} cycles/yr")
    return NA


def _itc_rate(fi: dict) -> float | None:
    base = _num(_g(fi, "itc_pct"))
    if base is None:
        return None
    if _g(fi, "itc_energy_community", default=False):
        base += 10
    if _g(fi, "itc_domestic_content", default=False):
        base += 10
    return base


def _sources_uses(s: dict):
    """Return (uses_rows, uses_total, sources_rows, sources_total). Rows are (label, value)."""
    su = s.get("sources_uses")
    if isinstance(su, dict) and su.get("uses") and su.get("sources"):
        labels = {"pv_epc": "PV EPC", "tracker_adder": "Tracker adder", "bess": "BESS",
                  "interconnection_fixed": "POI / network upgrades", "gen_tie": "Gen-tie",
                  "development": "Development", "contingency": "Contingency", "land_purchase": "Land"}
        uses = [(labels.get(k, _title_case_key(k)), float(v)) for k, v in (s.get("capex_breakdown") or {}).items()
                if k not in ("hard_costs", "total_capex", "bess_allocated") and _num(v)]
        if not uses:
            uses = [("Capex", float(su["uses"].get("Capex", 0)))]
        uses += [(k, float(v)) for k, v in su["uses"].items() if k not in ("Capex", "Total") and _num(v)]
        sources = [(k, float(v)) for k, v in su["sources"].items() if k != "Total" and _num(v)]
        return uses, sum(v for _, v in uses), sources, sum(v for _, v in sources)
    uses: list[tuple[str, float | None]] = []
    bd = s.get("capex_breakdown")
    if isinstance(bd, dict) and bd:
        for k, v in bd.items():
            if _num(v) is not None and abs(_num(v)) > 0:
                uses.append((_title_case_key(k), _num(v)))
    total_capex = _num(s.get("total_capex"))
    idc = _num(s.get("idc"))
    bd_has_idc = isinstance(bd, dict) and any(
        ("idc" in str(k).lower() or "interest" in str(k).lower()) for k in bd)
    if not uses and total_capex is not None:
        uses.append(("Project capex", total_capex))
    used = sum(v for _, v in uses)
    if idc and not bd_has_idc:
        # Only add IDC as a separate use if total_capex does not already include it.
        if total_capex is None or abs(used + idc - total_capex) < abs(used - total_capex) \
                or total_capex > used + 0.5 * idc:
            uses.append(("Interest during construction & fees", idc))
            used += idc
    if total_capex is not None and total_capex - used > 0.005 * total_capex:
        uses.append(("Financing fees & other", total_capex - used))
        used = total_capex
    uses_total = used if uses else None

    sources: list[tuple[str, float | None]] = []
    for key, label in (("term_debt", "Term debt"),
                       ("itc_proceeds", "ITC transfer proceeds"),
                       ("te_investment", "Tax equity"),
                       ("sponsor_equity", "Sponsor equity")):
        v = _num(s.get(key))
        if v is not None and abs(v) > 0:
            sources.append((label, v))
    sources_total = sum(v for _, v in sources) if sources else None
    return uses, uses_total, sources, sources_total


def _highlights(project: dict, s: dict) -> list[str]:
    d = _g(project, "design", default={})
    p = _g(project, "production", default={})
    st = _g(project, "storage", default={})
    ic = _g(project, "interconnection", default={})
    site = _g(project, "site", default={})
    fi = _g(project, "finance_inputs", default={})
    out: list[str] = []

    sy = _num(_g(p, "specific_yield_kwh_kwp"))
    cf = _num(_g(p, "capacity_factor_ac_pct"))
    if sy or cf:
        txt = "Strong solar resource"
        bits = []
        if sy:
            bits.append(f"{sy:,.0f} kWh/kWp specific yield")
        if cf:
            bits.append(f"{_pct(cf)} AC capacity factor")
        out.append(f"{txt}: {', '.join(bits)} ({_g(p, 'source', default='modelled')}).")

    ms = _num(_g(site, "mean_slope_pct"))
    ba = _num(_g(site, "buildable_acres"))
    ga = _num(_g(site, "gross_acres"))
    if ba and ga:
        terr = f" with {ms:.1f}% mean slope" if ms is not None else ""
        if ms is not None and ms < 3:
            terr = f" on flat terrain ({ms:.1f}% mean slope)"
        out.append(f"{ba:,.0f} buildable of {ga:,.0f} gross acres{terr}; "
                   f"{_g(d, 'technology', default='PV')} layout at {_fmt(_g(d, 'gcr'), 2)} GCR.")

    dist = _num(_g(ic, "distance_mi"))
    if dist is not None:
        kv = _num(_g(ic, "voltage_kv"))
        kvs = f"{kv:.0f} kV " if kv else ""
        qual = "Short " if dist <= 3 else ""
        out.append(f"{qual}{dist:.1f}-mile gen-tie to {_g(ic, 'name', default='nearest POI')} "
                   f"({kvs}{_g(ic, 'kind', default='POI')}).")

    if _g(st, "enabled", default=False):
        out.append(f"Co-located {_fmt(_g(st, 'mw'), 0)} MW / {_fmt(_g(st, 'mwh'), 0)} MWh "
                   f"({_fmt(_g(st, 'duration_h'), 0)}-hour) BESS shifts solar to evening peak; "
                   f"{_bess_revenue(project)}.")

    mode = str(_g(fi, "revenue_mode", default=""))
    if fi and "merchant only" not in mode.lower():
        out.append(f"Contracted revenue: {_fmt(_g(fi, 'ppa_term_yrs'), 0)}-year PPA at "
                   f"${_fmt(_g(fi, 'ppa_price_mwh'), 2)}/MWh underpins term debt.")

    itc = _num(s.get("itc_amount"))
    rate = _itc_rate(fi)
    ptc = _num(s.get("ptc_total_nominal"))
    struct = str(_g(fi, "tax_structure", default="Transfer"))
    if str(_g(fi, "incentive_regime", default="US IRA")) == "None":
        itc = None
    elif ptc:
        out.append(f"PV elects the PTC ({_money(ptc)} nominal over {_fmt(_g(fi, 'ptc_term_yrs'), 0)} years)"
                   f"{'; BESS ITC ' + _money(itc) if itc else ''}, monetized via {struct.lower()}"
                   f"{' (' + _money(s.get('te_investment')) + ' tax equity)' if _num(s.get('te_investment')) else ''}.")
        itc = None
    if itc and _num(s.get("te_investment")):
        out.append(f"{rate:.0f}% ITC worth {_money(itc)} supports a {_money(s.get('te_investment'))} "
                   f"tax equity partnership flip investment.")
        itc = None
    if itc:
        rs = f"{rate:.0f}% " if rate else ""
        out.append(f"{rs}ITC worth {_money(itc)}, monetized via "
                   f"{str(_g(fi, 'itc_monetization', default='transfer')).lower()}"
                   f"{' for ' + _money(s.get('itc_proceeds')) if _num(s.get('itc_proceeds')) else ''}.")

    eirr = _num(s.get("equity_irr"))
    dscr = _num(s.get("min_dscr"))
    if eirr is not None or dscr is not None:
        bits = []
        if eirr is not None:
            bits.append(f"{_pct(eirr)} after-tax equity IRR")
        if dscr is not None:
            bits.append(f"{_x(dscr)} minimum DSCR")
        if _num(s.get("gearing_pct")) is not None:
            bits.append(f"{_pct(s.get('gearing_pct'), 0)} gearing")
        out.append("Screening returns: " + ", ".join(bits) + ".")
    return out[:7]


def _risks(project: dict, s: dict) -> list[tuple[str, str]]:
    fi = _g(project, "finance_inputs", default={})
    ic = _g(project, "interconnection", default={})
    st = _g(project, "storage", default={})
    site = _g(project, "site", default={})
    p = _g(project, "production", default={})
    out: list[tuple[str, str]] = []

    life = _num(_g(fi, "project_life_yrs"))
    term = _num(_g(fi, "ppa_term_yrs"))
    mode = str(_g(fi, "revenue_mode", default=""))
    if "merchant only" in mode.lower():
        out.append(("Fully merchant revenue: energy price risk from COD",
                    "Pursue a PPA or hedge before financing; size debt on a conservative P99 / "
                    "low-price case; storage adds optionality."))
    elif life and term and life > term:
        out.append((f"Merchant tail exposure: {life - term:.0f} of {life:.0f} years uncontracted "
                    f"after the {term:.0f}-yr PPA",
                    "Debt amortizes within the contracted period; tail valued at "
                    f"${_fmt(_g(fi, 'merchant_price_mwh'), 0)}/MWh capture price. Re-contracting "
                    "or storage-shifted sales mitigate."))

    qc = _g(ic, "queue_context")
    out.append(("Interconnection not studied: POI capacity, upgrade costs and queue timing unknown",
                f"{_money(_g(fi, 'interconnection_fixed'))} upgrade placeholder in capex; request "
                "pre-application report and feasibility study early."
                + (f" Queue: {qc}." if qc else "")))

    dist = _num(_g(ic, "distance_mi"))
    if dist is not None and dist > 0:
        out.append((f"Gen-tie: {dist:.1f}-mile route, easements and crossings",
                    f"Budgeted at {_money(_g(fi, 'gen_tie_per_mile'))}/mile; route survey and "
                    "landowner outreach before notice-to-proceed."))

    out.append(("Resource / production uncertainty",
                f"P90 / P99 cases carried (sigma total {_fmt(_g(p, 'sigma_total_pct'), 1)}%); "
                "debt sculpted to P99 DSCR >= "
                f"{_fmt(_g(fi, 'dscr_target_p99'), 2)}x; on-site met data recommended."))

    if _g(st, "enabled", default=False):
        out.append(("Battery degradation, augmentation and revenue risk",
                    f"Augmentation reserve of ${_fmt(_g(fi, 'bess_augmentation_per_kwh_yr'), 2)}/kWh-yr; "
                    f"{_bess_revenue(project)}."))

    out.append(("Site & permitting: wetlands, floodplain, cultural resources and land "
                "control not screened",
                f"Mean slope {_fmt(_g(site, 'mean_slope_pct'), 1)}% / P95 "
                f"{_fmt(_g(site, 'p95_slope_pct'), 1)}% from DEM; commission ALTA survey, "
                "Phase I ESA and wetland delineation."))

    out.append(("Capex and tax-credit eligibility",
                f"{_fmt(_g(fi, 'contingency_pct'), 0)}% contingency carried; ITC basis assumed "
                f"{_fmt(_g(fi, 'itc_eligible_pct'), 0)}% eligible; confirm adders and FEOC / "
                "begin-construction rules with tax counsel."))
    min_dscr = _num(s.get("min_dscr"))
    if min_dscr is not None and min_dscr < 1.2:
        out.insert(0, (f"Thin debt coverage: minimum DSCR {_x(min_dscr)}",
                       "Reduce leverage or improve contracted revenue before approaching lenders."))
    return out


def _content(project: dict, fin: dict | None) -> dict:
    project = project or {}
    s = _summary(fin)
    loc = _g(project, "location", default={})
    site = _g(project, "site", default={})
    d = _g(project, "design", default={})
    st = _g(project, "storage", default={})
    p = _g(project, "production", default={})
    ic = _g(project, "interconnection", default={})
    fi = _g(project, "finance_inputs", default={})
    storage_on = bool(_g(st, "enabled", default=False))

    name = _g(project, "name", default="Untitled Project")
    location = _g(loc, "address") or ", ".join(
        x for x in (_g(loc, "county"), _g(loc, "state")) if x) or NA
    tech = _g(d, "technology", default=NA)
    mwdc, mwac = _g(d, "mwdc"), _g(d, "mwac")

    subtitle_bits = [f"{_fmt(mwac, 0)} MWac solar PV"]
    if storage_on:
        subtitle_bits.append(f"{_fmt(_g(st, 'mw'), 0)} MW / {_fmt(_g(st, 'mwh'), 0)} MWh BESS")
    subtitle = " + ".join(subtitle_bits) + f"  |  {location}"

    latlon = NA
    if _num(_g(loc, "lat")) is not None and _num(_g(loc, "lon")) is not None:
        latlon = f"{_num(loc['lat']):.4f}, {_num(loc['lon']):.4f}"

    ic_name = _g(ic, "name", default=NA)
    kv = _num(_g(ic, "voltage_kv"))
    poi = f"{ic_name}" + (f" ({kv:.0f} kV)" if kv else "")

    kpis = [
        ("Solar capacity", f"{_fmt(mwdc, 1)} MWdc", f"{_fmt(mwac, 1)} MWac"),
        ("Storage", f"{_fmt(_g(st, 'mw'), 0)} MW" if storage_on else "None",
         f"{_fmt(_g(st, 'mwh'), 0)} MWh" if storage_on else "PV only"),
        ("P50 energy (yr 1)", f"{_fmt(_num(_g(p, 'p50_mwh')) / 1000 if _num(_g(p, 'p50_mwh')) else None, 1)} GWh",
         f"CF {_pct(_g(p, 'capacity_factor_ac_pct'))} AC"),
        ("Total capex", _money(s.get("total_capex")),
         f"{_fmt(_num(s.get('total_capex')) / (_num(mwdc) * 1e6) if _num(s.get('total_capex')) and _num(mwdc) else None, 2, prefix='$')}/Wdc"
         if _num(s.get("total_capex")) and _num(mwdc) else "screening estimate"),
        ("Equity IRR", _pct(s.get("equity_irr")), "after-tax, levered"),
    ]

    snapshot = [
        ("Location", location),
        ("Coordinates", latlon),
        ("Technology", f"{tech}, {_fmt(_g(d, 'module_w'), 0)} W modules"),
        ("Capacity", f"{_fmt(mwdc, 1)} MWdc / {_fmt(mwac, 1)} MWac (DC/AC {_fmt(_g(d, 'dc_ac_ratio'), 2)})"),
        ("Storage", f"{_fmt(_g(st, 'mw'), 0)} MW / {_fmt(_g(st, 'mwh'), 0)} MWh "
                    f"({_fmt(_g(st, 'duration_h'), 0)}-hr)" if storage_on else "None"),
        ("P50 / P90 energy", f"{_fmt(_g(p, 'p50_mwh'), 0)} / {_fmt(_g(p, 'p90_mwh'), 0)} MWh/yr"),
        ("Capacity factor", f"{_pct(_g(p, 'capacity_factor_ac_pct'))} AC; "
                            f"{_fmt(_g(p, 'specific_yield_kwh_kwp'), 0)} kWh/kWp"),
        ("Site", f"{_fmt(_g(site, 'gross_acres'), 0)} gross / {_fmt(_g(site, 'buildable_acres'), 0)} buildable acres"),
        ("Interconnection", poi),
        ("Gen-tie distance", f"{_fmt(_g(ic, 'distance_mi'), 1)} miles"),
        ("PV revenue", _revenue_structure(fi)),
    ]
    if storage_on:
        snapshot.append(("BESS revenue", _bess_revenue(project)))
    snapshot.append(("Target COD", _fmt(_g(fi, "cod_year"), 0).replace(",", "")))

    key_fin = [
        ("Total capex", _money(s.get("total_capex"))),
        ("OpCo term debt", _money(s.get("term_debt"))),
        ("Sponsor equity", _money(s.get("sponsor_equity"))),
        ("Tax credits", (f"PTC {_money(s.get('ptc_total_nominal'))} nominal" if _num(s.get("ptc_total_nominal")) else
                         f"ITC {_money(s.get('itc_amount'))}") + f" · {_g(fi, 'tax_structure', default='Transfer')}"),
        ("Tax equity", _money(s.get("te_investment")) if _num(s.get("te_investment")) else "—"),
        ("HoldCo back-leverage", _money(s.get("bl_amount")) if _num(s.get("bl_amount")) else "—"),
        ("Sponsor equity IRR (after-tax)", _pct(s.get("equity_irr"))),
        ("Project IRR (after-tax)", _pct(s.get("project_irr_after_tax"))),
        ("Min / avg DSCR", f"{_x(s.get('min_dscr'))} / {_x(s.get('avg_dscr'))}"),
        ("LCOE", f"{_fmt(s.get('lcoe_mwh'), 2, prefix='$')}/MWh" if _num(s.get("lcoe_mwh")) is not None else NA),
        ("Year-1 revenue / EBITDA", f"{_money(s.get('year1_revenue'))} / {_money(s.get('year1_ebitda'))}"),
    ]

    # --- Site
    site_text = (
        f"The {_fmt(_g(site, 'gross_acres'), 0)}-acre site is located in {location} "
        f"(centroid {latlon}, mean elevation {_fmt(_g(site, 'elevation_m_mean'), 0)} m). "
        f"After applying setbacks ({_fmt(_g(site, 'setback_acres'), 0)} acres) and excluding "
        f"ground steeper than {_fmt(_g(site, 'slope_limit_pct'), 0)}% "
        f"({_fmt(_g(site, 'excluded_steep_acres'), 0)} acres), "
        f"{_fmt(_g(site, 'buildable_acres'), 0)} acres remain buildable. Terrain is "
        f"{'gentle' if (_num(_g(site, 'p95_slope_pct')) or 99) < 5 else 'moderate'}, with a mean "
        f"slope of {_fmt(_g(site, 'mean_slope_pct'), 1)}% and a 95th-percentile slope of "
        f"{_fmt(_g(site, 'p95_slope_pct'), 1)}%."
    )
    site_rows = [
        ("Gross area", f"{_fmt(_g(site, 'gross_acres'), 0)} acres"),
        ("Setback exclusion", f"{_fmt(_g(site, 'setback_acres'), 0)} acres"),
        ("Steep-slope exclusion", f"{_fmt(_g(site, 'excluded_steep_acres'), 0)} acres "
                                  f"(> {_fmt(_g(site, 'slope_limit_pct'), 0)}%)"),
        ("Buildable area", f"{_fmt(_g(site, 'buildable_acres'), 0)} acres"),
        ("Mean / P95 slope", f"{_fmt(_g(site, 'mean_slope_pct'), 1)}% / {_fmt(_g(site, 'p95_slope_pct'), 1)}%"),
        ("Mean elevation", f"{_fmt(_g(site, 'elevation_m_mean'), 0)} m"),
    ]
    if storage_on:
        site_rows.append(("BESS yard", f"{_fmt(_g(st, 'acres'), 1)} acres"))

    tilt = _num(_g(d, "tilt_deg"))
    is_tracker = "track" in str(tech).lower()
    design_rows = [
        ("Technology", str(tech)),
        ("DC / AC capacity", f"{_fmt(mwdc, 1)} MWdc / {_fmt(mwac, 1)} MWac"),
        ("DC/AC ratio", _fmt(_g(d, "dc_ac_ratio"), 2)),
        ("Modules", f"{_fmt(_g(d, 'modules'), 0)} x {_fmt(_g(d, 'module_w'), 0)} W"),
        ("Rows", _fmt(_g(d, "num_rows"), 0)),
        ("GCR", _fmt(_g(d, "gcr"), 2)),
        ("Row pitch", f"{_fmt(_g(d, 'row_pitch_m'), 1)} m"
                      + (f" ({_num(_g(d, 'row_pitch_m')) * 3.28084:.1f} ft)" if _num(_g(d, 'row_pitch_m')) else "")),
        ("Tilt", "Tracking, +/-60 deg rotation" if is_tracker else
         (f"{tilt:.0f} deg fixed" if tilt is not None else NA)),
        ("Land use", f"{_fmt(_g(d, 'acres_per_mwdc'), 2)} acres/MWdc "
                     f"(rule-of-thumb check: {_fmt(_g(d, 'rule_of_thumb_mwdc'), 0)} MWdc)"),
    ]

    # --- Energy
    p50 = _num(_g(p, "p50_mwh"))
    prow = []
    for lbl, key, z in (("P50", "p50_mwh", 0.0), ("P75", "p75_mwh", 0.674),
                        ("P90", "p90_mwh", 1.282), ("P99", "p99_mwh", 2.326)):
        v = _num(_g(p, key))
        rel = f"{v / p50 * 100:.1f}%" if (v and p50) else NA
        cf_v = None
        if v and _num(mwac):
            cf_v = v / (_num(mwac) * 8760) * 100
        prow.append((lbl, f"{z:.3f}", _fmt(v, 0), rel, _pct(cf_v) if cf_v else NA))
    sigma_text = (
        f"Production was modelled with {_g(p, 'source', default='an hourly energy model')}. "
        f"P-values express the probability that annual energy exceeds the stated value. "
        f"Total one-year uncertainty sigma = {_fmt(_g(p, 'sigma_total_pct'), 2)}% combines "
        f"inter-annual resource variability ({_fmt(_g(p, 'sigma_iav_pct'), 1)}%) and "
        f"model/measurement uncertainty ({_fmt(_g(p, 'sigma_model_pct'), 1)}%) in quadrature: "
        f"sigma_total = sqrt(sigma_iav^2 + sigma_model^2). Pxx = P50 x (1 - z x sigma_total), "
        f"with z the standard normal quantile. Lenders typically size debt on P99 (one-year) cash flow."
    )
    energy_text = (
        f"Year-1 net AC energy is {_fmt(p50, 0)} MWh at P50, a specific yield of "
        f"{_fmt(_g(p, 'specific_yield_kwh_kwp'), 0)} kWh/kWp and an AC capacity factor of "
        f"{_pct(_g(p, 'capacity_factor_ac_pct'))}. PV degradation of "
        f"{_fmt(_g(fi, 'degradation_pct'), 2)}%/yr is applied in the cash-flow model."
    )

    ic_text = (
        f"The assumed point of interconnection is {poi}, a {_g(ic, 'kind', default='POI')} "
        f"{_fmt(_g(ic, 'distance_mi'), 1)} miles from the site (source: "
        f"{_g(ic, 'source', default=NA)}). Queue context: {_g(ic, 'queue_context', default=NA)}. "
        f"Available capacity at this POI has not been studied."
    )

    uses, uses_total, sources, sources_total = _sources_uses(s)
    fin_terms = [
        ("Term debt rate / tenor", f"{_fmt(_g(fi, 'debt_rate_pct'), 2)}% / {_fmt(_g(fi, 'debt_tenor_yrs'), 0)} yrs"),
        ("DSCR sizing (P50 / P99)", f"{_x(_g(fi, 'dscr_target_p50'))} / {_x(_g(fi, 'dscr_target_p99'))}"),
        ("Gearing (actual / cap)", f"{_pct(s.get('gearing_pct'))} / {_pct(_g(fi, 'max_gearing_pct'), 0)}"),
        ("ITC rate / monetization", f"{_pct(_itc_rate(fi), 0) if _itc_rate(fi) is not None else NA} / "
                                    f"{_g(fi, 'itc_monetization', default=NA)}"
                                    + (f" @ ${_fmt(_g(fi, 'itc_transfer_price'), 2)}"
                                       if str(_g(fi, 'itc_monetization', default='')).lower() == 'transfer' else "")),
        ("Construction loan", f"{_pct(_g(fi, 'construction_loan_pct'), 0)} of cost at "
                              f"{_fmt(_g(fi, 'construction_loan_rate_pct'), 2)}%"),
        ("Equity NPV @ " + _fmt(_g(fi, "discount_rate_pct"), 1) + "%", _money(s.get("equity_npv"))),
    ]

    disclaimer = (
        "This document is a screening-level draft generated automatically by site-planning "
        "software from public data sources and placeholder market assumptions. It has not been "
        "reviewed by engineers, lenders, tax advisors or counsel, and figures may differ "
        "materially from final project terms. It is provided for discussion purposes only and "
        "does not constitute an offer to sell, or a solicitation of an offer to buy, any "
        "security or interest in the project. Recipients should conduct their own due diligence."
    )

    return {
        "name": name,
        "subtitle": subtitle,
        "date": _dt.date.today().strftime("%B %Y"),
        "kpis": kpis,
        "snapshot": snapshot,
        "key_fin": key_fin,
        "highlights": _highlights(project, s),
        "site_text": site_text,
        "site_rows": site_rows,
        "design_rows": design_rows,
        "energy_text": energy_text,
        "p_header": ("Case", "z", "MWh/yr", "% of P50", "CF (AC)"),
        "p_rows": prow,
        "sigma_text": sigma_text,
        "ic_text": ic_text,
        "uses": uses, "uses_total": uses_total,
        "sources": sources, "sources_total": sources_total,
        "fin_terms": fin_terms,
        "risks": _risks(project, s),
        "assumptions": [str(a) for a in (_g(project, "assumptions", default=[]) or [])],
        "disclaimer": disclaimer,
        "has_fin": bool(s),
    }


# --------------------------------------------------------------------------------------
# Charts
# --------------------------------------------------------------------------------------
def _style_ax(ax):
    for sp in ("top", "right"):
        ax.spines[sp].set_visible(False)
    for sp in ("left", "bottom"):
        ax.spines[sp].set_color(GRID)
    ax.tick_params(colors=INK_MUTED, labelsize=8, length=0)
    ax.yaxis.grid(True, color="#E6EAF0", linewidth=0.6)
    ax.set_axisbelow(True)


def _chart_monthly(project: dict, path: str) -> str | None:
    m = _g(project, "production", "monthly_mwh")
    if not isinstance(m, (list, tuple)) or len(m) != 12:
        return None
    vals = [_num(v) or 0.0 for v in m]
    months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
    fig, ax = plt.subplots(figsize=(4.8, 2.35), dpi=200)
    bars = ax.bar(months, [v / 1000 for v in vals], color=TEAL, width=0.68, edgecolor="white", linewidth=1)
    _style_ax(ax)
    ax.set_ylabel("GWh", color=INK_MUTED, fontsize=8)
    peak = max(range(12), key=lambda i: vals[i])
    low = min(range(12), key=lambda i: vals[i])
    for i in (peak, low):
        b = bars[i]
        ax.annotate(f"{vals[i] / 1000:.1f}", (b.get_x() + b.get_width() / 2, b.get_height()),
                    xytext=(0, 3), textcoords="offset points", ha="center", fontsize=7.5, color=INK)
    ax.set_title("Monthly net AC energy, P50 (GWh)", loc="left", fontsize=9.5, color=NAVY, fontweight="bold")
    ax.set_ylim(0, max(vals) / 1000 * 1.15 if max(vals) else 1)
    fig.tight_layout()
    fig.savefig(path, facecolor="white", bbox_inches="tight", pad_inches=0.04)
    plt.close(fig)
    return path


def _chart_cashflow(fin, path: str, years: int = 20) -> str | None:
    recs = _annual_records(fin)
    if not recs:
        return None
    rows = []
    for r in recs:
        y = _num(r.get("year"))
        if y is None:
            continue
        rows.append((y, _num(r.get("total_revenue")), _num(r.get("cfads")), _num(r.get("debt_service"))))
    rows = [r for r in rows if r[0] >= 1 or len(rows) <= years][:years] if rows else []
    if not rows:
        return None
    # drop a year-0 construction row if present
    rows = [r for r in rows if not (r[0] <= 0 and (r[1] or 0) == 0)][:years]
    if not rows:
        return None
    yrs = [r[0] for r in rows]
    yl = [str(int(y)) for y in yrs]
    rev = [(r[1] or 0) / 1e6 for r in rows]
    cfads = [(r[2] or 0) / 1e6 for r in rows]
    ds = [abs(r[3] or 0) / 1e6 for r in rows]
    x = list(range(len(rows)))
    fig, ax = plt.subplots(figsize=(7.0, 2.0), dpi=200)
    ax.bar(x, rev, color=TEAL, width=0.7, edgecolor="white", linewidth=1, label="Total revenue", alpha=0.85)
    ax.plot(x, cfads, color=BLUE, linewidth=2, marker="o", markersize=3.5, label="CFADS")
    if any(ds):
        last = max(i for i, v in enumerate(ds) if v > 0)
        ax.step(x[:last + 1], ds[:last + 1], where="mid", color=AMBER, linewidth=2, label="Debt service")
    _style_ax(ax)
    ax.set_xticks(x)
    ax.set_xticklabels(yl, fontsize=7.5)
    ax.set_xlabel("Operating year", color=INK_MUTED, fontsize=8)
    ax.set_ylabel("$ million", color=INK_MUTED, fontsize=8)
    ax.set_ylim(0, max(rev + cfads + ds) * 1.28 if max(rev + cfads + ds) > 0 else 1)
    ax.legend(loc="upper right", ncol=3, frameon=False, fontsize=7.5)
    ax.set_title(f"Revenue, CFADS and debt service, years 1-{len(rows)} ($M, P50)",
                 loc="left", fontsize=9.5, color=NAVY, fontweight="bold")
    fig.tight_layout()
    fig.savefig(path, facecolor="white", bbox_inches="tight", pad_inches=0.04)
    plt.close(fig)
    return path


def render_site_png(project: dict, path: str, rows_lonlat: list | None = None) -> str:
    """Plan-view map of the site polygon, optional PV rows, BESS and POI with gen-tie.

    Coordinates are projected to local feet with an equirectangular cos(lat) correction,
    so the drawing is equal-aspect. No basemap (works offline).
    """
    poly = _g(project, "site", "polygon_lonlat", default=[]) or []
    st = _g(project, "storage", default={})
    ic = _g(project, "interconnection", default={})
    loc = _g(project, "location", default={})

    pts_ll = [(float(p[0]), float(p[1])) for p in poly if p is not None and len(p) >= 2]
    lat0 = (sum(p[1] for p in pts_ll) / len(pts_ll)) if pts_ll else (_num(_g(loc, "lat")) or 0.0)
    lon0 = (sum(p[0] for p in pts_ll) / len(pts_ll)) if pts_ll else (_num(_g(loc, "lon")) or 0.0)
    ft_per_deg_lat = 364_000.0
    ft_per_deg_lon = ft_per_deg_lat * math.cos(math.radians(lat0))

    def xy(lon, lat):
        return ((lon - lon0) * ft_per_deg_lon, (lat - lat0) * ft_per_deg_lat)

    fig, ax = plt.subplots(figsize=(5.4, 4.6), dpi=200)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("#F7F9FB")
    all_x, all_y = [], []

    if pts_ll:
        pxy = [xy(*p) for p in pts_ll]
        ax.add_patch(MplPolygon(pxy, closed=True, facecolor=TEAL_LIGHT, edgecolor=NAVY,
                                linewidth=1.6, zorder=2, label="Site boundary"))
        all_x += [p[0] for p in pxy]
        all_y += [p[1] for p in pxy]

    if rows_lonlat:
        first = True
        for row in rows_lonlat:
            try:
                rxy = [xy(float(p[0]), float(p[1])) for p in row]
            except (TypeError, ValueError, IndexError):
                continue
            if len(rxy) < 2:
                continue
            ax.plot([p[0] for p in rxy], [p[1] for p in rxy], color=BLUE, linewidth=0.45,
                    alpha=0.85, zorder=3, label="PV rows" if first else None)
            first = False

    bess = _g(st, "location_lonlat")
    if _g(st, "enabled", default=False) and isinstance(bess, (list, tuple)) and len(bess) >= 2:
        bx, by = xy(float(bess[0]), float(bess[1]))
        ax.scatter([bx], [by], marker="s", s=70, color=AMBER, edgecolor="white", linewidth=1.2,
                   zorder=6, label=f"BESS ({_fmt(_g(st, 'mw'), 0)} MW / {_fmt(_g(st, 'mwh'), 0)} MWh)")
        all_x.append(bx)
        all_y.append(by)

    plat, plon = _num(_g(ic, "lat")), _num(_g(ic, "lon"))
    if plat is not None and plon is not None:
        px, py = xy(plon, plat)
        # gen-tie start: BESS if present, else nearest polygon vertex, else centroid
        if _g(st, "enabled", default=False) and isinstance(bess, (list, tuple)) and len(bess) >= 2:
            sx, sy = xy(float(bess[0]), float(bess[1]))
        elif pts_ll:
            sx, sy = min((xy(*p) for p in pts_ll), key=lambda q: (q[0] - px) ** 2 + (q[1] - py) ** 2)
        else:
            sx, sy = 0.0, 0.0
        ax.plot([sx, px], [sy, py], linestyle=(0, (5, 3)), color=NAVY, linewidth=1.3, zorder=4,
                label=f"Gen-tie ({_fmt(_g(ic, 'distance_mi'), 1)} mi)")
        kv = _num(_g(ic, "voltage_kv"))
        ax.scatter([px], [py], marker="^", s=90, color=NAVY, edgecolor="white", linewidth=1.2, zorder=6,
                   label="POI" + (f" ({kv:.0f} kV)" if kv else ""))
        right_side = px <= (sum(all_x) / len(all_x) if all_x else 0.0)
        ax.annotate(str(_g(ic, "name", default="POI")), (px, py), xytext=(-7 if not right_side else 7, 5),
                    textcoords="offset points", ha="right" if not right_side else "left",
                    fontsize=7, color=NAVY, zorder=7,
                    bbox=dict(boxstyle="round,pad=0.2", facecolor="white", edgecolor="none", alpha=0.8))
        all_x.append(px)
        all_y.append(py)

    if not all_x:
        all_x, all_y = [-1000.0, 1000.0], [-1000.0, 1000.0]
    xmin, xmax, ymin, ymax = min(all_x), max(all_x), min(all_y), max(all_y)
    span = max(xmax - xmin, ymax - ymin, 500.0)
    pad = 0.10 * span
    xmin, xmax = xmin - pad, xmax + pad
    ymin, ymax = ymin - pad * 1.6, ymax + pad * 1.3   # room for scale bar / north arrow
    aspect = 1.35                                     # target width / height of the map frame
    dx, dy = xmax - xmin, ymax - ymin
    if dx / dy < aspect:
        grow = (dy * aspect - dx) / 2
        xmin, xmax = xmin - grow, xmax + grow
    else:
        grow = (dx / aspect - dy) / 2
        ymin, ymax = ymin - grow, ymax + grow
    ax.set_xlim(xmin, xmax)
    ax.set_ylim(ymin, ymax)
    ax.set_aspect("equal")
    ax.set_xticks([])
    ax.set_yticks([])
    for sp in ax.spines.values():
        sp.set_color(GRID)

    # Scale bar
    x0, x1 = ax.get_xlim()
    y0, y1 = ax.get_ylim()
    width = x1 - x0
    target = width * 0.25
    if target >= 5280 * 0.5:
        nice = [0.25, 0.5, 1, 2, 5, 10, 20, 50]
        miles = max([n for n in nice if n * 5280 <= target] or [0.25])
        bar_ft, label = miles * 5280, (f"{miles:g} mi")
    else:
        nice = [50, 100, 200, 250, 500, 1000, 2000]
        bar_ft = max([n for n in nice if n <= target] or [50])
        label = f"{bar_ft:,.0f} ft"
    bx0 = x0 + width * 0.05
    by0 = y0 + (y1 - y0) * 0.05
    h = (y1 - y0) * 0.012
    ax.add_patch(Rectangle((bx0, by0), bar_ft / 2, h, facecolor=NAVY, edgecolor=NAVY, zorder=8))
    ax.add_patch(Rectangle((bx0 + bar_ft / 2, by0), bar_ft / 2, h, facecolor="white", edgecolor=NAVY,
                           zorder=8))
    ax.text(bx0 + bar_ft / 2, by0 + h * 2.2, label, ha="center", va="bottom", fontsize=7, color=NAVY, zorder=8)
    ax.text(bx0, by0 - h * 0.8, "0", ha="center", va="top", fontsize=6, color=INK_MUTED, zorder=8)

    # North arrow
    nx = x0 + width * 0.05
    ny = y1 - (y1 - y0) * 0.17
    al = (y1 - y0) * 0.09
    ax.add_patch(FancyArrow(nx, ny, 0, al, width=width * 0.006, head_width=width * 0.035,
                            head_length=al * 0.4, length_includes_head=True, color=NAVY, zorder=8))
    ax.text(nx, ny + al + (y1 - y0) * 0.01, "N", ha="center", va="bottom", fontsize=9,
            fontweight="bold", color=NAVY, zorder=8)

    if ax.get_legend_handles_labels()[0]:
        ax.legend(loc="upper center", bbox_to_anchor=(0.5, -0.02), ncol=3, fontsize=6.8,
                  frameon=False, handlelength=1.6, columnspacing=1.2)
    ax.set_title(f"Site plan  |  {_fmt(_g(project, 'site', 'gross_acres'), 0)} acres",
                 loc="left", fontsize=9, color=NAVY, fontweight="bold")
    fig.tight_layout()
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    fig.savefig(path, facecolor="white")
    plt.close(fig)
    return path


def _make_charts(project, fin, tmpdir) -> dict:
    return {
        "monthly": _chart_monthly(project, os.path.join(tmpdir, "monthly.png")),
        "cashflow": _chart_cashflow(fin, os.path.join(tmpdir, "cashflow.png")),
    }


# --------------------------------------------------------------------------------------
# PDF (reportlab)
# --------------------------------------------------------------------------------------
def build_cim_pdf(project: dict, fin: dict | None, path: str, site_png: str | None = None) -> str:
    from reportlab.lib import colors
    from reportlab.lib.enums import TA_LEFT
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.lib.units import inch
    from reportlab.platypus import (BaseDocTemplate, Frame, Image, KeepTogether, NextPageTemplate,
                                    PageBreak, PageTemplate, Paragraph,
                                    Spacer, Table, TableStyle)
    from xml.sax.saxutils import escape

    c = _content(project, fin)
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    tmpdir = tempfile.mkdtemp(prefix="cim_")
    charts = _make_charts(project, fin, tmpdir)

    navy, teal = colors.HexColor(NAVY), colors.HexColor(TEAL)
    ink, muted = colors.HexColor(INK), colors.HexColor(INK_MUTED)
    grid, soft = colors.HexColor(GRID), colors.HexColor(BG_SOFT)
    teal_light = colors.HexColor(TEAL_LIGHT)

    W, H = letter
    margin = 0.55 * inch
    header_h = 1.05 * inch
    content_w = W - 2 * margin

    base = ParagraphStyle("base", fontName="Helvetica", fontSize=8.6, leading=11.2, textColor=ink,
                          alignment=TA_LEFT)
    small = ParagraphStyle("small", parent=base, fontSize=7.4, leading=9.4, textColor=muted)
    cell = ParagraphStyle("cell", parent=base, fontSize=7.9, leading=9.8)
    cell_b = ParagraphStyle("cellb", parent=cell, fontName="Helvetica-Bold", textColor=navy)
    cell_r = ParagraphStyle("cellr", parent=cell, alignment=2)
    h1 = ParagraphStyle("h1", parent=base, fontName="Helvetica-Bold", fontSize=12, leading=14.5,
                        textColor=navy, spaceBefore=2, spaceAfter=2)
    h2 = ParagraphStyle("h2", parent=base, fontName="Helvetica-Bold", fontSize=9.5, leading=12,
                        textColor=navy, spaceBefore=2, spaceAfter=3)
    bullet = ParagraphStyle("bullet", parent=base, leftIndent=11, bulletIndent=0, spaceAfter=2.4,
                            bulletColor=teal, bulletFontSize=10)
    kpi_lbl = ParagraphStyle("kl", parent=base, fontSize=6.8, leading=8, textColor=muted)
    kpi_val = ParagraphStyle("kv", parent=base, fontName="Helvetica-Bold", fontSize=14, leading=17,
                             textColor=navy)
    kpi_sub = ParagraphStyle("ks", parent=base, fontSize=7.2, leading=9, textColor=teal)

    P = lambda t, st=base: Paragraph(escape(str(t)), st)  # noqa: E731

    def kv_table(rows, col1, col2, header=None, zebra=True, pad=2.6):
        data = []
        if header:
            data.append([Paragraph(f"<font color='white'><b>{escape(header)}</b></font>", cell), ""])
        for k, v in rows:
            data.append([P(k, cell_b), P(v, cell)])
        t = Table(data, colWidths=[col1, col2])
        style = [
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LINEBELOW", (0, 0), (-1, -1), 0.4, grid),
            ("TOPPADDING", (0, 0), (-1, -1), pad),
            ("BOTTOMPADDING", (0, 0), (-1, -1), pad),
            ("LEFTPADDING", (0, 0), (-1, -1), 5),
            ("RIGHTPADDING", (0, 0), (-1, -1), 5),
        ]
        if header:
            style += [("SPAN", (0, 0), (1, 0)), ("BACKGROUND", (0, 0), (-1, 0), navy)]
        if zebra:
            start = 1 if header else 0
            for i in range(start, len(data)):
                if (i - start) % 2 == 1:
                    style.append(("BACKGROUND", (0, i), (-1, i), soft))
        t.setStyle(TableStyle(style))
        return t

    def grid_table(header, rows, widths, align_right_from=1, total_row=False):
        data = [[Paragraph(f"<font color='white'><b>{escape(h)}</b></font>", cell) for h in header]]
        for r in rows:
            data.append([P(r[0], cell)] + [P(v, cell_r) for v in r[1:]])
        t = Table(data, colWidths=widths, repeatRows=1)
        style = [
            ("BACKGROUND", (0, 0), (-1, 0), navy),
            ("GRID", (0, 0), (-1, -1), 0.4, grid),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 4),
            ("RIGHTPADDING", (0, 0), (-1, -1), 4),
            ("TOPPADDING", (0, 0), (-1, -1), 2.6),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 2.6),
        ]
        for i in range(1, len(data)):
            if i % 2 == 0:
                style.append(("BACKGROUND", (0, i), (-1, i), soft))
        if total_row:
            style += [("BACKGROUND", (0, -1), (-1, -1), teal_light),
                      ("LINEABOVE", (0, -1), (-1, -1), 0.9, navy)]
        t.setStyle(TableStyle(style))
        return t

    def section(title):
        t = Table([[Paragraph(escape(title), h1)]], colWidths=[content_w])
        t.setStyle(TableStyle([("LINEBELOW", (0, 0), (-1, -1), 1.4, teal),
                               ("LEFTPADDING", (0, 0), (-1, -1), 0),
                               ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
                               ("TOPPADDING", (0, 0), (-1, -1), 4)]))
        return t

    def img(pth, width):
        from reportlab.lib.utils import ImageReader
        iw, ih = ImageReader(pth).getSize()
        return Image(pth, width=width, height=width * ih / iw)

    # ---- page decorations
    def first_page(cv, doc):
        cv.saveState()
        cv.setFillColor(navy)
        cv.rect(0, H - header_h, W, header_h, stroke=0, fill=1)
        cv.setFillColor(teal)
        cv.rect(0, H - header_h - 4, W, 4, stroke=0, fill=1)
        cv.setFont("Helvetica-Bold", 7.5)
        cv.setFillColor(colors.HexColor("#7FD6D0"))
        cv.drawString(margin, H - 0.30 * inch, "CONFIDENTIAL  |  INVESTMENT TEASER")
        cv.drawRightString(W - margin, H - 0.30 * inch, c["date"].upper())
        cv.setFillColor(colors.white)
        fs = 21 if len(c["name"]) < 40 else 16
        cv.setFont("Helvetica-Bold", fs)
        cv.drawString(margin, H - 0.64 * inch, c["name"])
        cv.setFont("Helvetica", 9.5)
        cv.setFillColor(colors.HexColor("#D6DEEA"))
        cv.drawString(margin, H - 0.86 * inch, c["subtitle"])
        _footer(cv, doc)
        cv.restoreState()

    def later_pages(cv, doc):
        cv.saveState()
        cv.setFillColor(navy)
        cv.rect(0, H - 0.42 * inch, W, 0.42 * inch, stroke=0, fill=1)
        cv.setFillColor(teal)
        cv.rect(0, H - 0.42 * inch - 2.5, W, 2.5, stroke=0, fill=1)
        cv.setFont("Helvetica-Bold", 8)
        cv.setFillColor(colors.white)
        cv.drawString(margin, H - 0.27 * inch, c["name"])
        cv.setFillColor(colors.HexColor("#7FD6D0"))
        cv.drawRightString(W - margin, H - 0.27 * inch, "CONFIDENTIAL")
        _footer(cv, doc)
        cv.restoreState()

    def _footer(cv, doc):
        cv.setStrokeColor(grid)
        cv.setLineWidth(0.5)
        cv.line(margin, 0.5 * inch, W - margin, 0.5 * inch)
        cv.setFont("Helvetica", 6.8)
        cv.setFillColor(muted)
        cv.drawString(margin, 0.36 * inch,
                      "Confidential. Screening-level draft generated by software; not an offer to sell "
                      "or a solicitation of an offer to buy any security.")
        cv.drawRightString(W - margin, 0.36 * inch, f"Page {doc.page}")

    doc = BaseDocTemplate(path, pagesize=letter, leftMargin=margin, rightMargin=margin,
                          topMargin=header_h + 0.18 * inch, bottomMargin=0.62 * inch,
                          title=f"{c['name']} - Confidential Information Memorandum",
                          author="Solar Site Planner", subject="Confidential Information Memorandum")
    bottom = 0.62 * inch
    fkw = dict(leftPadding=0, rightPadding=0, topPadding=0, bottomPadding=0)
    first_top = header_h + 0.2 * inch
    later_top = 0.42 * inch + 0.24 * inch
    doc.addPageTemplates([
        PageTemplate(id="first", onPage=first_page,
                     frames=[Frame(margin, bottom, content_w, H - first_top - bottom, id="f1", **fkw)]),
        PageTemplate(id="later", onPage=later_pages,
                     frames=[Frame(margin, bottom, content_w, H - later_top - bottom, id="f2", **fkw)]),
    ])
    story: list = [NextPageTemplate("later")]

    # ---- Page 1: KPI tiles
    n = len(c["kpis"])
    gap = 5
    tile_w = (content_w - gap * (n - 1)) / n
    tiles = []
    for lbl, val, sub in c["kpis"]:
        tiles.append([Paragraph(escape(lbl.upper()), kpi_lbl), Paragraph(escape(val), kpi_val),
                      Paragraph(escape(sub), kpi_sub)])
    cols = []
    widths = []
    for i, t in enumerate(tiles):
        inner = Table([[x] for x in t], colWidths=[tile_w])
        inner.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), soft),
                                   ("LINEABOVE", (0, 0), (-1, 0), 2.2, teal),
                                   ("LEFTPADDING", (0, 0), (-1, -1), 7),
                                   ("TOPPADDING", (0, 0), (-1, 0), 6),
                                   ("TOPPADDING", (0, 1), (-1, -1), 1),
                                   ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
                                   ("BOTTOMPADDING", (0, -1), (-1, -1), 6)]))
        cols.append(inner)
        widths.append(tile_w)
        if i < n - 1:
            cols.append("")
            widths.append(gap)
    kt = Table([cols], colWidths=widths)
    kt.setStyle(TableStyle([("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                            ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
    story += [kt, Spacer(1, 9)]

    # ---- Page 1: two columns (left: snapshot + highlights; right: map + key financials)
    left_w = content_w * 0.54
    right_w = content_w - left_w - 14

    hl = [Paragraph("Investment Highlights", h2)]
    for h in c["highlights"]:
        hl.append(Paragraph(escape(h), bullet, bulletText="\u2022"))
    hl_t = Table([[hl]], colWidths=[left_w])
    hl_t.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, -1), teal_light),
                              ("LINEBEFORE", (0, 0), (0, -1), 3, teal),
                              ("LEFTPADDING", (0, 0), (-1, -1), 10), ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                              ("TOPPADDING", (0, 0), (-1, -1), 5), ("BOTTOMPADDING", (0, 0), (-1, -1), 6)]))

    left = [Paragraph("Project Snapshot", h2),
            kv_table(c["snapshot"], 1.05 * inch, left_w - 1.05 * inch, pad=3.4), Spacer(1, 10), hl_t]
    right = []
    if site_png and os.path.exists(site_png):
        right += [Spacer(1, 2), img(site_png, right_w), Spacer(1, 6)]
    right += [Paragraph("Key Financials" + ("" if c["has_fin"] else " (finance model not run)"), h2),
              kv_table(c["key_fin"], 1.4 * inch, right_w - 1.4 * inch, pad=3.4)]
    two = Table([[left, "", right]], colWidths=[left_w, 14, right_w])
    two.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "TOP"),
                             ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0),
                             ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
    story += [two]

    # ---- Page 1: capital structure bar (proportional sources)
    srcs = [(k, v) for k, v in c["sources"] if v and v > 0]
    if srcs:
        tot = sum(v for _, v in srcs)
        fills = [navy, teal, colors.HexColor(AMBER), colors.HexColor(BLUE)]
        min_w = 1.1 * inch
        raw = [max(v / tot * content_w, min_w) for _, v in srcs]
        scale = content_w / sum(raw)
        ws = [w * scale for w in raw]
        lab = ParagraphStyle("cap", parent=cell, textColor=colors.white, fontSize=7.8, leading=9.6)
        cells = [Paragraph(f"<b>{escape(k)}</b><br/>{_money(v)}  |  {v / tot * 100:.0f}%", lab)
                 for k, v in srcs]
        bar = Table([cells], colWidths=ws, rowHeights=[0.42 * inch])
        bst = [("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 7),
               ("LINEAFTER", (0, 0), (-2, -1), 1.5, colors.white)]
        for i in range(len(srcs)):
            bst.append(("BACKGROUND", (i, 0), (i, 0), fills[i % len(fills)]))
        bar.setStyle(TableStyle(bst))
        story += [Spacer(1, 10),
                  Paragraph(f"Capital Structure at COD  ({_money(tot)} total sources)", h2), bar]
    story += [PageBreak()]

    # ---- Page 2+: Project Overview
    story.append(Paragraph("Project Overview", ParagraphStyle("ov", parent=h1, fontSize=17, leading=21,
                                                              spaceAfter=2)))
    story.append(Paragraph(escape(c["subtitle"]), small))
    story.append(Spacer(1, 4))

    half = (content_w - 14) / 2

    story.append(section("1. Site"))
    story.append(Spacer(1, 4))
    site_tbl = kv_table(c["site_rows"], 1.4 * inch, half - 1.4 * inch)
    story.append(Table([[Paragraph(escape(c["site_text"]), base), "", site_tbl]],
                       colWidths=[half, 14, half],
                       style=[("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                              ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))

    story.append(section("2. Design"))
    story.append(Spacer(1, 4))
    dr = c["design_rows"]
    mid = (len(dr) + 1) // 2
    story.append(Table([[kv_table(dr[:mid], 1.2 * inch, half - 1.2 * inch), "",
                         kv_table(dr[mid:], 1.2 * inch, half - 1.2 * inch)]],
                       colWidths=[half, 14, half],
                       style=[("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                              ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))

    story.append(section("3. Energy Production"))
    story.append(Spacer(1, 4))
    story.append(Paragraph(escape(c["energy_text"]), base))
    pt = grid_table(c["p_header"], c["p_rows"],
                    [0.42 * inch, 0.5 * inch, 0.72 * inch, 0.64 * inch, 0.6 * inch])
    rw = 2.88 * inch
    lw = content_w - rw - 14
    right_e = [pt, Spacer(1, 5), Paragraph(escape(c["sigma_text"]), small)]
    left_e = img(charts["monthly"], lw) if charts["monthly"] else P("Monthly profile: n/a", small)
    story.append(Spacer(1, 5))
    story.append(KeepTogether(Table(
        [[left_e, "", right_e]], colWidths=[lw, 14, rw],
        style=[("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
               ("RIGHTPADDING", (0, 0), (-1, -1), 0)])))

    story.append(KeepTogether([section("4. Interconnection"), Spacer(1, 4),
                               Paragraph(escape(c["ic_text"]), base)]))

    # Financing
    cf_block = [section("5. Projected Cash Flows"), Spacer(1, 4)]
    if charts["cashflow"]:
        cf_block.append(img(charts["cashflow"], content_w * 0.82))
        cf_block.append(Paragraph(
            "P50 case. CFADS = cash flow available for debt service. Debt service sculpted to the "
            "target DSCR over the tenor.", small))
    else:
        cf_block.append(P("Annual cash flows: n/a (finance model not run).", base))
    story.append(KeepTogether(cf_block))

    fin_block = [section("6. Financing Structure"), Spacer(1, 4)]
    if c["uses"] or c["sources"]:
        def su_rows(rows, total):
            out = []
            for k, v in rows:
                share = f"{v / total * 100:.1f}%" if (total and v is not None) else NA
                out.append((k, _money(v), share))
            out.append(("Total", _money(total), "100.0%" if total else NA))
            return out
        su_w = [half - 1.45 * inch, 0.8 * inch, 0.65 * inch]
        ut = grid_table(("Uses", "$", "%"), su_rows(c["uses"], c["uses_total"]), su_w, total_row=True) \
            if c["uses"] else P("Uses: n/a")
        stt = grid_table(("Sources", "$", "%"), su_rows(c["sources"], c["sources_total"]), su_w,
                         total_row=True) if c["sources"] else P("Sources: n/a")
        terms = kv_table(c["fin_terms"], 1.45 * inch, half - 1.45 * inch)
        fin_block.append(Table([[[stt, Spacer(1, 8), terms], "", ut]], colWidths=[half, 14, half],
                               style=[("VALIGN", (0, 0), (-1, -1), "TOP"),
                                      ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                      ("RIGHTPADDING", (0, 0), (-1, -1), 0)]))
    else:
        fin_block.append(P("Sources and uses: n/a (finance model not run).", base))
        fin_block.append(Spacer(1, 6))
        fin_block.append(kv_table(c["fin_terms"], 1.6 * inch, content_w - 1.6 * inch))
    story.append(KeepTogether(fin_block))

    risk_rows = [[Paragraph("<font color='white'><b>Risk</b></font>", cell),
                  Paragraph("<font color='white'><b>Mitigant / next step</b></font>", cell)]]
    for r, m in c["risks"]:
        risk_rows.append([P(r, cell_b), P(m, cell)])
    rt = Table(risk_rows, colWidths=[content_w * 0.4, content_w * 0.6], repeatRows=1)
    rst = [("BACKGROUND", (0, 0), (-1, 0), navy), ("GRID", (0, 0), (-1, -1), 0.4, grid),
           ("VALIGN", (0, 0), (-1, -1), "TOP"), ("TOPPADDING", (0, 0), (-1, -1), 2.6),
           ("BOTTOMPADDING", (0, 0), (-1, -1), 2.6)]
    for i in range(2, len(risk_rows), 2):
        rst.append(("BACKGROUND", (0, i), (-1, i), soft))
    rt.setStyle(TableStyle(rst))
    story.append(KeepTogether([section("7. Key Risks & Mitigants"), Spacer(1, 4), rt]))

    asm = [section("8. Assumptions & Disclaimer"), Spacer(1, 4)]
    if c["assumptions"]:
        ast = ParagraphStyle("asm", parent=small, fontSize=7, leading=8.6, leftIndent=11, bulletIndent=0,
                             spaceAfter=2, bulletFontSize=7, bulletColor=teal)
        items = [Paragraph(escape(a), ast, bulletText=f"{i}.") for i, a in enumerate(c["assumptions"], 1)]
        # two balanced columns, numbered down the left column first
        h_ = (len(items) + 1) // 2
        rows_ = [[items[i], "", items[h_ + i] if h_ + i < len(items) else ""] for i in range(h_)]
        cw = (content_w - 14) / 2
        asm.append(Table(rows_, colWidths=[cw, 14, cw],
                         style=[("VALIGN", (0, 0), (-1, -1), "TOP"), ("LEFTPADDING", (0, 0), (-1, -1), 0),
                                ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0),
                                ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5)]))
    else:
        asm.append(P("No assumptions recorded.", small))
    asm.append(Spacer(1, 3))
    disc = Table([[Paragraph("<b>Disclaimer.</b> " + escape(c["disclaimer"]), small)]], colWidths=[content_w])
    disc.setStyle(TableStyle([("BOX", (0, 0), (-1, -1), 0.6, grid), ("BACKGROUND", (0, 0), (-1, -1), soft),
                              ("LEFTPADDING", (0, 0), (-1, -1), 8), ("RIGHTPADDING", (0, 0), (-1, -1), 8),
                              ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    asm.append(disc)
    story.append(KeepTogether(asm))

    doc.build(story)
    return path


# --------------------------------------------------------------------------------------
# DOCX (python-docx)
# --------------------------------------------------------------------------------------
def build_cim_docx(project: dict, fin: dict | None, path: str, site_png: str | None = None) -> str:
    from docx import Document
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn
    from docx.shared import Inches, Pt, RGBColor

    c = _content(project, fin)
    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    tmpdir = tempfile.mkdtemp(prefix="cim_")
    charts = _make_charts(project, fin, tmpdir)

    def rgb(h):
        h = h.lstrip("#")
        return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

    def shade(cell, hexcolor):
        tcPr = cell._tc.get_or_add_tcPr()
        shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear")
        shd.set(qn("w:color"), "auto")
        shd.set(qn("w:fill"), hexcolor.lstrip("#"))
        tcPr.append(shd)

    def borders(table, color=GRID):
        tbl = table._tbl
        tblPr = tbl.tblPr
        b = OxmlElement("w:tblBorders")
        for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
            e = OxmlElement(f"w:{edge}")
            e.set(qn("w:val"), "single")
            e.set(qn("w:sz"), "4")
            e.set(qn("w:color"), color.lstrip("#"))
            b.append(e)
        tblPr.append(b)

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Inches(8.5), Inches(11)
    for side in ("left_margin", "right_margin"):
        setattr(sec, side, Inches(0.7))
    sec.top_margin, sec.bottom_margin = Inches(0.6), Inches(0.6)

    st = doc.styles["Normal"]
    st.font.name = "Calibri"
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Calibri")
    st.font.size = Pt(9.5)
    st.font.color.rgb = rgb(INK)
    st.paragraph_format.space_after = Pt(3)
    for lvl, size in ((1, 14), (2, 11)):
        hs = doc.styles[f"Heading {lvl}"]
        hs.font.name = "Calibri"
        hs.font.size = Pt(size)
        hs.font.bold = True
        hs.font.color.rgb = rgb(NAVY)
        hs.paragraph_format.space_before = Pt(10 if lvl == 1 else 6)
        hs.paragraph_format.space_after = Pt(3)

    # header / footer
    hp = sec.header.paragraphs[0]
    hp.text = ""
    r = hp.add_run(f"CONFIDENTIAL  |  {c['name']}")
    r.font.size = Pt(8)
    r.font.bold = True
    r.font.color.rgb = rgb(TEAL)
    fp = sec.footer.paragraphs[0]
    r = fp.add_run("Confidential. Screening-level draft generated by software; not an offer to sell or a "
                   "solicitation of an offer to buy any security.")
    r.font.size = Pt(7)
    r.font.color.rgb = rgb(INK_MUTED)

    def para(text, size=None, bold=False, color=None, italic=False, align=None, after=None):
        p = doc.add_paragraph()
        run = p.add_run(text)
        if size:
            run.font.size = Pt(size)
        run.font.bold = bold
        run.font.italic = italic
        if color:
            run.font.color.rgb = rgb(color)
        if align:
            p.alignment = align
        if after is not None:
            p.paragraph_format.space_after = Pt(after)
        return p

    def kv(rows, w1=1.8, w2=4.9, header=None, parent=None):
        t = (parent or doc).add_table(rows=0, cols=2)
        t.alignment = WD_TABLE_ALIGNMENT.LEFT
        borders(t)
        if header:
            cells = t.add_row().cells
            m = cells[0].merge(cells[1])
            m.text = ""
            rr = m.paragraphs[0].add_run(header)
            rr.font.bold = True
            rr.font.color.rgb = RGBColor(255, 255, 255)
            shade(m, NAVY)
        for i, (k, v) in enumerate(rows):
            cells = t.add_row().cells
            cells[0].text, cells[1].text = "", ""
            rk = cells[0].paragraphs[0].add_run(str(k))
            rk.font.bold = True
            rk.font.color.rgb = rgb(NAVY)
            cells[1].paragraphs[0].add_run(str(v))
            if i % 2 == 1:
                shade(cells[0], BG_SOFT)
                shade(cells[1], BG_SOFT)
        t.autofit = False
        t.columns[0].width, t.columns[1].width = Inches(w1), Inches(w2)
        for row in t.rows:
            row.cells[0].width = Inches(w1)
            row.cells[1].width = Inches(w2)
            for cc in row.cells:
                for p in cc.paragraphs:
                    p.paragraph_format.space_after = Pt(0)
                    for rr in p.runs:
                        rr.font.size = Pt(8.5)
        if parent is None:
            doc.add_paragraph().paragraph_format.space_after = Pt(0)
        return t

    def grid(header, rows, widths, total_row=False):
        t = doc.add_table(rows=1, cols=len(header))
        borders(t)
        for i, h in enumerate(header):
            cl = t.rows[0].cells[i]
            cl.text = ""
            rr = cl.paragraphs[0].add_run(h)
            rr.font.bold = True
            rr.font.color.rgb = RGBColor(255, 255, 255)
            shade(cl, NAVY)
        for ri, r_ in enumerate(rows):
            cells = t.add_row().cells
            for i, v in enumerate(r_):
                cells[i].text = ""
                rr = cells[i].paragraphs[0].add_run(str(v))
                if i > 0:
                    cells[i].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
                if total_row and ri == len(rows) - 1:
                    rr.font.bold = True
                    shade(cells[i], TEAL_LIGHT)
                elif ri % 2 == 1:
                    shade(cells[i], BG_SOFT)
        t.autofit = False
        for i, w_ in enumerate(widths):
            t.columns[i].width = Inches(w_)
        for row in t.rows:
            for i, cl in enumerate(row.cells):
                cl.width = Inches(widths[i])
                for p in cl.paragraphs:
                    p.paragraph_format.space_after = Pt(0)
                    for rr in p.runs:
                        rr.font.size = Pt(8.5)
        doc.add_paragraph().paragraph_format.space_after = Pt(0)
        return t

    # ---- Page 1: teaser
    para("CONFIDENTIAL  |  INVESTMENT TEASER  |  " + c["date"].upper(), size=8, bold=True, color=TEAL, after=0)
    para(c["name"], size=22, bold=True, color=NAVY, after=0)
    para(c["subtitle"], size=10, color=INK_MUTED, after=6)

    kt = doc.add_table(rows=3, cols=len(c["kpis"]))
    for i, (lbl, val, sub) in enumerate(c["kpis"]):
        for j, (txt, size, bold, col) in enumerate(((lbl.upper(), 7, False, INK_MUTED),
                                                    (val, 14, True, NAVY), (sub, 8, False, TEAL))):
            cl = kt.rows[j].cells[i]
            cl.text = ""
            rr = cl.paragraphs[0].add_run(txt)
            rr.font.size = Pt(size)
            rr.font.bold = bold
            rr.font.color.rgb = rgb(col)
            cl.paragraphs[0].paragraph_format.space_after = Pt(0)
            shade(cl, BG_SOFT)
    doc.add_paragraph().paragraph_format.space_after = Pt(0)

    doc.add_heading("Investment Highlights", level=2)
    for h in c["highlights"]:
        p = doc.add_paragraph(h, style="List Bullet")
        p.paragraph_format.space_after = Pt(1)

    doc.add_heading("Project Snapshot", level=2)
    kv(c["snapshot"])

    fin_title = "Key Financials" + ("" if c["has_fin"] else " (finance model not run)")
    if site_png and os.path.exists(site_png):
        lay = doc.add_table(rows=1, cols=2)
        lc, rc = lay.rows[0].cells
        lc.width, rc.width = Inches(3.3), Inches(3.8)
        lc.paragraphs[0].add_run().add_picture(site_png, width=Inches(3.15))
        hp_ = rc.paragraphs[0]
        hr_ = hp_.add_run(fin_title)
        hr_.font.bold = True
        hr_.font.size = Pt(11)
        hr_.font.color.rgb = rgb(NAVY)
        kv(c["key_fin"], 1.55, 2.15, parent=rc)
    else:
        doc.add_heading(fin_title, level=2)
        kv(c["key_fin"])

    doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    # ---- Overview
    doc.add_heading("Project Overview", level=1)
    para(c["subtitle"], size=9, color=INK_MUTED)

    doc.add_heading("1. Site", level=2)
    para(c["site_text"])
    kv(c["site_rows"])

    doc.add_heading("2. Design", level=2)
    kv(c["design_rows"])

    doc.add_heading("3. Energy Production", level=2)
    para(c["energy_text"])
    if charts["monthly"]:
        doc.add_picture(charts["monthly"], width=Inches(5.2))
    grid(c["p_header"], c["p_rows"], [0.9, 0.7, 1.3, 1.0, 1.0])
    para(c["sigma_text"], size=8, color=INK_MUTED)

    doc.add_heading("4. Interconnection", level=2)
    para(c["ic_text"])

    doc.add_heading("5. Financing Structure", level=2)

    def su_rows(rows, total):
        out = [(k, _money(v), f"{v / total * 100:.1f}%" if total else NA) for k, v in rows]
        out.append(("Total", _money(total), "100.0%" if total else NA))
        return out

    if c["sources"]:
        grid(("Sources", "$", "%"), su_rows(c["sources"], c["sources_total"]), [3.6, 1.4, 1.0], total_row=True)
    if c["uses"]:
        grid(("Uses", "$", "%"), su_rows(c["uses"], c["uses_total"]), [3.6, 1.4, 1.0], total_row=True)
    if not (c["sources"] or c["uses"]):
        para("Sources and uses: n/a (finance model not run).")
    kv(c["fin_terms"])

    doc.add_heading("6. Projected Cash Flows", level=2)
    if charts["cashflow"]:
        doc.add_picture(charts["cashflow"], width=Inches(6.6))
        para("P50 case. CFADS = cash flow available for debt service. Debt service is sculpted to the "
             "target DSCR over the tenor.", size=8, color=INK_MUTED)
    else:
        para("Annual cash flows: n/a (finance model not run).")

    doc.add_heading("7. Key Risks & Mitigants", level=2)
    grid(("Risk", "Mitigant / next step"), c["risks"], [2.9, 4.0])
    # left-align risk mitigant column
    t = doc.tables[-1]
    for row in t.rows:
        row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.LEFT

    doc.add_heading("8. Assumptions & Disclaimer", level=2)
    if c["assumptions"]:
        for a in c["assumptions"]:
            p = doc.add_paragraph(a, style="List Number")
            p.paragraph_format.space_after = Pt(1)
            for rr in p.runs:
                rr.font.size = Pt(8.5)
    else:
        para("No assumptions recorded.", size=8.5)
    p = doc.add_paragraph()
    r1 = p.add_run("Disclaimer. ")
    r1.bold = True
    r1.font.size = Pt(8.5)
    r2 = p.add_run(c["disclaimer"])
    r2.font.size = Pt(8.5)
    r2.font.color.rgb = rgb(INK_MUTED)

    doc.core_properties.title = f"{c['name']} - Confidential Information Memorandum"
    doc.core_properties.author = "Solar Site Planner"
    doc.save(path)
    return path


__all__ = ["build_cim_pdf", "build_cim_docx", "render_site_png"]
