"""Main-page option panels: Basic (the handful of choices that define the project) and
Advanced (every engineering and finance assumption). Returns a single options dict."""
from __future__ import annotations

import copy

import streamlit as st

from core.schema import DEFAULT_FINANCE, INPUT_RANGES, PROJECT_SPECIFIC, TECHNOLOGIES

# (key, label, step, format, help) — numeric finance inputs shown in Advanced, by group
FIN_GROUPS = {
    "Capex": [
        ("tracker_adder_per_wdc", "Tracker adder ($/Wdc, $/Wdc method)", 0.01, "%.2f", None),
        ("module_price_per_wdc", "Build-up: modules ($/Wdc)", 0.01, "%.2f", None),
        ("racking_tracker_per_wdc", "Build-up: tracker structure ($/Wdc)", 0.01, "%.2f", "Excludes piles."),
        ("racking_fixed_per_wdc", "Build-up: fixed racking ($/Wdc)", 0.01, "%.2f", "Excludes piles."),
        ("pile_cost_each", "Build-up: pile installed ($ each)", 10.0, "%.0f", None),
        ("inverter_per_wac", "Build-up: inverter / MV skid ($/Wac)", 0.005, "%.3f", None),
        ("dc_cable_per_m", "Build-up: DC collection ($/m)", 0.25, "%.2f", None),
        ("mv_cable_per_m", "Build-up: MV collection ($/m)", 5.0, "%.0f", None),
        ("road_per_km", "Build-up: roads ($/km)", 10_000.0, "%.0f", None),
        ("fence_per_km", "Build-up: fence ($/km)", 5_000.0, "%.0f", None),
        ("pv_install_other_per_wdc", "Build-up: install, civil, EPC margin ($/Wdc)", 0.01, "%.2f", None),
        ("dc_premium_per_wdc", "Domestic content premium ($/Wdc)", 0.01, "%.2f",
         "Extra module/tracker cost to qualify for the domestic content adder (app-level input)."),
        ("dev_cost_pct", "Development (% of hard costs)", 0.5, "%.1f", None),
        ("contingency_pct", "Contingency (% of hard costs)", 0.5, "%.1f", None),
        ("land_purchase", "Land purchase ($, 0 = lease)", 100_000.0, "%.0f", None),
    ],
    "Opex": [
        ("pv_opex_per_kwdc_yr", "PV O&M ($/kWdc-yr)", 0.5, "%.1f", None),
        ("bess_opex_per_kwh_yr", "BESS O&M ($/kWh-yr)", 0.5, "%.1f", None),
        ("bess_augmentation_per_kwh_yr", "BESS augmentation reserve ($/kWh-yr)", 0.5, "%.1f", None),
        ("land_lease_per_acre_yr", "Land lease ($/acre-yr)", 50.0, "%.0f", None),
        ("property_tax_pct_capex", "Property tax (% of capex/yr)", 0.05, "%.2f", None),
        ("opex_escalator_pct", "Opex escalator (%/yr)", 0.25, "%.2f", None),
        ("degradation_pct", "PV degradation (%/yr)", 0.05, "%.2f", None),
    ],
    "Revenue detail": [
        ("ppa_escalator_pct", "PPA escalator (%/yr)", 0.25, "%.2f", None),
        ("merchant_escalator_pct", "Merchant escalator (%/yr)", 0.25, "%.2f", None),
        ("rec_price_mwh", "REC value in merchant years ($/MWh)", 0.5, "%.1f", None),
        ("bess_toll_per_kw_month", "BESS toll / RA ($/kW-month)", 0.5, "%.2f", None),
        ("bess_toll_term_yrs", "BESS toll term (yrs)", 1, "%d", None),
        ("bess_merchant_spread_mwh", "BESS arbitrage spread ($/MWh)", 1.0, "%.1f", None),
        ("bess_cycles_per_yr", "BESS cycles / yr", 10, "%d", None),
        ("bess_rte_pct", "BESS round-trip efficiency (%)", 0.5, "%.1f", None),
        ("bess_revenue_escalator_pct", "BESS revenue escalator (%/yr)", 0.25, "%.2f", None),
    ],
    "Tax & incentives": [
        ("itc_pct", "ITC base rate (%)", 1.0, "%.1f", None),
        ("itc_eligible_pct", "ITC-eligible share of capex (%)", 1.0, "%.1f", None),
        ("itc_transfer_price", "ITC transfer price ($ per $1)", 0.01, "%.2f", None),
        ("ptc_rate_mwh", "PTC rate yr 1 ($/MWh)", 0.5, "%.2f", "Before EC/DC adders (each ×1.1)."),
        ("ptc_escalator_pct", "PTC inflation adj. (%/yr)", 0.25, "%.2f", None),
        ("ptc_term_yrs", "PTC term (yrs)", 1, "%d", None),
        ("ptc_transfer_price", "PTC transfer price ($ per $1)", 0.01, "%.2f", None),
        ("tax_rate_pct", "Tax rate (%)", 0.5, "%.1f", None),
        ("macrs_bonus_pct", "Bonus depreciation (%)", 5.0, "%.0f", None),
        ("depreciation_years", "Straight-line years", 1, "%d", None),
        ("te_target_irr_pct", "Tax equity target IRR (%)", 0.25, "%.2f", None),
        ("te_pre_flip_alloc_pct", "TE pre-flip tax allocation (%)", 1.0, "%.0f", None),
        ("te_pre_flip_cash_pct", "TE pre-flip cash allocation (%)", 1.0, "%.0f", None),
        ("te_post_flip_pct", "TE post-flip allocation (%)", 1.0, "%.0f", None),
        ("te_max_pct_of_cost", "TE max (% of project cost)", 1.0, "%.0f", None),
        ("te_dro_pct", "TE deficit restoration obligation (% of investment)", 5.0, "%.0f",
         "How far the TE capital account may go negative (plus its share of minimum gain from "
         "OpCo debt). Losses beyond it are reallocated to the sponsor."),
    ],
    "Debt & timing": [
        ("construction_months", "Construction period (months)", 1, "%d", None),
        ("construction_loan_pct", "Construction loan (% of costs)", 1.0, "%.0f", None),
        ("construction_loan_rate_pct", "Construction loan rate (%)", 0.25, "%.2f", None),
        ("construction_fee_pct", "Construction loan fee (%)", 0.25, "%.2f", None),
        ("debt_tenor_yrs", "Term debt tenor (yrs)", 1, "%d", None),
        ("dscr_target_p50", "Target DSCR on P50", 0.05, "%.2f", None),
        ("dscr_target_p99", "Target DSCR on P99", 0.05, "%.2f", None),
        ("debt_fee_pct", "Term debt fee (%)", 0.25, "%.2f", None),
        ("max_gearing_pct", "Max gearing (%)", 1.0, "%.0f", None),
        ("cod_year", "COD year", 1, "%d", None),
        ("project_life_yrs", "Project life (yrs)", 1, "%d", None),
        ("discount_rate_pct", "Equity discount rate (%)", 0.25, "%.2f", None),
        ("dscr_merchant", "Target DSCR on merchant CFADS", 0.05, "%.2f",
         "Debt is sculpted to contracted CFADS / contracted DSCR + merchant CFADS / this."),
        ("merchant_haircut_pct", "Lender merchant price haircut (%)", 1.0, "%.0f", None),
        ("conversion_fee_pct", "Term conversion fee (%)", 0.25, "%.2f", None),
        ("bridge_rate_pct", "ITC bridge loan rate (%)", 0.25, "%.2f", None),
        ("equity_lc_fee_pct", "Equity LC fee (%/yr, back-ended)", 0.25, "%.2f", None),
        ("dsra_months", "DSRA (months of debt service)", 1.0, "%.0f", None),
        ("om_reserve_months", "O&M reserve (months of opex)", 1.0, "%.0f", None),
        ("reserve_interest_pct", "Reserve interest (%)", 0.25, "%.2f", None),
        ("cash_sweep_pct_merchant", "Cash sweep in merchant years (%)", 5.0, "%.0f", None),
        ("lockup_dscr", "Distribution lock-up DSCR", 0.05, "%.2f", None),
    ],
    "Back-leverage (HoldCo)": [
        ("bl_rate_pct", "Back-leverage rate (%)", 0.25, "%.2f", None),
        ("bl_tenor_yrs", "Back-leverage tenor (yrs)", 1, "%d", None),
        ("bl_dscr_target", "HoldCo DSCR on P50 distributions", 0.05, "%.2f", None),
        ("bl_dscr_p99", "HoldCo DSCR on P99 distributions", 0.05, "%.2f", None),
        ("bl_fee_pct", "Back-leverage fee (%)", 0.25, "%.2f", None),
        ("bl_max_pct_of_cost", "Back-leverage max (% of project cost)", 1.0, "%.0f", None),
    ],
    "Valuation": [
        ("discount_rate_contracted_pct", "Discount rate, contracted CF (%)", 0.25, "%.2f", None),
        ("discount_rate_merchant_pct", "Discount rate, merchant CF (%)", 0.25, "%.2f", None),
        ("terminal_value_multiple", "Terminal value (× final-yr EBITDA)", 0.5, "%.1f", None),
        ("decom_cost", "Decommissioning, net of salvage ($)", 250_000.0, "%.0f", None),
    ],
}
EXTRA_DEFAULTS = {"dc_premium_per_wdc": 0.05}

REGIONS = ("Auto-detect", "United States", "Outside US")

# (key, label, min, max, step, format) — the quick-start sliders on the Basic tab
QUICK_SLIDERS = [
    ("pv_capex_per_wdc", "PV EPC ($/Wdc)", 0.60, 1.80, 0.01, "%.2f"),
    ("bess_capex_per_kwh", "BESS installed ($/kWh)", 120.0, 500.0, 5.0, "%.0f"),
    ("merchant_price_mwh", "Merchant price yr 1 ($/MWh)", 10.0, 120.0, 1.0, "%.0f"),
    ("debt_rate_pct", "Term debt rate (%)", 3.0, 10.0, 0.05, "%.2f"),
]

QUICK_HELP = {"pv_capex_per_wdc": "All-in PV EPC. Used when the PV capex method is $/Wdc, or when the layout has no "
                                  "engineering quantities; otherwise PV EPC is built up from the layout "
                                  "(Advanced → Capex)."}


def _range_help(key, help_):
    """Append the benchmark range (and a confirm flag for deal terms) to an input's help."""
    rng = INPUT_RANGES.get(key)
    parts = [help_] if help_ else []
    if rng:
        lo, hi, src = rng
        parts.append(f"Typical: {lo:,g}" + ("" if lo == hi else f" to {hi:,g}") + f" ({src}).")
    if key in PROJECT_SPECIFIC:
        parts.append("Project-specific: confirm for this deal.")
    return " ".join(parts) or None


def _num(key, label, step, fmt, help_):
    help_ = _range_help(key, help_)
    default = DEFAULT_FINANCE.get(key, EXTRA_DEFAULTS.get(key))
    if default is None:
        default = 0
    if fmt == "%d":
        return int(st.number_input(label, value=int(default), step=int(step), key=f"fin_{key}", help=help_))
    return st.number_input(label, value=float(default), step=float(step), format=fmt,
                           key=f"fin_{key}", help=help_)


def render(context: dict) -> dict:
    """context: {'us': bool, 'ec': dict|None}. Returns opts with 'fin' (finance inputs)."""
    o: dict = {}
    fin = copy.deepcopy(DEFAULT_FINANCE)
    us = context.get("us", True)

    basic, adv = st.tabs(["⚙️ Basic options", "🛠️ Advanced options"])
    with basic:
        q = st.columns([1.25, 1, 1, 1, 1])
        with q[0]:
            o["region"] = st.radio("Project region", REGIONS, horizontal=True, key="region",
                                   help="Auto-detect uses the site location after Run analysis. Outside US "
                                        "turns off US tax credits (ITC/PTC), uses straight-line depreciation and "
                                        "PVGIS production, and skips US-only screens (FEMA, queue, energy community).")
        if o["region"] != "Auto-detect":
            us = o["region"] == "United States"
        o["us"] = us
        o["us_override"] = None if o["region"] == "Auto-detect" else us
        for col, (k, lbl, lo, hi, step, fmt) in zip(q[1:], QUICK_SLIDERS):
            with col:
                fin[k] = st.slider(lbl, lo, hi, float(DEFAULT_FINANCE[k]), step, format=fmt,
                                   key=f"fin_{k}", help=_range_help(k, QUICK_HELP.get(k)))
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            st.markdown("**Design**")
            o["tech"] = st.radio("Technology", TECHNOLOGIES, index=1, key="tech")
            o["target_mwac"] = st.number_input("Target MWac (0 = fill site)", 0.0, 5000.0, 0.0, 5.0, key="target")
            o["dc_ac"] = st.slider("DC/AC ratio", 1.00, 1.60, 1.30, 0.01, key="dcac")
        with c2:
            st.markdown("**Storage**")
            o["bess_on"] = st.toggle("Include BESS", True, key="bess_on")
            o["bess_mw"] = st.number_input("BESS power (MW)", 0.0, 5000.0, 50.0, 5.0, key="bess_mw",
                                           disabled=not o["bess_on"])
            o["bess_h"] = st.number_input("Duration (h)", 1.0, 12.0, 4.0, 0.5, key="bess_h",
                                          disabled=not o["bess_on"])
            fin["bess_revenue_mode"] = st.selectbox("BESS revenue", ["Tolling / capacity", "Merchant arbitrage"],
                                                    key="bess_rev", disabled=not o["bess_on"])
        with c3:
            st.markdown("**Revenue**")
            fin["revenue_mode"] = st.selectbox("PV revenue", ["PPA then merchant", "Merchant only"], key="rev_mode")
            ppa = fin["revenue_mode"] != "Merchant only"
            fin["ppa_price_mwh"] = st.slider("PPA price ($/MWh)", 20.0, 150.0, 55.0, 0.5, key="ppa", disabled=not ppa,
                                             help=_range_help("ppa_price_mwh", None))
            fin["ppa_term_yrs"] = int(st.number_input("PPA term (yrs)", 1, 40, 20, 1, key="ppa_term", disabled=not ppa))
            o["case"] = st.selectbox("Energy case", ["P50", "P75", "P90", "P99"], key="case")
        with c4:
            st.markdown("**Tax credits & structure**")
            regime_default = 0 if us else 1
            fin["incentive_regime"] = st.selectbox("Incentive regime", ["US IRA", "None"], index=regime_default,
                                                   key=f"regime_{int(us)}",
                                                   help="'None' for projects outside the US (no ITC/PTC).")
            on = fin["incentive_regime"] == "US IRA"
            fin["pv_credit_type"] = st.radio("PV credit", ["ITC", "PTC"], horizontal=True, key="credit", disabled=not on)
            fin["tax_structure"] = st.selectbox("Monetization", ["Transfer", "Tax equity partnership flip", "Self-use"],
                                                key="tax_struct", disabled=not on)
            fin["itc_monetization"] = "Self-use" if fin["tax_structure"] == "Self-use" else "Transfer"
            ec = context.get("ec") or {}
            ec_auto = ec.get("status") == "Yes"
            ec_help = f"Lookup: {ec.get('status', 'not run')} — {ec.get('notes', '')}"[:300]
            fin["itc_energy_community"] = st.checkbox("Energy community adder (+10)", value=ec_auto,
                                                      key=f"ec_{ec.get('status', 'na')}", help=ec_help, disabled=not on)
            fin["solar_construction_started"] = st.checkbox(
                "PV construction started by 7/4/2026", True, key="bc_started", disabled=not on,
                help="OBBBA (2025): otherwise PV credits need the project in service by end-2027. "
                     "Storage keeps the ITC. Confirm with tax counsel.")
            fin["itc_domestic_content"] = st.checkbox("Domestic content adder (+10)", False, key="dc",
                                                      help="Adds the domestic content cost premium (Advanced → Capex).",
                                                      disabled=not on)
            fin["debt_structure"] = st.selectbox(
                "Debt structure", ["Project-level term loan", "HoldCo back-leverage",
                                   "Both (OpCo senior + HoldCo back-leverage)"], key="debt_struct",
                help="OpCo senior debt sized on CFADS, HoldCo back-leverage sized on sponsor distributions, or both.")

    with adv:
        a1, a2, a3 = st.columns(3)
        with a1:
            with st.expander("Layout & site screening", expanded=True):
                tr = o["tech"].startswith("Single")
                o["gcr"] = st.slider("Ground coverage ratio", 0.20, 0.60, 0.35 if tr else 0.45, 0.01, key=f"gcr_{tr}")
                o["tilt"] = st.slider("Fixed tilt (deg)", 5, 40, 25, key="tilt", disabled=tr)
                o["row_rotation"] = float(st.slider(
                    "Rotate rows (° from N-S tracker / due-south fixed)", -45, 45, 0, 1, key="row_rot",
                    help="Site-wide row heading when no array blocks are drawn. Draw blocks on the map to set "
                         "a heading per block. Off-ideal headings carry a small yield penalty."))
                o["tracker_angle"] = st.slider("3D view tracker angle (deg)", -60, 60, 25, key="trk_ang", disabled=not tr)
                o["module_w"] = st.number_input("Module rating (W)", 300, 800, 600, 5, key="mod_w")
                o["slope_limit"] = st.slider("Max slope (%)", 2.0, 25.0, 10.0 if tr else 15.0, 0.5, key=f"slope_{tr}")
                o["north_limit"] = st.slider("Max north-facing slope (%)", 1.0, 25.0, 5.0, 0.5, key="north",
                                             help="Fixed tilt only (equator-facing in the south).")
                o["setback"] = st.number_input("Perimeter setback (m)", 0.0, 300.0, 30.0, 5.0, key="setback")
                o["detailed"] = st.toggle(
                    "Engineering layout (trackers, roads, power blocks, gen-tie)", True, key="detailed",
                    help="Places whole trackers / tables, internal roads, inverter skids, BESS containers, the "
                         "substation and a routed gen-tie, with quantities. Off = simple row fill with a packing factor.")
                o["road_width_m"] = st.number_input("Internal road width (m)", 3.0, 12.0, 6.0, 0.5, key="road_w",
                                                    disabled=not o["detailed"])
                o["inverter_mwac"] = st.select_slider("Power block size (MWac per inverter skid)",
                                                      [2.5, 3.0, 3.6, 4.0, 4.4, 5.0], 4.0, key="inv_mwac",
                                                      disabled=not o["detailed"])
                o["max_axis_slope_pct"] = st.slider(
                    "Max grade along tracker axis / table (%)", 3.0, 20.0, 10.0 if tr else 15.0, 0.5,
                    key=f"axis_slope_{tr}", disabled=not o["detailed"],
                    help="Trackers / tables on steeper ground along their length are dropped (typical 1P tracker "
                         "limit 8-15% N-S).")
                o["packing"] = st.slider("Packing factor", 0.60, 1.00, 0.88, 0.01, key="packing",
                                         disabled=o["detailed"],
                                         help="Simple mode only. The engineering layout places roads and gaps explicitly.")
                o["screen_wetlands"] = st.checkbox("Exclude wetlands / water", True, key="sw")
                o["wetland_buffer"] = st.number_input("Wetland buffer (m)", 0.0, 200.0, 15.0, 5.0, key="wb")
                o["screen_flood"] = st.checkbox("Exclude FEMA 100-yr flood zones (US)", True, key="sf")
            with st.expander("Production"):
                o["use_api"] = st.checkbox("Use online production model (PVWatts / PVGIS)", True, key="use_api")
                o["losses"] = st.slider("System losses (%)", 5.0, 25.0, 14.0, 0.5, key="losses")
                o["avail"] = st.slider("Availability (%)", 90.0, 100.0, 99.0, 0.1, key="avail")
                o["sig_iav"] = st.slider("Interannual variability σ (%)", 2.0, 10.0, 5.0, 0.1, key="iav")
                o["sig_mod"] = st.slider("Model / data uncertainty σ (%)", 0.0, 10.0, 3.0, 0.1, key="sigm")
        with a2:
            with st.expander("Interconnection", expanded=True):
                o["radius"] = st.slider("Search radius (km)", 5, 80, 25, key="radius")
                o["min_kv"] = st.selectbox("Minimum voltage (kV)", [34.5, 69, 115, 138, 230, 345], index=1, key="minkv")
                o["manual_poi"] = st.text_input("Override POI ('lat, lon')", key="mpoi")
                o["auto_ic_cost"] = st.checkbox("Use estimated gen-tie / POI costs", True, key="autoic",
                                                help="From voltage-class rules of thumb. Untick to use the two inputs below.")
                fin["interconnection_fixed"] = st.number_input("POI / network upgrades ($)", value=3_000_000.0,
                                                               step=250_000.0, format="%.0f", key="icfix",
                                                               disabled=o["auto_ic_cost"])
                fin["gen_tie_per_mile"] = st.number_input("Gen-tie ($/mile)", value=1_500_000.0, step=100_000.0,
                                                          format="%.0f", key="gtpm", disabled=o["auto_ic_cost"])
            for g in ("Capex", "Opex"):
                with st.expander(g):
                    if g == "Capex":
                        fin["capex_method"] = st.radio(
                            "PV capex method", ["Quantity build-up", "$/Wdc all-in"], key="capex_method",
                            horizontal=True,
                            help="Quantity build-up prices the engineering layout's piles, inverters, cable, roads "
                                 "and fence plus $/Wdc modules, racking and install. Falls back to $/Wdc all-in "
                                 "(the PV EPC slider) when the layout has no quantities.")
                    for k, lbl, step, fmt, h in FIN_GROUPS[g]:
                        fin[k] = _num(k, lbl, step, fmt, h)
        with a3:
            with st.expander("Construction & debt structure", expanded=True):
                fin["construction_takeout"] = st.selectbox("Construction loan at COD", ["Refinanced at COD", "Term conversion"],
                                                           key="takeout", help="Term conversion: construction loan converts "
                                                           "into the term loan (capped at its balance) with a conversion fee.")
                fin["equity_funding"] = st.selectbox("Construction equity funding",
                                                     ["Upfront (pro-rata)", "Equity first", "Back-ended (LC-backed)"], key="eqfund")
                fin["itc_bridge"] = st.checkbox("ITC bridge loan during construction", False, key="bridge")
                fin["tenor_within_ppa"] = st.checkbox("Cap debt tenor at PPA term", False, key="tenor_ppa")
            for g in ("Revenue detail", "Tax & incentives", "Debt & timing", "Back-leverage (HoldCo)", "Valuation"):
                with st.expander(g, expanded=(g == "Tax & incentives")):
                    if g == "Revenue detail":
                        curve = st.text_input("Merchant curve override ($/MWh by op. year, comma-sep)", key="curve")
                        if curve.strip():
                            try:
                                fin["merchant_curve"] = [float(x) for x in curve.split(",") if x.strip()]
                            except ValueError:
                                st.warning("Could not parse the merchant curve.")
                    if g == "Tax & incentives":
                        fin["depreciation_method"] = st.selectbox(
                            "Depreciation", ["5-yr MACRS", "Straight-line (years)"],
                            index=0 if us else 1, key=f"dep_{int(us)}")
                        fin["te_flip_mode"] = st.selectbox(
                            "Tax equity flip trigger", ["Target IRR (yield-based)", "Fixed year"], key="flip_mode",
                            help="Yield-based: flips once the TE reaches its target IRR, no earlier than the target year.")
                        flip = st.number_input("Target flip year (0 = auto: ITC 6 / PTC term)", 0, 30, 0, 1, key="flip")
                        fin["te_flip_year"] = int(flip) or None
                        fin["te_buyout"] = st.checkbox("Sponsor buys out tax equity at the flip", False, key="te_buyout",
                                                       help="Price = NPV at the TE target IRR of its post-flip share.")
                        fin["currency"] = st.text_input("Currency label", "USD" if us else "USD", key="ccy")
                    for k, lbl, step, fmt, h in FIN_GROUPS[g]:
                        fin[k] = _num(k, lbl, step, fmt, h)

    # domestic content premium flows into PV capex
    if fin.get("itc_domestic_content") and fin["incentive_regime"] == "US IRA":
        fin["pv_capex_per_wdc"] = fin["pv_capex_per_wdc"] + fin.get("dc_premium_per_wdc", 0.0)
        fin["module_price_per_wdc"] = fin["module_price_per_wdc"] + fin.get("dc_premium_per_wdc", 0.0)
    fin.pop("dc_premium_per_wdc", None)
    o["fin"] = fin
    return o
