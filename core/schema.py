"""Shared data contract between the site analysis, finance model, Excel export and CIM.

Everything downstream of the map consumes a single ``project`` dict shaped like
``sample_project()``. Keep keys stable: the Excel builder and CIM generator rely on them.
All assumptions that are guesses (not pulled from a live data source) are flagged in
``ASSUMPTION_NOTES`` so the UI, Excel and CIM can print them.
"""
from __future__ import annotations

import copy

# --------------------------------------------------------------------------------------
# Finance defaults (sidebar-editable). Units in the key suffix where helpful.
# --------------------------------------------------------------------------------------
DEFAULT_FINANCE = {
    # Timing
    "cod_year": 2028,                 # first full operating year
    "construction_months": 12,
    "project_life_yrs": 35,

    # Capex
    "pv_capex_per_wdc": 1.05,         # $/Wdc all-in EPC (modules, racking, BOS, labor)
    "tracker_adder_per_wdc": 0.08,    # $/Wdc added when single-axis tracker selected
    # PV EPC from layout quantities (used when capex_method = "Quantity build-up" and the
    # engineering layout supplied quantities; otherwise pv_capex_per_wdc + tracker adder)
    "capex_method": "Quantity build-up",
    "module_price_per_wdc": 0.30,     # $/Wdc delivered modules
    "racking_tracker_per_wdc": 0.16,  # $/Wdc tracker structure, motors, controls (ex piles)
    "racking_fixed_per_wdc": 0.10,    # $/Wdc fixed-tilt table structure (ex piles)
    "pile_cost_each": 300.0,          # $ per driven pile, installed
    "inverter_per_wac": 0.06,         # $/Wac inverter / MV skid
    "dc_cable_per_m": 4.0,            # $/m DC collection (strings, harnesses, combiners)
    "mv_cable_per_m": 60.0,           # $/m 34.5 kV collection, trenched
    "road_per_km": 200_000.0,         # $/km gravel access road (~6 m)
    "fence_per_km": 60_000.0,         # $/km 2.1 m chain-link security fence
    "pv_install_other_per_wdc": 0.45, # $/Wdc install labor, civil, engineering, EPC overhead + margin
    "bess_capex_per_kwh": 280.0,      # $/kWh installed (AC block, PCS, EPC)
    "interconnection_fixed": 3_000_000.0,   # $ substation / network upgrades (screening estimate)
    "gen_tie_per_mile": 1_500_000.0,  # $/mile of gen-tie line
    "dev_cost_pct": 4.0,              # % of hard costs: development, legal, permitting
    "contingency_pct": 5.0,           # % of hard costs
    "land_purchase": 0.0,             # $ if buying land instead of leasing

    # Opex
    "pv_opex_per_kwdc_yr": 16.0,      # $/kWdc-yr O&M + asset mgmt + insurance
    "bess_opex_per_kwh_yr": 7.0,      # $/kWh-yr
    "land_lease_per_acre_yr": 900.0,  # $/acre-yr on gross acres
    "property_tax_pct_capex": 0.5,    # % of capex per year (simple proxy)
    "opex_escalator_pct": 2.5,
    "degradation_pct": 0.5,           # PV annual degradation
    "bess_augmentation_per_kwh_yr": 3.0,  # $/kWh-yr reserve for augmentation

    # Revenue: PV energy
    "revenue_mode": "PPA then merchant",   # "PPA then merchant" | "Merchant only"
    "ppa_price_mwh": 55.0,
    "ppa_escalator_pct": 2.0,
    "ppa_term_yrs": 20,
    "merchant_price_mwh": 42.0,       # year-1 merchant / tail price (capture price, $/MWh)
    "merchant_escalator_pct": 2.0,
    "merchant_curve": None,           # optional list of $/MWh by operating year; overrides price/escalator
    "rec_price_mwh": 3.0,             # REC/environmental attribute value outside the PPA

    # Revenue: BESS
    "bess_revenue_mode": "Tolling / capacity",   # "Tolling / capacity" | "Merchant arbitrage"
    "bess_toll_per_kw_month": 9.0,    # $/kW-month contracted tolling or RA value
    "bess_toll_term_yrs": 15,
    "bess_merchant_spread_mwh": 45.0, # $/MWh average daily arbitrage spread if merchant
    "bess_cycles_per_yr": 330,
    "bess_rte_pct": 86.0,
    "bess_revenue_escalator_pct": 1.5,

    # Tax / incentives
    "itc_pct": 30.0,                  # base + bonus adders, user toggles
    "itc_energy_community": False,    # +10%
    "itc_domestic_content": False,    # +10%
    "itc_eligible_pct": 95.0,         # % of capex that is ITC-eligible basis
    "itc_monetization": "Transfer",   # "Transfer" (sell credits) | "Self-use"
    "itc_transfer_price": 0.92,       # $ received per $1 of credit
    "tax_rate_pct": 25.0,             # combined federal + state
    "macrs_bonus_pct": 0.0,           # bonus depreciation % (2025 law phase-down; default 0)
    "solar_construction_started": True,  # OBBBA: PV began construction by 7/4/2026 (else PIS by 2027)
    "incentive_regime": "US IRA",     # "US IRA" | "None" (no ITC/PTC, e.g. non-US projects)
    "pv_credit_type": "ITC",          # "ITC" | "PTC" for the PV portion (BESS always ITC)
    "ptc_rate_mwh": 27.5,             # PTC $/MWh year 1 (prevailing wage, inflation-adjusted)
    "ptc_escalator_pct": 2.0,         # annual PTC inflation adjustment
    "ptc_term_yrs": 10,
    "ptc_transfer_price": 0.95,       # $ received per $1 of PTC when transferred
    "tax_structure": "Transfer",      # "Transfer" | "Tax equity partnership flip" | "Self-use"
                                      # (supersedes itc_monetization when present)
    "te_target_irr_pct": 7.0,         # tax equity after-tax target IRR (sizes the investment)
    "te_flip_year": None,             # last pre-flip operating year; None = auto (ITC 6, PTC 11)
    "te_pre_flip_alloc_pct": 99.0,    # tax-equity share of taxable income/loss and credits pre-flip
    "te_pre_flip_cash_pct": 10.0,     # tax-equity share of cash after debt service pre-flip
    "te_post_flip_pct": 5.0,          # tax-equity share of tax items and cash after the flip
    "te_max_pct_of_cost": 45.0,       # cap on TE investment as % of total project cost
    "te_flip_mode": "Target IRR (yield-based)",  # "Target IRR (yield-based)" | "Fixed year"
    "te_dro_pct": 15.0,               # TE deficit restoration obligation, % of TE investment
    "te_buyout": False,               # sponsor buys out the TE's post-flip interest at the flip
    "equity_warning_pct": 10.0,       # flag when sponsor equity < this % of total project cost
    "depreciation_method": "5-yr MACRS",   # "5-yr MACRS" | "Straight-line (years)"
    "depreciation_years": 20,         # used when depreciation_method is straight-line
    "currency": "USD",                # label only (Excel headers / units)

    # Construction financing
    "construction_loan_pct": 80.0,    # % of construction costs funded by construction loan
    "construction_loan_rate_pct": 7.5,
    "construction_fee_pct": 1.0,

    # Term debt
    "debt_rate_pct": 6.25,
    "debt_tenor_yrs": 18,
    "dscr_target_p50": 1.30,
    "dscr_target_p99": 1.00,
    "debt_fee_pct": 1.5,
    "max_gearing_pct": 75.0,          # cap on debt / total project cost

    # Debt structure (round 3)
    "debt_structure": "Project-level term loan",
                                      # "Project-level term loan" | "HoldCo back-leverage"
                                      # | "Both (OpCo senior + HoldCo back-leverage)"
    "dscr_merchant": 2.00,            # P50 DSCR applied to the merchant share of CFADS
                                      # (dscr_target_p50 is the contracted DSCR; alias dscr_contracted)
    "merchant_haircut_pct": 0.0,      # haircut on merchant revenue in the lender cases only
    "tenor_within_ppa": False,        # cap senior and back-leverage tenor at the PPA term
    "bl_rate_pct": 7.25,              # HoldCo back-leverage all-in rate
    "bl_tenor_yrs": 15,
    "bl_dscr_target": 1.40,           # on P50 sponsor distributions
    "bl_dscr_p99": 1.10,              # on P99 sponsor distributions
    "bl_fee_pct": 2.0,                # upfront fee, % of back-leverage amount
    "bl_max_pct_of_cost": 35.0,       # cap: back-leverage <= % of project cost before fees/reserves

    # Construction financing (round 3)
    "construction_takeout": "Refinanced at COD",   # "Refinanced at COD" | "Term conversion"
    "conversion_fee_pct": 0.5,        # % of converted term loan (replaces debt_fee_pct)
    "itc_bridge": False,              # bridge loan funds equity draws up to ITC value x transfer price
    "bridge_rate_pct": 7.0,
    "equity_funding": "Upfront (pro-rata)",  # "Upfront (pro-rata)" | "Equity first"
                                             # | "Back-ended (LC-backed)"
    "equity_lc_fee_pct": 1.5,         # %/yr on committed equity during construction (back-ended)

    # Reserves, sweep, covenants (round 3)
    "dsra_months": 6.0,               # months of year-1 senior debt service, funded at COD
    "om_reserve_months": 3.0,         # months of year-1 opex, funded at COD
    "reserve_interest_pct": 3.0,      # interest earned on reserve balances
    "cash_sweep_pct_merchant": 0.0,   # % of merchant-period cash after DS that prepays senior debt
    "lockup_dscr": 1.10,              # distribution lock-up DSCR test (counted, not trapped)

    # Terminal value / end of life (round 3)
    "terminal_value_multiple": 0.0,   # x final-year EBITDA, received at end of life
    "decom_cost": 0.0,                # decommissioning cost net of salvage, paid at end of life

    # Returns
    "discount_rate_pct": 8.0,
    "discount_rate_contracted_pct": 7.0,   # valuation of contracted cash flows
    "discount_rate_merchant_pct": 10.0,    # valuation of merchant cash flows (+ terminal value)
}

# Inputs that are genuinely deal-specific (yellow: confirm before relying on the model).
# Every other former placeholder is a market benchmark with a typical range.
PROJECT_SPECIFIC = {
    "interconnection_fixed", "land_purchase", "land_lease_per_acre_yr", "ppa_price_mwh",
    "ppa_escalator_pct", "ppa_term_yrs", "bess_toll_per_kw_month", "bess_toll_term_yrs",
    "solar_construction_started", "te_flip_year", "te_dro_pct", "decom_cost",
}

SRC_LBNL = "LBNL Utility-Scale Solar / NREL ATB"
SRC_MKT = "Market terms 2025-26"
# key: (low, high, source). Percent inputs in percent points, like DEFAULT_FINANCE.
INPUT_RANGES = {
    "construction_months": (9, 18, "Typical 50-200 MW build"),
    "pv_capex_per_wdc": (0.95, 1.30, SRC_LBNL + "; tariff / FEOC sensitive"),
    "tracker_adder_per_wdc": (0.05, 0.12, SRC_LBNL),
    "module_price_per_wdc": (0.22, 0.38, "PV module price indices, US delivered; tariff / FEOC sensitive"),
    "racking_tracker_per_wdc": (0.12, 0.22, "Tracker OEM pricing, ex foundations"),
    "racking_fixed_per_wdc": (0.07, 0.14, "Fixed-tilt racking pricing, ex foundations"),
    "pile_cost_each": (200, 450, "Driven W6 steel pile, supply + install; pre-drill / refusal costs more"),
    "inverter_per_wac": (0.04, 0.09, "Central / string inverter + MV skid"),
    "dc_cable_per_m": (2.5, 6.0, "DC harness + homerun, installed"),
    "mv_cable_per_m": (40, 90, "34.5 kV direct-burial, trenched"),
    "road_per_km": (120_000, 300_000, "Gravel road on compacted subgrade"),
    "fence_per_km": (40_000, 90_000, "Chain-link with barbed wire, installed"),
    "pv_install_other_per_wdc": (0.35, 0.60, "Install labor, civil, engineering, EPC overhead + margin"),
    "bess_capex_per_kwh": (200, 350, "NREL ATB / BNEF, 4-h AC block installed"),
    "interconnection_fixed": (1_000_000, 15_000_000, "Utility study; network upgrades dominate"),
    "gen_tie_per_mile": (1_000_000, 3_000_000, "69-230 kV overhead line"),
    "dev_cost_pct": (3, 8, SRC_MKT),
    "contingency_pct": (3, 10, SRC_MKT),
    "pv_opex_per_kwdc_yr": (12, 22, SRC_LBNL + "; O&M + AM + insurance"),
    "bess_opex_per_kwh_yr": (5, 10, "NREL ATB (~2.5% of capex)"),
    "bess_augmentation_per_kwh_yr": (2, 5, "Augmentation reserve"),
    "land_lease_per_acre_yr": (500, 2_000, "Ag land solar leases; site-specific"),
    "property_tax_pct_capex": (0.0, 1.0, "State-specific; some states exempt solar"),
    "opex_escalator_pct": (2.0, 3.0, "CPI-linked"),
    "degradation_pct": (0.4, 0.7, "Mono-PERC / TOPCon warranties"),
    "ppa_price_mwh": (45, 75, "LevelTen / LBNL PPA indices; market-specific"),
    "ppa_escalator_pct": (0.0, 2.5, SRC_MKT),
    "ppa_term_yrs": (10, 25, SRC_MKT),
    "merchant_price_mwh": (25, 55, "Solar capture price; use an ISO forward curve"),
    "merchant_escalator_pct": (0.0, 2.5, "Forward-curve dependent"),
    "rec_price_mwh": (1, 10, "Voluntary / compliance REC markets"),
    "bess_toll_per_kw_month": (6, 16, "RA / tolling; CAISO high, ERCOT low"),
    "bess_toll_term_yrs": (10, 20, SRC_MKT),
    "bess_merchant_spread_mwh": (30, 80, "ISO day-ahead spreads"),
    "bess_cycles_per_yr": (250, 365, "Warranty limits"),
    "bess_rte_pct": (83, 88, "LFP AC round trip"),
    "bess_revenue_escalator_pct": (0.0, 2.0, SRC_MKT),
    "itc_eligible_pct": (90, 98, "Cost segregation"),
    "itc_transfer_price": (0.90, 0.95, "Credit transfer market, ITC"),
    "ptc_rate_mwh": (27.5, 30.0, "IRS inflation-adjusted PTC"),
    "ptc_escalator_pct": (1.5, 2.5, "Inflation adjustment"),
    "ptc_transfer_price": (0.93, 0.96, "Credit transfer market, PTC"),
    "macrs_bonus_pct": (0, 100, "OBBBA restored 100% bonus (post 1/19/2025); TE deals often elect out"),
    "te_target_irr_pct": (6.5, 9.0, "After-tax flip yield, 2025-26"),
    "te_flip_year": (5, 10, "ITC ~6; PTC ~10"),
    "te_pre_flip_alloc_pct": (99, 99, "Standard"),
    "te_pre_flip_cash_pct": (10, 40, "Higher for PTC deals"),
    "te_post_flip_pct": (5, 10, "Standard"),
    "te_max_pct_of_cost": (30, 50, "ITC ~35-45%; PTC ~40-50%"),
    "te_dro_pct": (0, 50, "Negotiated; often capped"),
    "construction_loan_rate_pct": (6.0, 8.0, "SOFR + 175-250 bp"),
    "construction_fee_pct": (0.75, 1.5, SRC_MKT),
    "equity_lc_fee_pct": (1.0, 2.5, SRC_MKT),
    "bridge_rate_pct": (6.0, 8.0, "SOFR + 150-225 bp"),
    "conversion_fee_pct": (0.25, 0.75, SRC_MKT),
    "debt_rate_pct": (5.5, 7.0, "Swapped SOFR + 150-200 bp"),
    "debt_fee_pct": (1.0, 2.5, SRC_MKT),
    "bl_rate_pct": (6.5, 9.0, "Back-leverage, swapped"),
    "bl_fee_pct": (1.5, 3.0, SRC_MKT),
    "reserve_interest_pct": (2.0, 4.5, "Money-market yield"),
    "terminal_value_multiple": (0, 8, "0 = no residual value"),
    "decom_cost": (0, 5_000_000, "~$20-40k/MW net of salvage"),
}


# Technology choices for layout
TECHNOLOGIES = ("Fixed tilt", "Single-axis tracker")

ASSUMPTION_NOTES = [
    "Capex, opex, revenue and financing inputs are US utility-scale benchmarks (2025-26) with "
    "typical ranges on the Excel Inputs sheet; deal terms (PPA, toll, land, interconnection, "
    "tax-equity DRO / flip) are flagged project-specific and should be confirmed.",
    "Interannual variability of solar resource sigma defaults to 5% (typical NSRDB range "
    "4-6%); combined with 3% model/measurement uncertainty in quadrature.",
    "P-values use a normal distribution: Pxx = P50 x (1 - z * sigma_total); "
    "z(P75)=0.674, z(P90)=1.282, z(P99)=2.326 (one-year values).",
    "Slope from AWS Terrain Tiles (Terrarium; built from USGS 3DEP/NED in the US) at ~10-20 m "
    "resolution. Not a substitute for a survey.",
    "Tree clearing is assumed; wetlands, floodplain, setbacks to roads/property lines beyond "
    "the user setback are not screened in v1.",
    "Interconnection = nearest mapped substation / transmission line (OpenStreetMap). "
    "Capacity availability at that POI is NOT checked; see queue context table.",
    "ITC monetized via transferability at the transfer price at COD; ITC basis reduces "
    "depreciable basis by 50% of the credit. 5-yr MACRS. Tax losses assumed usable by sponsor.",
    "PV EPC is built up from the engineering layout quantities (modules, racking, piles, inverters, "
    "DC/MV cable, roads, fence, install and EPC margin) when available; otherwise $/Wdc all-in.",
    "Term debt sculpted to a target DSCR on P50 and P99 CFADS during the PPA/contract years; "
    "debt sized as the lesser of the two, capped at max gearing.",
]


def sample_project() -> dict:
    """A realistic example project used for tests and as the schema reference."""
    return copy.deepcopy({
        "name": "Example Solar + Storage",
        "location": {
            "lat": 36.30, "lon": -119.80,
            "address": "Kings County, CA",
            "state": "CA", "county": "Kings",
        },
        "site": {
            "polygon_lonlat": [[-119.81, 36.295], [-119.79, 36.295], [-119.79, 36.305],
                                [-119.81, 36.305], [-119.81, 36.295]],
            "gross_acres": 440.0,
            "buildable_acres": 405.0,      # after setbacks & steep exclusion
            "excluded_steep_acres": 12.0,
            "setback_acres": 23.0,
            "mean_slope_pct": 1.4,
            "p95_slope_pct": 3.9,
            "slope_limit_pct": 10.0,
            "elevation_m_mean": 70.0,
        },
        "design": {
            "technology": "Single-axis tracker",
            "mwdc": 80.0,
            "mwac": 62.0,
            "dc_ac_ratio": 1.29,
            "gcr": 0.35,
            "row_pitch_m": 6.9,
            "tilt_deg": 0.0,               # tracker: 0 (rotation +/-60); fixed: tilt angle
            "module_w": 600,
            "modules": 133_333,
            "num_rows": 412,
            "acres_per_mwdc": 5.06,
            "rule_of_thumb_mwdc": 81.0,    # buildable acres / 5
        },
        "storage": {
            "enabled": True,
            "mw": 30.0,
            "mwh": 120.0,
            "duration_h": 4.0,
            "location_lonlat": [-119.791, 36.296],
            "acres": 3.0,
        },
        "production": {
            "source": "NREL PVWatts v8 (NSRDB TMY)",
            "specific_yield_kwh_kwp": 2150.0,
            "p50_mwh": 172_000.0,          # year-1 net AC energy at P50
            "p75_mwh": 165_000.0,
            "p90_mwh": 158_000.0,
            "p99_mwh": 147_000.0,
            "sigma_iav_pct": 5.0,
            "sigma_model_pct": 3.0,
            "sigma_total_pct": 5.83,
            "capacity_factor_ac_pct": 31.7,
            "monthly_mwh": [9000, 11000, 14500, 16500, 18500, 19500, 19800,
                            18500, 15500, 12500, 9500, 7200],
        },
        "interconnection": {
            "name": "Example 115 kV Substation",
            "kind": "substation",          # substation | line
            "voltage_kv": 115.0,
            "distance_mi": 2.4,
            "lat": 36.33, "lon": -119.78,
            "source": "OpenStreetMap (Overpass)",
            "queue_context": "12 active solar/storage requests in Kings County, CA",
        },
        "finance_inputs": copy.deepcopy(DEFAULT_FINANCE),
        "assumptions": list(ASSUMPTION_NOTES),
    })
