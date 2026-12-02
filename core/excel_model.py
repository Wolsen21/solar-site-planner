"""Live-formula Excel project-finance model.

``build_workbook(project, path, case)`` writes an .xlsx whose every output is an Excel
formula driven by the blue input cells on the "Inputs" sheet (and the case selector on
"Summary"). It mirrors ``core.finance.run_finance`` line for line -- see that module's
docstring for the methodology. Nothing in a formula cell is a hard-coded result.

Sheets
------
Summary       project description, case selector, sources & uses, returns, DSCRs
Inputs        every input (blue), units, range name, status, typical range, source notes
Capex         capex build-up, financing costs, ITC, tax basis, sources & uses
Construction  monthly S-curve draws, construction loan, capitalized interest (IDC)
Debt          OpCo senior debt: lender CFADS (P50 / P99, merchant haircut, contracted vs
              merchant DSCRs), sculpted sizing with NPV / MIN logic, scheduled and actual
              amortization (cash sweep), DSCRs P50/P90/P99, DSRA / O&M reserves, LLCR/PLCR
BackLeverage  HoldCo back-leverage sized on sponsor distributions, amortization, HoldCo DSCR
CashFlow      annual operating model (50 columns; years beyond project life are zero),
              tax, distribution waterfall, sponsor / unlevered cash flows, split valuation
TaxEquity     partnership-flip allocations, benefit stream, NPV sizing with caps
Assumptions   assumption notes and data sources from the project dict

Colour convention: blue font = hard-coded input; black = formula; green = link to
another sheet; yellow fill = project-specific deal term to confirm.
Inputs use workbook-level range names (e.g. ``ppa_price_mwh``) so formulas read in plain
English; the "Range name" column on Inputs lists them.
"""
from __future__ import annotations

import datetime as _dt
import os

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

try:
    from core.finance import (CASES, MACRS_5YR, MAX_CONSTRUCTION_MONTHS, MAX_LIFE_YRS,
                              PV_PIS_DEADLINE, TRACKER, finance_inputs, sensitivity_table,
                              tax_structure)
except ImportError:  # pragma: no cover
    from finance import (CASES, MACRS_5YR, MAX_CONSTRUCTION_MONTHS,  # type: ignore
                         MAX_LIFE_YRS, PV_PIS_DEADLINE, TRACKER, finance_inputs,
                         sensitivity_table, tax_structure)

try:
    from core.schema import INPUT_RANGES, PROJECT_SPECIFIC
except ImportError:  # pragma: no cover
    from schema import INPUT_RANGES, PROJECT_SPECIFIC  # type: ignore

# --------------------------------------------------------------------------------------
# Styles
# --------------------------------------------------------------------------------------
FONT = "Arial"
F_IN = Font(name=FONT, size=10, color="0000FF")             # hard-coded input
F_CALC = Font(name=FONT, size=10, color="000000")           # formula
F_LINK = Font(name=FONT, size=10, color="008000")           # link to another sheet
F_BOLD = Font(name=FONT, size=10, bold=True)
F_BOLD_CALC = Font(name=FONT, size=10, bold=True, color="000000")
F_TITLE = Font(name=FONT, size=14, bold=True, color="1F3864")
F_SECTION = Font(name=FONT, size=11, bold=True, color="FFFFFF")
F_HDR = Font(name=FONT, size=10, bold=True, color="1F3864")
F_NOTE = Font(name=FONT, size=9, italic=True, color="595959")
FILL_SECTION = PatternFill("solid", fgColor="1F3864")
FILL_HDR = PatternFill("solid", fgColor="D9E1F2")
FILL_YELLOW = PatternFill("solid", fgColor="FFFF00")
FILL_KEY = PatternFill("solid", fgColor="FFF2CC")
THIN_TOP = Border(top=Side(style="thin", color="000000"))

# Money formats carry no currency symbol: the currency label (Inputs ``currency``) is shown
# in the units column / headers instead, so the model also works for non-US projects.
FMT_USD = '#,##0;(#,##0);"-"'
FMT_USD2 = '#,##0.00;(#,##0.00);"-"'
FMT_NUM = '#,##0;(#,##0);"-"'
FMT_NUM1 = '#,##0.0;(#,##0.0);"-"'
FMT_NUM2 = '#,##0.00;(#,##0.00);"-"'
FMT_PCT = '0.0%;(0.0%);"-"'
FMT_PCT2 = '0.00%;(0.00%);"-"'
FMT_X = '0.00"x"'
FMT_INT = "0"
FMT_GEN = "General"

# Years / months carried in the workbook (inputs beyond these are rejected)
N_YRS = MAX_LIFE_YRS
N_MONTHS = MAX_CONSTRUCTION_MONTHS
Y0_COL = 3                    # column C = year 0 (COD); D.. = operating years 1..N_YRS
FIRST_YR_COL = Y0_COL + 1
LAST_YR_COL = Y0_COL + N_YRS


def _col(t: int) -> str:
    """Column letter of operating year t (t=0 is COD)."""
    return get_column_letter(Y0_COL + t)


YR_RANGE = f"{_col(1)}{{r}}:{_col(N_YRS)}{{r}}"       # e.g. D12:BA12


# --------------------------------------------------------------------------------------
# Input catalogue: (key, label, unit, kind, status, note)
#   kind: pct (stored as fraction), usd, usd2, num, num2, int, x, bool, text
#   status: Project-specific (yellow, confirm) | Benchmark (typical range shown) | Site analysis
#           | Policy / tax | Model setting | Financing
# --------------------------------------------------------------------------------------
FIN_SECTIONS = [
    ("Timing", [
        ("cod_year", "COD / first full operating year", "year", "int", "Model setting", "Operating year 1"),
        ("construction_months", "Construction period", "months", "int", "Benchmark", f"Max {N_MONTHS}"),
        ("project_life_yrs", "Project useful life", "years", "int", "Model setting", f"Max {N_YRS}; terminal value / decommissioning below"),
    ]),
    ("Capex", [
        ("pv_capex_per_wdc", "PV EPC (modules, racking, BOS, labor)", "$/Wdc", "usd2", "Benchmark", "All-in EPC, late-2026 US utility-scale estimate"),
        ("tracker_adder_per_wdc", "Single-axis tracker adder", "$/Wdc", "usd2", "Benchmark", "Applied only if Technology = Single-axis tracker"),
        ("capex_method", "PV capex method", "list", "text", "Model setting", "Quantity build-up (uses layout quantities; falls back to $/Wdc if none) | $/Wdc all-in"),
        ("module_price_per_wdc", "Build-up: modules", "$/Wdc", "usd2", "Benchmark", "Quantity build-up only"),
        ("racking_tracker_per_wdc", "Build-up: tracker structure (ex piles)", "$/Wdc", "usd2", "Benchmark", "Quantity build-up, tracker"),
        ("racking_fixed_per_wdc", "Build-up: fixed-tilt racking (ex piles)", "$/Wdc", "usd2", "Benchmark", "Quantity build-up, fixed tilt"),
        ("pile_cost_each", "Build-up: pile, installed", "$/pile", "usd2", "Benchmark", "x pile count from layout"),
        ("inverter_per_wac", "Build-up: inverter / MV skid", "$/Wac", "usd2", "Benchmark", "x power blocks x MWac per skid"),
        ("dc_cable_per_m", "Build-up: DC collection", "$/m", "usd2", "Benchmark", "x DC cable length from layout"),
        ("mv_cable_per_m", "Build-up: MV collection", "$/m", "usd2", "Benchmark", "x MV cable length from layout"),
        ("road_per_km", "Build-up: access roads", "$/km", "usd", "Benchmark", "x road length from layout"),
        ("fence_per_km", "Build-up: security fence", "$/km", "usd", "Benchmark", "x fence length from layout"),
        ("pv_install_other_per_wdc", "Build-up: install, civil, engineering, EPC margin", "$/Wdc", "usd2", "Benchmark", "Quantity build-up only"),
        ("bess_capex_per_kwh", "BESS installed cost", "$/kWh", "usd2", "Benchmark", "AC block, PCS, EPC"),
        ("interconnection_fixed", "Interconnection: substation / network upgrades", "$", "usd", "Project-specific", "Depends on utility study; highly uncertain"),
        ("gen_tie_per_mile", "Gen-tie line cost", "$/mile", "usd", "Benchmark", "x distance to POI"),
        ("dev_cost_pct", "Development, legal, permitting", "% hard cost", "pct", "Benchmark", ""),
        ("contingency_pct", "Contingency", "% hard cost", "pct", "Benchmark", ""),
        ("land_purchase", "Land purchase (0 = lease)", "$", "usd", "Project-specific", ">0 switches the land lease off; land is not ITC-eligible or depreciable"),
    ]),
    ("Opex (year-1 $, escalated)", [
        ("pv_opex_per_kwdc_yr", "PV O&M + asset mgmt + insurance", "$/kWdc-yr", "usd2", "Benchmark", ""),
        ("bess_opex_per_kwh_yr", "BESS O&M", "$/kWh-yr", "usd2", "Benchmark", ""),
        ("bess_augmentation_per_kwh_yr", "BESS augmentation reserve", "$/kWh-yr", "usd2", "Benchmark", "Covers capacity fade; BESS revenue not degraded"),
        ("land_lease_per_acre_yr", "Land lease", "$/acre-yr", "usd2", "Project-specific", "On gross acres"),
        ("property_tax_pct_capex", "Property tax", "% of capex / yr", "pct", "Benchmark", "Simple proxy; escalates with opex"),
        ("opex_escalator_pct", "Opex escalator", "% / yr", "pct", "Benchmark", ""),
        ("degradation_pct", "PV degradation", "% / yr", "pct", "Benchmark", ""),
    ]),
    ("Revenue: PV energy", [
        ("revenue_mode", "Revenue mode", "list", "text", "Model setting", "PPA then merchant | Merchant only"),
        ("ppa_price_mwh", "PPA price (year 1)", "$/MWh", "usd2", "Project-specific", "Bundled energy + RECs"),
        ("ppa_escalator_pct", "PPA escalator", "% / yr", "pct", "Project-specific", ""),
        ("ppa_term_yrs", "PPA term", "years", "int", "Project-specific", ""),
        ("merchant_price_mwh", "Merchant capture price (year 1 $)", "$/MWh", "usd2", "Benchmark", "Override any year on CashFlow 'Merchant curve override' row"),
        ("merchant_escalator_pct", "Merchant price escalator", "% / yr", "pct", "Benchmark", ""),
        ("rec_price_mwh", "REC price (merchant years only)", "$/MWh", "usd2", "Benchmark", "Not escalated; zero during PPA (bundled)"),
    ]),
    ("Revenue: BESS", [
        ("bess_revenue_mode", "BESS revenue mode", "list", "text", "Model setting", "Tolling / capacity | Merchant arbitrage"),
        ("bess_toll_per_kw_month", "Toll / RA price (year 1)", "$/kW-month", "usd2", "Project-specific", "x BESS MW x 1000 x 12"),
        ("bess_toll_term_yrs", "Toll term", "years", "int", "Project-specific", "Merchant arbitrage thereafter"),
        ("bess_merchant_spread_mwh", "Arbitrage spread (year 1)", "$/MWh", "usd2", "Benchmark", "Average daily buy/sell spread"),
        ("bess_cycles_per_yr", "Cycles per year", "cycles", "int", "Benchmark", ""),
        ("bess_rte_pct", "Round-trip efficiency", "%", "pct", "Benchmark", ""),
        ("bess_revenue_escalator_pct", "BESS revenue escalator", "% / yr", "pct", "Benchmark", "Applies to toll and arbitrage from year 1"),
    ]),
    ("Incentives (US IRA)", [
        ("incentive_regime", "Incentive regime", "list", "text", "Policy / tax", "US IRA | None (no ITC/PTC, e.g. non-US; depreciation still applies)"),
        ("pv_credit_type", "PV credit type", "list", "text", "Policy / tax", "ITC | PTC. BESS always takes the ITC under US IRA"),
        ("solar_construction_started", "PV began construction by 7/4/2026", "TRUE/FALSE", "bool", "Project-specific",
         "OBBBA: otherwise PV credits need placed-in-service by 12/31/2027 (COD year - 1); BESS keeps the ITC. Confirm with tax counsel"),
        ("itc_pct", "ITC base rate", "%", "pct", "Policy / tax", "6% base x5 with prevailing wage & apprenticeship; confirm eligibility"),
        ("itc_energy_community", "Energy community adder", "TRUE/FALSE", "bool", "Policy / tax", "ITC +10 pts; PTC x (1 + 10%)"),
        ("itc_domestic_content", "Domestic content adder", "TRUE/FALSE", "bool", "Policy / tax", "ITC +10 pts; PTC x (1 + 10%)"),
        ("itc_eligible_pct", "ITC-eligible share of basis", "%", "pct", "Benchmark", "Basis = capex ex land (PV ITC) or BESS-allocated capex (PV PTC)"),
        ("itc_transfer_price", "ITC transfer price", "$ per $1 credit", "usd2", "Benchmark", "Transfer structure only; cash at COD"),
        ("ptc_rate_mwh", "PTC rate (year 1)", "$/MWh", "usd2", "Benchmark", "Prevailing-wage rate, inflation-adjusted; PV energy only"),
        ("ptc_escalator_pct", "PTC inflation adjustment", "% / yr", "pct", "Benchmark", ""),
        ("ptc_term_yrs", "PTC term", "years", "int", "Policy / tax", ""),
        ("ptc_transfer_price", "PTC transfer price", "$ per $1 credit", "usd2", "Benchmark", "Transfer structure only; sold each year"),
    ]),
    ("Tax structure & depreciation", [
        ("tax_structure", "Tax-credit structure", "list", "text", "Model setting", "Transfer | Tax equity partnership flip | Self-use"),
        ("tax_rate_pct", "Combined federal + state tax rate", "%", "pct", "Policy / tax", "Losses assumed usable (negative tax = benefit)"),
        ("depreciation_method", "Depreciation method", "list", "text", "Policy / tax", "5-yr MACRS | Straight-line (years)"),
        ("macrs_bonus_pct", "Bonus depreciation (MACRS only)", "% of basis", "pct", "Policy / tax", "Remainder on 5-yr MACRS"),
        ("depreciation_years", "Straight-line life", "years", "int", "Policy / tax", "Used only when method = Straight-line"),
    ]),
    ("Tax equity (partnership flip; used when structure = Tax equity)", [
        ("te_target_irr_pct", "Tax equity target IRR (after tax)", "%", "pct", "Benchmark", "Sizes the TE investment = NPV of its benefit stream"),
        ("te_flip_mode", "Flip trigger", "list", "text", "Financing", "Target IRR (yield-based) | Fixed year"),
        ("te_flip_year", "Target flip year (last pre-flip year)", "year #", "int", "Project-specific", "Blank = auto: 6 for PV ITC, PTC term for PV PTC. Earliest flip when yield-based"),
        ("te_pre_flip_alloc_pct", "TE share of tax items pre-flip", "%", "pct", "Benchmark", "Taxable income/loss and credits"),
        ("te_pre_flip_cash_pct", "TE share of cash pre-flip", "%", "pct", "Benchmark", "Of cash available for distribution after OpCo debt service"),
        ("te_post_flip_pct", "TE share of tax items and cash post-flip", "%", "pct", "Benchmark", ""),
        ("te_max_pct_of_cost", "Max TE investment", "% of project cost before BL fee", "pct", "Benchmark", "When binding, the TE reaches its target sooner"),
        ("te_dro_pct", "TE deficit restoration obligation (DRO)", "% of TE investment", "pct", "Project-specific",
         "Capital account may go this far negative (plus its share of minimum gain); excess losses go to the sponsor"),
        ("te_buyout", "Sponsor buys out TE at the flip", "TRUE/FALSE", "bool", "Financing",
         "Price = NPV at target IRR of the TE's post-flip share; post-flip allocations then zero"),
    ]),
    ("Construction financing", [
        ("construction_loan_pct", "Construction loan share of draws", "%", "pct", "Financing", "Equity commitment = (1 - this) x capex"),
        ("construction_loan_rate_pct", "Construction loan rate", "% / yr", "pct", "Benchmark", "Monthly = annual / 12, on prior-month balance"),
        ("construction_fee_pct", "Construction loan upfront fee", "% of commitment", "pct", "Benchmark", "Commitment = loan share x capex (100% x capex if equity back-ended)"),
        ("equity_funding", "Equity funding during construction", "list", "text", "Financing", "Upfront (pro-rata) | Equity first | Back-ended (LC-backed)"),
        ("equity_lc_fee_pct", "Equity LC fee (back-ended only)", "% / yr of committed equity", "pct", "Benchmark", "Charged over the construction period"),
        ("itc_bridge", "ITC bridge loan", "TRUE/FALSE", "bool", "Financing", "Funds equity draws up to ITC x transfer price; repaid at COD by ITC proceeds / TE"),
        ("bridge_rate_pct", "Bridge loan rate", "% / yr", "pct", "Benchmark", "Interest capitalized into IDC"),
        ("construction_takeout", "Construction loan take-out", "list", "text", "Financing", "Refinanced at COD | Term conversion (term loan <= construction loan balance)"),
        ("conversion_fee_pct", "Conversion fee (term conversion only)", "% of term loan", "pct", "Benchmark", "Replaces the term debt upfront fee"),
    ]),
    ("OpCo senior term debt", [
        ("debt_structure", "Debt structure", "list", "text", "Financing", "Project-level term loan | HoldCo back-leverage | Both (OpCo senior + HoldCo back-leverage)"),
        ("debt_rate_pct", "Term debt all-in rate", "% / yr", "pct", "Benchmark", ""),
        ("debt_tenor_yrs", "Tenor", "years", "int", "Financing", "Capped at project life (and PPA term if toggled)"),
        ("tenor_within_ppa", "Cap tenors at the PPA term", "TRUE/FALSE", "bool", "Financing", "Applies to OpCo and HoldCo debt when revenue mode has a PPA"),
        ("dscr_target_p50", "Target DSCR - contracted CFADS (P50)", "x", "x", "Financing", "Also accepted as dscr_contracted"),
        ("dscr_merchant", "Target DSCR - merchant CFADS (P50)", "x", "x", "Financing", "Merchant = PV energy outside the PPA + BESS arbitrage; opex allocated pro rata to revenue"),
        ("dscr_target_p99", "Target DSCR on P99 (1-yr) CFADS", "x", "x", "Financing", "Single ratio on all P99 CFADS"),
        ("merchant_haircut_pct", "Lender haircut on merchant revenue", "%", "pct", "Financing", "Lender cases only (P50 and P99 sizing)"),
        ("debt_fee_pct", "Term debt upfront fee", "% of term debt", "pct", "Benchmark", ""),
        ("max_gearing_pct", "Max gearing", "% of project cost", "pct", "Financing", "On project cost before debt fees and reserves (avoids circularity)"),
    ]),
    ("HoldCo back-leverage (used when debt structure includes HoldCo)", [
        ("bl_rate_pct", "Back-leverage all-in rate", "% / yr", "pct", "Benchmark", ""),
        ("bl_tenor_yrs", "Back-leverage tenor", "years", "int", "Financing", ""),
        ("bl_dscr_target", "Target DSCR on P50 sponsor distributions", "x", "x", "Financing", "Distributions = (lender CFADS - OpCo DS) x (1 - TE cash share)"),
        ("bl_dscr_p99", "Target DSCR on P99 sponsor distributions", "x", "x", "Financing", ""),
        ("bl_fee_pct", "Back-leverage upfront fee", "% of amount", "pct", "Benchmark", ""),
        ("bl_max_pct_of_cost", "Max back-leverage", "% of project cost", "pct", "Financing", "On project cost before debt fees and reserves"),
    ]),
    ("Reserves, cash sweep and covenants", [
        ("dsra_months", "DSRA", "months of yr-1 OpCo DS", "num1", "Financing", "Funded at COD; released at OpCo debt maturity"),
        ("om_reserve_months", "O&M reserve", "months of yr-1 opex", "num1", "Financing", "Funded at COD; released at end of life"),
        ("reserve_interest_pct", "Interest earned on reserves", "% / yr", "pct", "Benchmark", "Taxable; paid to the distribution waterfall"),
        ("cash_sweep_pct_merchant", "Cash sweep in merchant years", "% of cash after DS", "pct", "Financing", "Prepays OpCo senior debt (years outside the PPA)"),
        ("lockup_dscr", "Distribution lock-up DSCR", "x", "x", "Financing", "Years below are counted (cash not trapped in v1)"),
    ]),
    ("Returns, valuation and end of life", [
        ("discount_rate_pct", "Discount rate (equity NPV, LCOE)", "%", "pct", "Model setting", "Nominal"),
        ("discount_rate_contracted_pct", "Discount rate - contracted cash flows", "%", "pct", "Model setting", "Split valuation of unlevered pre-tax CFADS"),
        ("discount_rate_merchant_pct", "Discount rate - merchant cash flows", "%", "pct", "Model setting", "Also applied to terminal value"),
        ("terminal_value_multiple", "Terminal value", "x final-year EBITDA", "num2", "Benchmark", "Received in the final year; not taxed"),
        ("decom_cost", "Decommissioning cost net of salvage", "$", "usd", "Project-specific", "Paid in the final year"),
        ("equity_warning_pct", "Thin sponsor-equity warning threshold", "% of total project cost", "pct", "Model setting", "Summary flags sponsor IRR as not meaningful below this"),
    ]),
]

STATUS_NOTE = {
    "Project-specific": "Deal term - confirm for this project (yellow)",
    "Benchmark": "US utility-scale benchmark (2025-26); refine with quotes",
    "Site analysis": "From the site planner (map / PVWatts / OSM)",
}

def _fmt_range(kind: str, lo, hi) -> str:
    def f(v):
        if kind in ("usd",) and abs(v) >= 1e6:
            return f"${v / 1e6:,.1f}M"
        if kind in ("usd", "usd2"):
            return f"${v:,.2f}" if abs(v) < 10 else f"${v:,.0f}"
        if kind == "pct":
            return f"{v:g}%"
        return f"{v:g}"
    return f(lo) if lo == hi else f"{f(lo)} - {f(hi)}"

KIND_FMT = {"pct": FMT_PCT, "usd": FMT_USD, "usd2": FMT_USD2, "num": FMT_NUM,
            "num1": FMT_NUM1, "num2": FMT_NUM2, "int": FMT_INT, "x": FMT_X,
            "bool": FMT_GEN, "text": FMT_GEN}

VALIDATION_LISTS = {
    "revenue_mode": '"PPA then merchant,Merchant only"',
    "bess_revenue_mode": '"Tolling / capacity,Merchant arbitrage"',
    "tax_structure": '"Transfer,Tax equity partnership flip,Self-use"',
    "debt_structure": '"Project-level term loan,HoldCo back-leverage,Both (OpCo senior + HoldCo back-leverage)"',
    "construction_takeout": '"Refinanced at COD,Term conversion"',
    "equity_funding": '"Upfront (pro-rata),Equity first,Back-ended (LC-backed)"',
    "incentive_regime": '"US IRA,None"',
    "pv_credit_type": '"ITC,PTC"',
    "te_flip_mode": '"Target IRR (yield-based),Fixed year"',
    "depreciation_method": '"5-yr MACRS,Straight-line (years)"',
    "technology": '"Fixed tilt,Single-axis tracker"',
    "capex_method": '"Quantity build-up,$/Wdc all-in"',
    "case_sel": '"P50,P75,P90,P99"',
}


# --------------------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------------------
class _Book:
    """Thin wrapper holding the workbook and helpers for names / validations."""

    def __init__(self) -> None:
        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        self.dv: dict[str, DataValidation] = {}
        self.rows: dict[str, dict] = {}   # sheet -> {row key: row number} for [[Sheet.key]] tokens

    def sheet(self, title: str):
        return self.wb.create_sheet(title)

    def name(self, name: str, ws, ref: str) -> None:
        """Workbook-scope defined name -> absolute ref on ``ws``."""
        if ":" in ref:
            a, b = ref.split(":")
            absref = f"{_abs(a)}:{_abs(b)}"
        else:
            absref = _abs(ref)
        self.wb.defined_names[name] = DefinedName(name, attr_text=f"'{ws.title}'!{absref}")

    def validate_list(self, ws, cell: str, key: str) -> None:
        dv = DataValidation(type="list", formula1=VALIDATION_LISTS[key], allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(cell)

    def validate_bool(self, ws, cell: str) -> None:
        dv = DataValidation(type="list", formula1='"TRUE,FALSE"', allow_blank=False)
        ws.add_data_validation(dv)
        dv.add(cell)


def _unit(u):
    """Units label; "$" becomes a live reference to the ``currency`` input."""
    if not isinstance(u, str) or "$" not in u:
        return u
    return '="' + u.replace("$", '"&currency&"') + '"'


def _abs(ref: str) -> str:
    letters = "".join(ch for ch in ref if ch.isalpha())
    digits = "".join(ch for ch in ref if ch.isdigit())
    return f"${letters}${digits}"


def _section(ws, row: int, text: str, ncols: int) -> None:
    for c in range(1, ncols + 1):
        ws.cell(row=row, column=c).fill = FILL_SECTION
    ws.cell(row=row, column=1, value=text).font = F_SECTION


def _hdr(ws, row: int, values: list, start_col: int = 1) -> None:
    for i, v in enumerate(values):
        c = ws.cell(row=row, column=start_col + i, value=v)
        c.font = F_HDR
        c.fill = FILL_HDR
        c.alignment = Alignment(horizontal="center", wrap_text=True, vertical="center")


def _put(ws, ref: str, value, fmt: str = FMT_GEN, font: Font = F_CALC, fill=None):
    c = ws[ref]
    c.value = value
    c.number_format = fmt
    c.font = font
    if fill is not None:
        c.fill = fill
    return c


def _title(ws, text: str, sub: str = "") -> None:
    ws["A1"] = text
    ws["A1"].font = F_TITLE
    if sub:
        ws["A2"] = sub
        ws["A2"].font = F_NOTE


# --------------------------------------------------------------------------------------
# Sheets
# --------------------------------------------------------------------------------------
def _inputs_sheet(bk: _Book, project: dict, fi: dict) -> None:
    ws = bk.sheet("Inputs")
    _title(ws, "Inputs",
           "Blue = input (change freely). Black = formula. Yellow = project-specific deal term to "
           "confirm. Benchmarks show a typical range. Percentages are entered as % (e.g. 4.0%).")
    _hdr(ws, 3, ["Parameter", "Value", "Units", "Range name", "Status", "Typical range", "Notes / source"])
    ws.freeze_panes = "B4"
    row = 4

    def put_input(key, label, unit, kind, status, note, value, name=None):
        nonlocal row
        name = name or key
        rng = INPUT_RANGES.get(key)
        if rng:
            ws.cell(row=row, column=6, value=_fmt_range(kind, rng[0], rng[1])).font = F_CALC
            note = f"{note}. Source: {rng[2]}" if note else rng[2]
        ws.cell(row=row, column=1, value=label).font = F_CALC
        if kind == "pct" and value is not None:
            value = float(value) / 100.0
        c = ws.cell(row=row, column=2, value=value)
        c.font = F_IN
        c.number_format = KIND_FMT[kind]
        c.alignment = Alignment(horizontal="right")
        if status == "Project-specific":
            c.fill = FILL_YELLOW
        ws.cell(row=row, column=3, value=_unit(unit)).font = F_CALC
        ws.cell(row=row, column=4, value=name).font = F_NOTE
        st = ws.cell(row=row, column=5, value=status)
        st.font = Font(name=FONT, size=10, bold=status == "Project-specific",
                       color="C00000" if status == "Project-specific" else "000000")
        ws.cell(row=row, column=7, value=note or STATUS_NOTE.get(status, "")).font = F_NOTE
        bk.name(name, ws, f"B{row}")
        if kind == "bool":
            bk.validate_bool(ws, f"B{row}")
        if name in VALIDATION_LISTS:
            bk.validate_list(ws, f"B{row}", name)
        row += 1

    loc = project.get("location", {})
    design = project.get("design", {})
    q_ = design.get("quantities") or {}
    st = project.get("storage") or {}
    site = project.get("site") or {}
    prod = project.get("production") or {}
    ic = project.get("interconnection") or {}
    src_prod = prod.get("source", "production model")
    src_ic = ic.get("source", "interconnection screen")

    _section(ws, row, "Project & site (from site planner)", 6); row += 1
    for args in [
        ("project_name", "Project name", "text", "text", "Site analysis", "", project.get("name", "")),
        ("currency", "Currency (label only)", "text", "text", "Model setting", "Shown in units / headers; no FX conversion", fi.get("currency") or "USD"),
        ("location_text", "Location", "text", "text", "Site analysis", "", loc.get("address", "")),
        ("latitude", "Latitude", "deg", "num2", "Site analysis", "", loc.get("lat")),
        ("longitude", "Longitude", "deg", "num2", "Site analysis", "", loc.get("lon")),
        ("technology", "Technology", "list", "text", "Site analysis", "Fixed tilt | Single-axis tracker", design.get("technology", "")),
        ("mwdc", "PV capacity (DC)", "MWdc", "num1", "Site analysis", "From layout", design.get("mwdc", 0.0)),
        ("mwac", "PV capacity (AC)", "MWac", "num1", "Site analysis", "From layout", design.get("mwac", 0.0)),
        ("dc_ac_ratio", "DC/AC ratio", "x", "num2", "Site analysis", "", design.get("dc_ac_ratio")),
        ("storage_enabled", "Storage included", "TRUE/FALSE", "bool", "Site analysis", "FALSE zeroes all BESS capex, opex and revenue", bool(st.get("enabled"))),
        ("bess_mw", "BESS power", "MW", "num1", "Site analysis", "", float(st.get("mw") or 0.0)),
        ("bess_mwh", "BESS energy", "MWh", "num1", "Site analysis", "", float(st.get("mwh") or 0.0)),
        ("gross_acres", "Gross site area", "acres", "num1", "Site analysis", "Land lease basis", site.get("gross_acres", 0.0)),
        ("buildable_acres", "Buildable area", "acres", "num1", "Site analysis", "After setbacks and steep-slope exclusion", site.get("buildable_acres", 0.0)),
        ("poi_name", "Point of interconnection", "text", "text", "Site analysis", f"{src_ic}; capacity NOT checked", ic.get("name", "")),
        ("poi_voltage_kv", "POI voltage", "kV", "num1", "Site analysis", src_ic, ic.get("voltage_kv")),
        ("gen_tie_mi", "Gen-tie distance to POI", "miles", "num1", "Site analysis", f"{(ic.get('distance_basis') or 'straight line').capitalize()}; {src_ic}", float(ic.get("distance_mi") or 0.0)),
        ("qty_units", "Layout: trackers / tables", "count", "int", "Site analysis", "Engineering layout; 0 = no quantities (capex falls back to $/Wdc)", float(q_.get("units") or 0)),
        ("qty_piles", "Layout: piles", "count", "int", "Site analysis", "Engineering layout", float(q_.get("piles") or 0)),
        ("qty_inverter_mwac", "Layout: inverter / MV skid capacity", "MWac", "num1", "Site analysis", "Power blocks x MWac per skid", float(q_.get("power_blocks") or 0) * float(q_.get("inverter_mwac") or 0)),
        ("qty_dc_cable_km", "Layout: DC collection cable", "km", "num1", "Site analysis", "Engineering layout estimate", float(q_.get("dc_cable_km") or 0)),
        ("qty_mv_cable_km", "Layout: MV collection cable", "km", "num1", "Site analysis", "Engineering layout estimate", float(q_.get("mv_cable_km") or 0)),
        ("qty_road_km", "Layout: roads", "km", "num1", "Site analysis", "Engineering layout", float(q_.get("road_km") or 0)),
        ("qty_fence_km", "Layout: fence", "km", "num1", "Site analysis", "Engineering layout", float(q_.get("fence_km") or 0)),
    ]:
        put_input(*args)

    row += 1
    _section(ws, row, f"Production (year-1 net AC energy; {src_prod})", 6); row += 1
    case_first = row
    for cs in CASES:
        put_input(f"{cs.lower()}_mwh", cs, "MWh (year 1)", "num", "Site analysis",
                  "One-year exceedance value" if cs != "P50" else src_prod,
                  prod.get(f"{cs.lower()}_mwh"))
    bk.name("case_labels", ws, f"A{case_first}:A{case_first + 3}")
    bk.name("case_mwh", ws, f"B{case_first}:B{case_first + 3}")
    for args in [
        ("specific_yield", "Specific yield", "kWh/kWp", "num", "Site analysis", "Info only", prod.get("specific_yield_kwh_kwp")),
        ("capacity_factor_ac", "Capacity factor (AC)", "%", "pct", "Site analysis", "Info only", prod.get("capacity_factor_ac_pct")),
        ("sigma_total", "Total uncertainty (1 sigma)", "%", "pct", "Site analysis", "IAV and model combined in quadrature", prod.get("sigma_total_pct")),
    ]:
        put_input(*args)
    ws.cell(row=row, column=1, value="Year-1 energy, selected case").font = F_BOLD
    _put(ws, f"B{row}", "=INDEX(case_mwh,MATCH(case_sel,case_labels,0))", FMT_NUM, F_BOLD_CALC)
    ws.cell(row=row, column=3, value="MWh").font = F_CALC
    ws.cell(row=row, column=4, value="energy_y1_sel").font = F_NOTE
    ws.cell(row=row, column=5, value="Formula").font = F_CALC
    ws.cell(row=row, column=6, value="Driven by the case selector on Summary").font = F_NOTE
    bk.name("energy_y1_sel", ws, f"B{row}")
    row += 2

    for title, items in FIN_SECTIONS:
        _section(ws, row, title, 6); row += 1
        for key, label, unit, kind, status, note in items:
            put_input(key, label, unit, kind, status, note, fi[key])
        row += 1

    _section(ws, row, "5-year MACRS table (half-year convention)", 6); row += 1
    m_first = row
    for i, rate in enumerate(MACRS_5YR, start=1):
        ws.cell(row=row, column=1, value=f"MACRS year {i}").font = F_CALC
        _put(ws, f"B{row}", rate, FMT_PCT2, F_IN)
        ws.cell(row=row, column=3, value="% of basis").font = F_CALC
        ws.cell(row=row, column=5, value="Policy / tax").font = F_CALC
        row += 1
    ws.cell(row=m_first, column=4, value="macrs_table").font = F_NOTE
    bk.name("macrs_table", ws, f"B{m_first}:B{row - 1}")
    ws.cell(row=row, column=1, value="Merchant curve: enter year-by-year overrides on "
            "CashFlow row 'Merchant curve override'.").font = F_NOTE

    for col, w in zip("ABCDEFG", (46, 16, 16, 26, 15, 18, 70)):
        ws.column_dimensions[col].width = w




# --------------------------------------------------------------------------------------
# Shared helpers for annual sheets
# --------------------------------------------------------------------------------------
TOKEN_RE = __import__("re").compile(r"\[\[(\w+)\.(\w+)\]\]")


def _resolve_tokens(bk: "_Book") -> None:
    """Replace ``[[Sheet.key]]`` placeholders with row numbers (cross-sheet forward refs)."""
    for ws in bk.wb.worksheets:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and "[[" in c.value:
                    c.value = TOKEN_RE.sub(lambda m: str(bk.rows[m.group(1)][m.group(2)]), c.value)


def _kv_block(bk, ws, g, items, col=None):
    """Label / value rows with the value in the year-0 column (sizing and metric blocks).

    items: (key, label, formula, fmt, range_name or None, highlight)."""
    C = col or _col(0)
    for key, label, f, fmt, nm, hi in items:
        r = g.r
        ws.cell(row=r, column=1, value=label).font = F_BOLD if hi else F_CALC
        _put(ws, f"{C}{r}", f, fmt, F_BOLD_CALC if hi else F_CALC, FILL_KEY if hi else None)
        if nm:
            bk.name(nm, ws, f"{C}{r}")
        g.R[key] = r
        g.r += 1


def _annual_widths(ws, label_w=56):
    ws.column_dimensions["A"].width = label_w
    ws.column_dimensions["B"].width = 11
    ws.column_dimensions[_col(0)].width = 16
    for c in range(FIRST_YR_COL, LAST_YR_COL + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13


# --------------------------------------------------------------------------------------
# Capex, switches, incentives, sources & uses
# --------------------------------------------------------------------------------------
def _capex_sheet(bk: _Book) -> None:
    ws = bk.sheet("Capex")
    _title(ws, "Capex, switches, financing costs, incentives and sources & uses",
           "All figures in nominal currency. Switch cells (1/0) translate the dropdown inputs.")
    _hdr(ws, 3, ["Item", _unit("$"), "% of capex", "Formula logic"])
    ws.freeze_panes = "A4"
    r = 4
    rows: dict[str, int] = {}

    def line(key, label, formula, note="", fmt=FMT_USD, bold=False, name=None, pct=True, font=None):
        nonlocal r
        ws.cell(row=r, column=1, value=label).font = F_BOLD if bold else F_CALC
        _put(ws, f"B{r}", formula, fmt, font or (F_BOLD_CALC if bold else F_CALC))
        if pct and fmt == FMT_USD:
            _put(ws, f"C{r}", f"=IF(capex_total=0,0,B{r}/capex_total)", FMT_PCT)
        ws.cell(row=r, column=4, value=note).font = F_NOTE
        if bold:
            for c in range(1, 4):
                ws.cell(row=r, column=c).border = THIN_TOP
        if name:
            bk.name(name, ws, f"B{r}")
        rows[key] = r
        r += 1

    def flag(key, label, formula, note, name):
        line(key, label, formula, note, FMT_INT, name=name, pct=False)

    _section(ws, r, "Capex (construction costs)", 4); r += 1
    line("pv", "PV EPC", "=IF(capex_qty=1,pv_qty_total,pv_capex_per_wdc*mwdc*1000000)",
         "Quantity build-up (below) or $/Wdc x MWdc x 1e6")
    line("trk", "Tracker adder", f'=IF(AND(capex_qty=0,technology="{TRACKER}"),tracker_adder_per_wdc*mwdc*1000000,0)',
         "$/Wdc method with Technology = Single-axis tracker (in the racking line for the build-up)")
    line("bess", "BESS", "=IF(storage_enabled,bess_capex_per_kwh*bess_mwh*1000,0)", "$/kWh x MWh x 1000")
    line("icf", "Interconnection (substation / upgrades)", "=interconnection_fixed")
    line("tie", "Gen-tie", "=gen_tie_per_mile*gen_tie_mi", "$/mile x miles")
    line("hard", "Hard costs", f"=SUM(B{rows['pv']}:B{rows['tie']})", bold=True, name="hard_costs")
    line("dev", "Development, legal, permitting", "=dev_cost_pct*hard_costs", "% of hard costs")
    line("cont", "Contingency", "=contingency_pct*hard_costs", "% of hard costs")
    line("land", "Land purchase", "=land_purchase")
    line("capex", "Total capex", f"=B{rows['hard']}+SUM(B{rows['dev']}:B{rows['land']})", bold=True,
         name="capex_total")
    line("perw", "Capex per Wdc", "=IF(mwdc=0,0,capex_total/(mwdc*1000000))", "$/Wdc", FMT_USD2, pct=False)
    r += 1

    _section(ws, r, "PV EPC build-up from layout quantities", 4); r += 1
    flag("qflag", "Quantity build-up active", '=IF(AND(capex_method="Quantity build-up",qty_units>0),1,0)',
         "Method = Quantity build-up and the layout supplied quantities", "capex_qty")
    line("qmod", "Modules", "=module_price_per_wdc*mwdc*1000000", "$/Wdc x MWdc")
    line("qrack", "Racking / trackers (ex piles)",
         f'=IF(technology="{TRACKER}",racking_tracker_per_wdc,racking_fixed_per_wdc)*mwdc*1000000', "$/Wdc x MWdc")
    line("qpile", "Piles", "=pile_cost_each*qty_piles", "$/pile x piles")
    line("qinv", "Inverters / MV skids", "=inverter_per_wac*qty_inverter_mwac*1000000", "$/Wac x skid MWac")
    line("qdc", "DC collection", "=dc_cable_per_m*qty_dc_cable_km*1000", "$/m x km x 1000")
    line("qmv", "MV collection", "=mv_cable_per_m*qty_mv_cable_km*1000", "$/m x km x 1000")
    line("qroad", "Roads", "=road_per_km*qty_road_km", "$/km x km")
    line("qfence", "Fence", "=fence_per_km*qty_fence_km", "$/km x km")
    line("qoth", "Install, civil, engineering, EPC margin", "=pv_install_other_per_wdc*mwdc*1000000", "$/Wdc x MWdc")
    line("qtot", "PV EPC from quantities", f"=SUM(B{rows['qmod']}:B{rows['qoth']})", bold=True, name="pv_qty_total")
    line("qperw", "PV EPC from quantities per Wdc", "=IF(mwdc=0,0,pv_qty_total/(mwdc*1000000))", "$/Wdc",
         FMT_USD2, pct=False)
    r += 1

    _section(ws, r, "Structure switches (1 = on)", 4); r += 1
    flag("ira", "US IRA incentives", '=IF(incentive_regime="US IRA",1,0)', "Incentive regime", "ira_on")
    flag("pvok", "PV eligible for credits (OBBBA begin-construction / placed-in-service test)",
         f'=IF(AND(ira_on=1,OR(solar_construction_started,cod_year-1<={PV_PIS_DEADLINE})),1,0)',
         "Construction started by 7/4/2026, or in service by end-2027 (COD year - 1)", "pv_credit_ok")
    flag("pvptc", "PV takes the PTC", '=IF(AND(pv_credit_ok=1,pv_credit_type="PTC"),1,0)',
         "Else PV takes the ITC (BESS always ITC)", "pv_ptc")
    line("ctype", "Credit type", '=IF(ira_on=0,"None",IF(pv_credit_ok=0,IF(storage_enabled,"ITC (BESS only)","None"),'
         'IF(pv_ptc=1,IF(storage_enabled,"PTC + ITC (BESS)","PTC"),"ITC")))',
         "", FMT_GEN, name="credit_type", pct=False)
    flag("tstr", "Transfer structure", '=IF(tax_structure="Transfer",1,0)', "Credits sold for cash", "ts_transfer")
    flag("teon", "Tax equity structure", '=IF(tax_structure="Tax equity partnership flip",1,0)',
         "See TaxEquity sheet", "te_on")
    line("flip", "Target flip year", '=IF(te_flip_year="",IF(pv_ptc=1,ptc_term_yrs,6),te_flip_year)',
         "Blank input = 6 (ITC) / PTC term (PTC)", FMT_INT, name="te_flip_eff", pct=False)
    flag("opco", "OpCo senior term debt", '=IF(OR(debt_structure="Project-level term loan",'
         'debt_structure="Both (OpCo senior + HoldCo back-leverage)"),1,0)', "Debt structure", "opco_on")
    flag("blon", "HoldCo back-leverage", '=IF(OR(debt_structure="HoldCo back-leverage",'
         'debt_structure="Both (OpCo senior + HoldCo back-leverage)"),1,0)', "Debt structure", "bl_on")
    flag("conv", "Construction loan converts to term loan", '=IF(construction_takeout="Term conversion",1,0)',
         "Term loan capped at construction loan balance", "conv_on")
    flag("backend", "Equity back-ended (LC-backed)", '=IF(equity_funding="Back-ended (LC-backed)",1,0)',
         "Loan funds 100% of draws; LC fee on committed equity", "eq_backended")
    line("tcap", "Tenor cap (life, or PPA term if toggled)",
         '=IF(AND(tenor_within_ppa,revenue_mode="PPA then merchant"),MIN(project_life_yrs,ppa_term_yrs),project_life_yrs)',
         "years", FMT_INT, name="tenor_cap", pct=False)
    line("ten", "OpCo tenor used", "=MIN(debt_tenor_yrs,tenor_cap)", "years", FMT_INT, name="tenor_eff", pct=False)
    line("blten", "Back-leverage tenor used", "=MIN(bl_tenor_yrs,tenor_cap)", "years", FMT_INT,
         name="bl_tenor_eff", pct=False)
    r += 1

    _section(ws, r, "Investment tax credit, bridge and tax basis", 4); r += 1
    line("itcr", "ITC rate", "=itc_pct+0.1*itc_energy_community+0.1*itc_domestic_content",
         "Base + 10 pts per adder", FMT_PCT, name="itc_rate", pct=False)
    line("ptcm", "PTC adder multiplier", "=1+0.1*itc_energy_community+0.1*itc_domestic_content",
         "1 + 10% per adder", FMT_NUM2, name="ptc_mult", pct=False)
    line("bessa", "BESS-allocated capex (incl. pro-rata soft costs)",
         f"=B{rows['bess']}*(1+dev_cost_pct+contingency_pct)", "ITC basis when PV takes the PTC",
         name="bess_alloc")
    line("itcb", "ITC-eligible basis", "=itc_eligible_pct*IF(OR(pv_ptc=1,pv_credit_ok=0),bess_alloc,capex_total-land_purchase)",
         "Eligible % x (capex - land, or BESS only if PV PTC)", name="itc_basis")
    line("itc", "ITC amount", "=ira_on*itc_rate*itc_basis", name="itc_amount")
    line("itcp", "ITC transfer proceeds at COD", "=ts_transfer*itc_amount*itc_transfer_price",
         "Transfer only; source of funds at COD", name="itc_proceeds")
    line("brg", "ITC bridge facility size", '=IF(AND(itc_bridge,tax_structure<>"Self-use"),itc_amount*itc_transfer_price,0)',
         "Bridges ITC transfer proceeds / TE funding; repaid at COD", name="bridge_amount")
    line("depb", "Depreciable basis", "=capex_total-land_purchase+idc+cons_fee+lc_fee-0.5*itc_amount",
         "Capex ex land + IDC + construction & LC fees - 50% of ITC", name="dep_basis")
    r += 1

    _section(ws, r, "Financing costs, reserves and project cost", 4); r += 1
    line("lint", "Construction loan interest", "=cons_interest", "Construction sheet", font=F_LINK)
    line("bint", "Bridge loan interest", "=bridge_interest", "Construction sheet", font=F_LINK)
    line("idc", "Interest during construction (IDC)", f"=B{rows['lint']}+B{rows['bint']}", name="idc")
    line("ecom", "Equity commitment (construction)", "=(1-construction_loan_pct)*capex_total",
         "Memo", name="equity_commit", pct=False)
    line("commit", "Construction loan commitment", "=capex_total*IF(eq_backended=1,1,construction_loan_pct)",
         "Memo; 100% of capex if equity is back-ended", name="cons_commit", pct=False)
    line("cfee", "Construction loan fee", "=construction_fee_pct*cons_commit", "Fee % x commitment",
         name="cons_fee")
    line("lcfee", "Equity LC fee", "=eq_backended*equity_lc_fee_pct*equity_commit*construction_months/12",
         "Back-ended equity only", name="lc_fee")
    line("tpc0", "Project cost before debt fees and reserves", "=capex_total+idc+cons_fee+lc_fee", bold=True,
         name="tpc_pre_fee", note="Basis for max gearing / max back-leverage tests")
    line("dfee", "OpCo term debt fee / conversion fee", "=IF(conv_on=1,conversion_fee_pct,debt_fee_pct)*term_debt",
         "Fee % x term debt (Debt sheet)", name="debt_fee")
    line("dsra", "DSRA funding", "=dsra_amt", "Debt sheet", font=F_LINK)
    line("omr", "O&M reserve funding", "=om_reserve_amt", "Debt sheet", font=F_LINK)
    line("u0", "Uses before back-leverage fee", "=tpc_pre_fee+debt_fee+dsra_amt+om_reserve_amt", bold=True,
         name="uses_pre_bl", note="Basis for TE caps and back-leverage funding need")
    line("blfee", "Back-leverage fee", "=bl_fee_pct*bl_amount", "Fee % x back-leverage", name="bl_fee_amt")
    line("tpc", "Total project cost (uses)", "=uses_pre_bl+bl_fee_amt", bold=True, name="total_uses")
    r += 1

    _section(ws, r, "Sources & uses at COD", 4); r += 1
    _hdr(ws, r, ["Uses", _unit("$"), "% of total"]); r += 1
    u0 = r
    for lbl, f in [("Capex", "=capex_total"), ("IDC (incl. bridge interest)", "=idc"),
                   ("Construction loan fee", "=cons_fee"), ("Equity LC fee", "=lc_fee"),
                   ("Term debt / conversion fee", "=debt_fee"), ("DSRA funding", "=dsra_amt"),
                   ("O&M reserve funding", "=om_reserve_amt"), ("Back-leverage fee", "=bl_fee_amt")]:
        ws.cell(row=r, column=1, value=lbl).font = F_CALC
        _put(ws, f"B{r}", f, FMT_USD)
        _put(ws, f"C{r}", f"=IF(total_uses=0,0,B{r}/total_uses)", FMT_PCT)
        r += 1
    ws.cell(row=r, column=1, value="Total uses").font = F_BOLD
    _put(ws, f"B{r}", f"=SUM(B{u0}:B{r - 1})", FMT_USD, F_BOLD_CALC)
    _put(ws, f"C{r}", f"=SUM(C{u0}:C{r - 1})", FMT_PCT, F_BOLD_CALC)
    rows["uses_total"] = r
    r += 2
    _hdr(ws, r, ["Sources", _unit("$"), "% of total"]); r += 1
    s0 = r
    ws.cell(row=r, column=4, value="The construction loan (incl. IDC) and bridge are repaid at COD "
            "from these sources").font = F_NOTE
    for lbl, f, nm in [("OpCo senior term debt", "=term_debt", None),
                       ("ITC transfer proceeds", "=itc_proceeds", None),
                       ("Tax equity investment", "=te_investment", None),
                       ("HoldCo back-leverage", "=bl_amount", None),
                       ("Sponsor equity (plug)", "=total_uses-term_debt-itc_proceeds-te_investment-bl_amount",
                        "sponsor_equity")]:
        ws.cell(row=r, column=1, value=lbl).font = F_CALC
        _put(ws, f"B{r}", f, FMT_USD)
        _put(ws, f"C{r}", f"=IF(total_uses=0,0,B{r}/total_uses)", FMT_PCT)
        if nm:
            bk.name(nm, ws, f"B{r}")
        r += 1
    ws.cell(row=r, column=1, value="Total sources").font = F_BOLD
    _put(ws, f"B{r}", f"=SUM(B{s0}:B{r - 1})", FMT_USD, F_BOLD_CALC)
    _put(ws, f"C{r}", f"=SUM(C{s0}:C{r - 1})", FMT_PCT, F_BOLD_CALC)
    r += 1
    ws.cell(row=r, column=1, value="Check: sources - uses (should be 0)").font = F_NOTE
    _put(ws, f"B{r}", f"=B{r - 1}-B{rows['uses_total']}", FMT_USD)
    r += 2
    ws.cell(row=r, column=1, value="Memo: sponsor equity without back-leverage").font = F_CALC
    _put(ws, f"B{r}", "=uses_pre_bl-term_debt-itc_proceeds-te_investment", FMT_USD)
    bk.name("sponsor_equity_pre_bl", ws, f"B{r}")
    ws.cell(row=r, column=4, value="Used for the pre-back-leverage sponsor IRR").font = F_NOTE

    for col, w in zip("ABCD", (46, 18, 12, 62)):
        ws.column_dimensions[col].width = w
    bk.rows["Capex"] = rows


# --------------------------------------------------------------------------------------
# Construction
# --------------------------------------------------------------------------------------
def _construction_sheet(bk: _Book) -> None:
    ws = bk.sheet("Construction")
    _title(ws, "Construction draws, equity funding, construction loan, ITC bridge and IDC",
           "S-curve: cumulative % = (1 - COS(PI() x month / N)) / 2. Interest accrues monthly on "
           "the prior-month balance and is capitalized. Rows beyond the construction period are zero.")
    first, last = 10, 9 + N_MONTHS
    for r, (lbl, f, nm) in enumerate([
        ("Construction loan interest (capitalized)", f"=SUM(J{first}:J{last})", "cons_interest"),
        ("Bridge loan interest (capitalized)", f"=SUM(L{first}:L{last})", "bridge_interest"),
        ("Construction loan balance at COD (repaid / converted at COD)", f"=K{last}", "cons_loan_cod"),
        ("Bridge balance at COD (repaid from ITC proceeds / TE)", f"=M{last}", "bridge_cod"),
    ], start=3):
        ws.cell(row=r, column=1, value=lbl).font = F_BOLD
        _put(ws, f"D{r}", f, FMT_USD, F_BOLD_CALC)
        bk.name(nm, ws, f"D{r}")
    ws["A7"] = "Check: total draws - capex (should be 0)"
    ws["A7"].font = F_NOTE
    _put(ws, "D7", f"=SUM(D{first}:D{last})-capex_total", FMT_USD)

    _hdr(ws, 8, ["Month", "Active", "Cumulative %", "Capex draw", "Equity share of draw",
                 "Bridge draw", "Sponsor equity draw", "Loan draw", "Opening loan bal.",
                 "Loan interest", "Closing loan bal.", "Bridge interest", "Closing bridge bal."])
    ws.row_dimensions[8].height = 30
    ws.cell(row=9, column=1, value=0).font = F_CALC
    for col in "CKM":
        _put(ws, f"{col}9", 0, FMT_PCT if col == "C" else FMT_USD, F_CALC)
    ws["N9"] = "Start (financial close)"
    ws["N9"].font = F_NOTE
    for r in range(first, last + 1):
        p = r - 1
        _put(ws, f"A{r}", f"=A{p}+1", FMT_INT)
        _put(ws, f"B{r}", f"=IF(A{r}<=construction_months,1,0)", FMT_INT)
        _put(ws, f"C{r}", f"=(1-COS(PI()*MIN(A{r},construction_months)/construction_months))/2", FMT_PCT)
        _put(ws, f"D{r}", f"=capex_total*(C{r}-C{p})", FMT_USD)
        _put(ws, f"E{r}", f'=IF(equity_funding="Equity first",MIN(D{r},MAX(0,equity_commit-SUM(E$9:E{p}))),'
                          f'IF(eq_backended=1,0,(1-construction_loan_pct)*D{r}))', FMT_USD)
        _put(ws, f"F{r}", f"=MIN(E{r},MAX(0,bridge_amount-SUM(F$9:F{p})))", FMT_USD)
        _put(ws, f"G{r}", f"=E{r}-F{r}", FMT_USD)
        _put(ws, f"H{r}", f"=D{r}-E{r}", FMT_USD)
        _put(ws, f"I{r}", f"=K{p}", FMT_USD)
        _put(ws, f"J{r}", f"=I{r}*construction_loan_rate_pct/12*B{r}", FMT_USD)
        _put(ws, f"K{r}", f"=I{r}+H{r}+J{r}", FMT_USD)
        _put(ws, f"L{r}", f"=M{p}*bridge_rate_pct/12*B{r}", FMT_USD)
        _put(ws, f"M{r}", f"=M{p}+F{r}+L{r}", FMT_USD)
    tr = last + 1
    ws.cell(row=tr, column=1, value="Total").font = F_BOLD
    for col in "DEFGHJL":
        _put(ws, f"{col}{tr}", f"=SUM({col}{first}:{col}{last})", FMT_USD, F_BOLD_CALC)
        ws[f"{col}{tr}"].border = THIN_TOP
    ws.freeze_panes = "B10"
    ws.column_dimensions["A"].width = 10
    for col in "BCDEFGHIJKLM":
        ws.column_dimensions[col].width = 16
    ws.column_dimensions["N"].width = 24
    for c in ("A3", "A4", "A5", "A6"):
        ws[c].alignment = Alignment(wrap_text=False)


# --------------------------------------------------------------------------------------
# Annual sheets
# --------------------------------------------------------------------------------------
def _year_header(ws, start_row: int = 3) -> dict:
    """Operating-year / calendar-year / flag rows shared by the annual sheets."""
    R = {"t": start_row, "cal": start_row + 1, "op": start_row + 2}
    labels = [("Operating year", ""), ("Calendar year", ""), ("Operating flag", "1 = within life")]
    for (lbl, unit), r in zip(labels, R.values()):
        ws.cell(row=r, column=1, value=lbl).font = F_BOLD
        ws.cell(row=r, column=2, value=unit).font = F_NOTE
    _put(ws, f"{_col(0)}{R['t']}", 0, FMT_INT, F_HDR, FILL_HDR)
    _put(ws, f"{_col(0)}{R['cal']}", "COD", FMT_GEN, F_HDR, FILL_HDR)
    for t in range(1, N_YRS + 1):
        c, p = _col(t), _col(t - 1)
        _put(ws, f"{c}{R['t']}", f"={p}{R['t']}+1", FMT_INT, F_HDR, FILL_HDR)
        _put(ws, f"{c}{R['cal']}", f"=cod_year+{c}{R['t']}-1", FMT_INT, F_HDR, FILL_HDR)
        _put(ws, f"{c}{R['op']}", f"=IF({c}${R['t']}<=project_life_yrs,1,0)", FMT_INT)
    for cell in (ws[f"A{R['t']}"], ws[f"B{R['t']}"], ws[f"A{R['cal']}"], ws[f"B{R['cal']}"]):
        cell.fill = FILL_HDR
    return R


class _Grid:
    """Writes label/unit/formula rows across the 50 annual columns.

    ``tmpl`` is a format string; ``{c}``/``{p}`` = this/previous column letter and any
    ``{key}`` is the row number of a previously written row on the same sheet.
    ``[[Sheet.key]]`` tokens are resolved after all sheets exist (cross-sheet refs).
    """

    def __init__(self, ws, rows: dict, start: int):
        self.ws, self.R, self.r = ws, rows, start

    def section(self, text: str):
        _section(self.ws, self.r, text, LAST_YR_COL)
        self.r += 1

    def blank(self):
        self.r += 1

    def row(self, key, label, unit, tmpl, fmt=FMT_USD, y0=None, bold=False, font=None,
            fill=None, total=False, note=None):
        ws, r = self.ws, self.r
        ws.cell(row=r, column=1, value=label).font = F_BOLD if bold else F_CALC
        ws.cell(row=r, column=2, value=_unit(unit)).font = F_NOTE
        self.R[key] = r
        if y0 is not None:
            _put(ws, f"{_col(0)}{r}", y0.format(**self.R, c=_col(0), r=r) if isinstance(y0, str) else y0,
                 fmt, font or (F_BOLD_CALC if bold else F_CALC), fill)
        for t in range(1, N_YRS + 1):
            c, p = _col(t), _col(t - 1)
            val = tmpl.format(**self.R, c=c, p=p, r=r) if isinstance(tmpl, str) else tmpl(t)
            _put(ws, f"{c}{r}", val, fmt, font or (F_BOLD_CALC if bold else F_CALC), fill)
        if total:
            for col in range(1, LAST_YR_COL + 1):
                ws.cell(row=r, column=col).border = THIN_TOP
        if note:
            ws.cell(row=r, column=1).comment = Comment(note, "model")
        self.r += 1
        return r


def _cashflow_sheet(bk: _Book, fi: dict) -> None:
    ws = bk.sheet("CashFlow")
    _title(ws, "Annual cash flow (selected production case)",
           "Column C = COD (time 0). Years beyond the project life calculate to zero. "
           "Green rows link to Debt / BackLeverage / TaxEquity.")
    R = _year_header(ws)
    g = _Grid(ws, R, R["op"] + 1)
    g.row("ppa", "PPA flag", "1 = PPA", '=IF(AND(revenue_mode="PPA then merchant",{c}$3<=ppa_term_yrs),1,0)*{c}$5', FMT_INT)
    g.row("toll", "BESS toll flag", "1 = toll",
          '=IF(AND(storage_enabled,bess_revenue_mode="Tolling / capacity",{c}$3<=bess_toll_term_yrs),1,0)*{c}$5', FMT_INT)
    g.blank()

    g.section("Energy")
    g.row("deg", "Degradation factor", "x", "=(1-degradation_pct)^({c}$3-1)*{c}$5", FMT_PCT)
    g.row("energy", "Net energy (selected case)", "MWh", "=energy_y1_sel*{c}{deg}", FMT_NUM, bold=True)
    g.blank()

    g.section("Prices")
    g.row("ppa_px", "PPA price (escalated)", "$/MWh", "=ppa_price_mwh*(1+ppa_escalator_pct)^({c}$3-1)", FMT_USD2)
    curve = fi.get("merchant_curve") or []
    g.row("m_ovr", "Merchant curve override (optional input)", "$/MWh",
          lambda t: curve[t - 1] if t - 1 < len(curve) and curve[t - 1] is not None else None,
          FMT_USD2, font=F_IN, fill=FILL_KEY,
          note="Blue input row: type a price for any year to override the escalated merchant "
               "price. Leave blank to use merchant price x escalator.")
    g.row("m_px", "Merchant price used", "$/MWh",
          '=IF({c}{m_ovr}="",merchant_price_mwh*(1+merchant_escalator_pct)^({c}$3-1),{c}{m_ovr})', FMT_USD2)
    g.row("pv_px", "Realized PV energy price", "$/MWh", "=IF({c}{ppa}=1,{c}{ppa_px},{c}{m_px})", FMT_USD2, bold=True)
    g.row("rec_px", "REC price (merchant years only)", "$/MWh", "=IF({c}{ppa}=1,0,rec_price_mwh)*{c}$5", FMT_USD2)
    g.blank()

    g.section("Revenue")
    g.row("pv_rev", "PV energy revenue", "$", "={c}{energy}*{c}{pv_px}")
    g.row("rec_rev", "REC revenue", "$", "={c}{energy}*{c}{rec_px}")
    g.row("b_toll", "BESS tolling / capacity revenue", "$",
          "={c}{toll}*bess_toll_per_kw_month*bess_mw*1000*12*(1+bess_revenue_escalator_pct)^({c}$3-1)")
    g.row("b_arb", "BESS merchant arbitrage revenue", "$",
          "=IF(storage_enabled,1,0)*(1-{c}{toll})*{c}$5*bess_mwh*bess_cycles_per_yr*bess_rte_pct"
          "*bess_merchant_spread_mwh*(1+bess_revenue_escalator_pct)^({c}$3-1)")
    g.row("rev", "Total revenue", "$", "=SUM({c}{pv_rev}:{c}{b_arb})", bold=True, total=True)
    g.row("m_rev", "of which merchant (PV outside PPA + RECs + BESS arbitrage)", "$",
          "=(1-{c}{ppa})*({c}{pv_rev}+{c}{rec_rev})+{c}{b_arb}")
    g.row("m_share", "Merchant share of revenue", "%", "=IF({c}{rev}>0,{c}{m_rev}/{c}{rev},0)", FMT_PCT)
    g.blank()

    g.section("Operating expenses")
    g.row("esc", "Opex escalation factor", "x", "=(1+opex_escalator_pct)^({c}$3-1)*{c}$5", FMT_NUM2)
    g.row("pv_om", "PV O&M, asset mgmt, insurance", "$", "=pv_opex_per_kwdc_yr*mwdc*1000*{c}{esc}")
    g.row("b_om", "BESS O&M", "$", "=IF(storage_enabled,1,0)*bess_opex_per_kwh_yr*bess_mwh*1000*{c}{esc}")
    g.row("b_aug", "BESS augmentation reserve", "$",
          "=IF(storage_enabled,1,0)*bess_augmentation_per_kwh_yr*bess_mwh*1000*{c}{esc}")
    g.row("lease", "Land lease", "$", "=IF(land_purchase>0,0,land_lease_per_acre_yr*gross_acres)*{c}{esc}")
    g.row("ptax", "Property tax", "$", "=property_tax_pct_capex*capex_total*{c}{esc}")
    g.row("opex", "Total opex", "$", "=SUM({c}{pv_om}:{c}{ptax})", bold=True, total=True)
    g.blank()
    g.row("ebitda", "EBITDA = CFADS", "$", "={c}{rev}-{c}{opex}", bold=True, total=True)
    g.row("tv", "Terminal value less decommissioning (final year)", "$",
          "=IF({c}$3=project_life_yrs,terminal_value_multiple*{c}{ebitda}-decom_cost,0)")
    g.blank()

    g.section("OpCo senior debt and reserves (from Debt sheet)")
    g.row("int", "Interest", "$", "=Debt!{c}[[Debt.int]]", font=F_LINK)
    g.row("prin", "Scheduled principal", "$", "=Debt!{c}[[Debt.prin]]", font=F_LINK)
    g.row("ds", "Total debt service", "$", "={c}{int}+{c}{prin}", bold=True)
    g.row("sweep", "Cash sweep (prepayment)", "$", "=Debt!{c}[[Debt.sweep]]", font=F_LINK)
    g.row("dscr", "DSCR (selected case)", "x", "=Debt!{c}[[Debt.dscr]]", FMT_X, font=F_LINK)
    g.row("res_int", "Interest earned on reserves", "$", "=Debt!{c}[[Debt.res_int]]", font=F_LINK)
    g.row("res_rel", "Reserve releases", "$", "=Debt!{c}[[Debt.res_rel]]", font=F_LINK)
    g.blank()

    g.section("Tax and tax credits (project level)")
    g.row("macrs", "Depreciation rate", "%",
          '=IF(depreciation_method="5-yr MACRS",IF({c}$3=1,macrs_bonus_pct,0)+(1-macrs_bonus_pct)*'
          'IF({c}$3<=ROWS(macrs_table),INDEX(macrs_table,{c}$3),0),'
          'IF({c}$3<=MAX(1,depreciation_years),1/MAX(1,depreciation_years),0))*{c}$5', FMT_PCT2,
          note="5-yr MACRS (+bonus in year 1) or straight-line over depreciation_years")
    g.row("dep", "Tax depreciation", "$", "=dep_basis*{c}{macrs}")
    g.row("ti", "Taxable income (EBITDA - interest - depreciation + reserve interest)", "$",
          "={c}{ebitda}-{c}{int}-{c}{dep}+{c}{res_int}")
    g.row("tax_pre", "Tax before credits (negative = benefit)", "$", "=tax_rate_pct*{c}{ti}")
    g.row("itc_face", "ITC generated (face value, year 1)", "$", "=IF({c}$3=1,itc_amount,0)")
    g.row("ptc", "PTC generated (PV energy)", "$",
          "=pv_ptc*{c}{energy}*ptc_rate_mwh*(1+ptc_escalator_pct)^({c}$3-1)*ptc_mult*IF({c}$3<=ptc_term_yrs,1,0)")
    g.row("ptc_proc", "PTC transfer proceeds (Transfer only)", "$", "=ts_transfer*{c}{ptc}*ptc_transfer_price")
    g.row("cred_used", "Credits used against tax (Self-use / Tax equity)", "$", "=(1-ts_transfer)*({c}{itc_face}+{c}{ptc})")
    g.row("te_tax", "Tax equity share of tax items", "%", "=TaxEquity!{c}[[TaxEquity.a_tax]]", FMT_PCT, font=F_LINK)
    g.row("te_inc", "Taxable income / (loss) allocated to tax equity", "$", "=TaxEquity!{c}[[TaxEquity.inc]]", font=F_LINK)
    g.row("tax_prebl", "Sponsor tax before back-leverage interest", "$",
          "=tax_rate_pct*({c}{ti}-{c}{te_inc})-(1-{c}{te_tax})*{c}{cred_used}")
    g.row("bl_int", "Back-leverage interest (HoldCo)", "$", "=BackLeverage!{c}[[BackLeverage.int]]", font=F_LINK)
    g.row("bl_shield", "Tax shield on back-leverage interest", "$", "=tax_rate_pct*{c}{bl_int}")
    g.row("tax", "Sponsor net tax paid / (benefit)", "$", "={c}{tax_prebl}-{c}{bl_shield}", bold=True, total=True)
    g.blank()

    g.section("Distribution waterfall")
    g.row("w_cfads", "CFADS", "$", "={c}{ebitda}")
    g.row("w_ds", "less: OpCo debt service", "$", "=-{c}{ds}")
    g.row("w_sweep", "less: cash sweep", "$", "=-{c}{sweep}")
    g.row("w_res", "plus: reserve interest and releases", "$", "={c}{res_int}+{c}{res_rel}")
    g.row("cad", "Cash available for distribution (OpCo)", "$", "=SUM({c}{w_cfads}:{c}{w_res})", bold=True, total=True)
    g.row("te_cash", "Tax equity share of cash", "%", "=TaxEquity!{c}[[TaxEquity.a_cash]]", FMT_PCT, font=F_LINK)
    g.row("te_dist", "less: tax equity cash distributions", "$", "=-{c}{te_cash}*{c}{cad}")
    g.row("sp_dist", "Sponsor distributions (HoldCo, before back-leverage)", "$", "={c}{cad}+{c}{te_dist}", bold=True)
    g.row("bl_ds", "less: back-leverage debt service", "$", "=-BackLeverage!{c}[[BackLeverage.dsv]]", font=F_LINK)
    g.row("sp_cash", "Sponsor cash after back-leverage", "$", "={c}{sp_dist}+{c}{bl_ds}", bold=True, total=True)
    g.blank()

    g.section("Sponsor equity cash flow")
    g.row("te_buy", "less: buyout of tax equity interest", "$", "=-TaxEquity!{c}[[TaxEquity.buy]]", font=F_LINK)
    g.row("eq", "Sponsor equity cash flow (cash + PTC proceeds - tax + terminal - buyout)", "$",
          "={c}{sp_cash}+{c}{ptc_proc}-{c}{tax}+{c}{tv}+{c}{te_buy}", y0="=-sponsor_equity", bold=True)
    g.row("eq_pre", "Memo: sponsor cash flow without back-leverage", "$",
          "={c}{sp_dist}+{c}{ptc_proc}-{c}{tax_prebl}+{c}{tv}+{c}{te_buy}", y0="=-sponsor_equity_pre_bl")
    g.blank()

    g.section("Unlevered cash flow")
    g.row("ul_pre", "Unlevered pre-tax cash flow (no credits)", "$", "={c}{ebitda}+{c}{tv}", y0="=-capex_total", bold=True)
    g.row("ul_tax", "Unlevered tax on (EBITDA - depreciation)", "$", "=tax_rate_pct*({c}{ebitda}-{c}{dep})")
    g.row("ptc_val", "PTC value (proceeds if transferred, else face)", "$",
          "=IF(ts_transfer=1,{c}{ptc_proc},{c}{ptc})")
    g.row("cred_val", "Credit value (PTC value + ITC face if not transferred)", "$",
          "={c}{ptc_val}+(1-ts_transfer)*{c}{itc_face}")
    g.row("ul_post", "Unlevered after-tax cash flow", "$", "={c}{ebitda}-{c}{ul_tax}+{c}{cred_val}+{c}{tv}",
          y0="=-capex_total+itc_proceeds", bold=True)
    g.blank()

    g.section("Contracted vs merchant valuation (unlevered pre-tax CFADS at COD)")
    g.row("cf_c", "Contracted cash flow = EBITDA x (1 - merchant share)", "$", "={c}{ebitda}*(1-{c}{m_share})")
    g.row("cf_m", "Merchant cash flow = EBITDA x merchant share + terminal", "$",
          "={c}{ebitda}*{c}{m_share}+{c}{tv}")
    g.row("cf_v", "Value-basis cash flow (for the implied blended rate)", "$", "={c}{ul_pre}",
          y0="=-project_value")
    g.blank()

    g.section("Returns and valuation")
    rng = lambda key: f"{_col(0)}{R[key]}:{_col(N_YRS)}{R[key]}"  # noqa: E731
    yr = lambda key: YR_RANGE.format(r=R[key])                    # noqa: E731
    _kv_block(bk, ws, g, [
        ("r_eirr", "Sponsor equity IRR (after tax, after back-leverage)", f'=IFERROR(IRR({rng("eq")}),"n/a")', FMT_PCT2, "equity_irr", True),
        ("r_eirr0", "Sponsor equity IRR without back-leverage", f'=IFERROR(IRR({rng("eq_pre")}),"n/a")', FMT_PCT2, "equity_irr_pre_bl", False),
        ("r_bleff", "Back-leverage IRR effect", '=IF(AND(ISNUMBER(equity_irr),ISNUMBER(equity_irr_pre_bl)),equity_irr-equity_irr_pre_bl,"n/a")', FMT_PCT2, "bl_irr_effect", False),
        ("r_enpv", "Sponsor equity NPV @ discount rate", f"={_col(0)}{R['eq']}+NPV(discount_rate_pct,{yr('eq')})", FMT_USD, "equity_npv", False),
        ("r_pirr", "Project IRR (unlevered, pre-tax, no credits)", f'=IFERROR(IRR({rng("ul_pre")}),"n/a")', FMT_PCT2, "project_irr_pre_tax", False),
        ("r_pirr2", "Project IRR (unlevered, after tax, incl. credits)", f'=IFERROR(IRR({rng("ul_post")}),"n/a")', FMT_PCT2, "project_irr_after_tax", False),
        ("r_npvc", "NPV of contracted cash flows @ contracted rate", f"=NPV(discount_rate_contracted_pct,{yr('cf_c')})", FMT_USD, "npv_contracted", False),
        ("r_npvm", "NPV of merchant cash flows @ merchant rate", f"=NPV(discount_rate_merchant_pct,{yr('cf_m')})", FMT_USD, "npv_merchant", False),
        ("r_val", "Project value (contracted + merchant)", "=npv_contracted+npv_merchant", FMT_USD, "project_value", True),
        ("r_blend", "Implied blended discount rate", f'=IFERROR(IRR({rng("cf_v")}),"n/a")', FMT_PCT2, "blended_discount_rate", False),
        ("r_lcoe", "LCOE (simple: capex - ITC value + PV opex - PV of PTC value) / PV energy",
         f"=IF(NPV(discount_rate_pct,{yr('energy')})=0,0,(capex_total-IF(ts_transfer=1,itc_proceeds,itc_amount)"
         f"+NPV(discount_rate_pct,{yr('opex')})-NPV(discount_rate_pct,{yr('ptc_val')}))"
         f"/NPV(discount_rate_pct,{yr('energy')}))", FMT_USD2, "lcoe_mwh", False),
        ("r_ptc", "PTC generated, total nominal", f"=SUM({yr('ptc')})", FMT_USD, "ptc_total", False),
        ("r_tv", "Terminal value less decommissioning", f"=SUM({yr('tv')})", FMT_USD, "terminal_total", False),
        ("r_y1rev", "Year-1 revenue", f"={_col(1)}{R['rev']}", FMT_USD, "year1_revenue", False),
        ("r_y1ebitda", "Year-1 EBITDA", f"={_col(1)}{R['ebitda']}", FMT_USD, "year1_ebitda", False),
    ])
    ws.freeze_panes = f"{_col(1)}{R['op'] + 1}"
    _annual_widths(ws, 60)
    bk.rows["CashFlow"] = R


def _debt_sheet(bk: _Book) -> None:
    ws = bk.sheet("Debt")
    _title(ws, "OpCo senior term debt: lender cases, sculpting, sizing, amortization, reserves",
           "Target DS_t = MAX(lender CFADS,0) x [(1 - merchant share)/DSCR contracted + merchant share/"
           "DSCR merchant] (P50) and MAX(lender CFADS P99,0)/DSCR P99. Capacity = NPV(rate, target DS). "
           "Term debt = MIN of the limits. Lender cases apply the merchant revenue haircut.")
    R = _year_header(ws)
    g = _Grid(ws, R, R["op"] + 1)
    cf = "CashFlow!{c}[[CashFlow.%s]]"
    g.row("dflag", "OpCo debt flag (in tenor and structure on)", "1/0",
          "=IF({c}$3<=tenor_eff,1,0)*{c}$5*opco_on", FMT_INT)
    g.row("in_ten", "Within OpCo tenor", "1/0", "=IF({c}$3<=tenor_eff,1,0)*{c}$5", FMT_INT)
    g.blank()
    g.section("Lender cases (energy by case; merchant revenue haircut)")
    g.row("ppa", "PPA flag", "1 = PPA", "=" + cf % "ppa", FMT_INT, font=F_LINK)
    g.row("deg", "Degradation factor", "x", "=" + cf % "deg", FMT_PCT, font=F_LINK)
    g.row("unit", "PV energy + REC price", "$/MWh", f"={cf % 'pv_px'}+{cf % 'rec_px'}", FMT_USD2, font=F_LINK)
    g.row("toll", "BESS toll revenue", "$", "=" + cf % "b_toll", font=F_LINK)
    g.row("arb", "BESS arbitrage revenue", "$", "=" + cf % "b_arb", font=F_LINK)
    g.row("opex", "Opex", "$", "=" + cf % "opex", font=F_LINK)
    g.row("cfads", "Project CFADS (selected case)", "$", "=" + cf % "ebitda", font=F_LINK)
    g.row("pvh", "Lender PV price factor (haircut in merchant years)", "x",
          "=IF({c}{ppa}=1,1,1-merchant_haircut_pct)*{c}$5", FMT_PCT)
    g.row("e50", "P50 energy", "MWh", "=p50_mwh*{c}{deg}", FMT_NUM)
    g.row("e90", "P90 energy", "MWh", "=p90_mwh*{c}{deg}", FMT_NUM)
    g.row("e99", "P99 (1-yr) energy", "MWh", "=p99_mwh*{c}{deg}", FMT_NUM)
    g.row("lrev50", "Lender revenue - P50", "$", "={c}{e50}*{c}{unit}*{c}{pvh}+{c}{toll}+{c}{arb}*(1-merchant_haircut_pct)")
    g.row("lmer50", "Lender merchant revenue - P50", "$",
          "=(1-{c}{ppa})*{c}{e50}*{c}{unit}*(1-merchant_haircut_pct)+{c}{arb}*(1-merchant_haircut_pct)")
    g.row("lm50", "Lender merchant share - P50", "%", "=IF({c}{lrev50}>0,{c}{lmer50}/{c}{lrev50},0)", FMT_PCT)
    g.row("lc50", "Lender CFADS - P50", "$", "={c}{lrev50}-{c}{opex}", bold=True)
    g.row("lrev99", "Lender revenue - P99", "$", "={c}{e99}*{c}{unit}*{c}{pvh}+{c}{toll}+{c}{arb}*(1-merchant_haircut_pct)")
    g.row("lc99", "Lender CFADS - P99", "$", "={c}{lrev99}-{c}{opex}", bold=True)
    g.row("c50", "Project CFADS - P50 (no haircut)", "$", "={c}{e50}*{c}{unit}+{c}{toll}+{c}{arb}-{c}{opex}")
    g.row("c90", "Project CFADS - P90 (no haircut)", "$", "={c}{e90}*{c}{unit}+{c}{toll}+{c}{arb}-{c}{opex}")
    g.row("c99", "Project CFADS - P99 (no haircut)", "$", "={c}{e99}*{c}{unit}+{c}{toll}+{c}{arb}-{c}{opex}")
    g.blank()
    g.section("Sculpted target debt service")
    g.row("t50", "Target DS - P50 (contracted / merchant DSCRs)", "$",
          "={c}{dflag}*MAX({c}{lc50},0)*((1-{c}{lm50})/dscr_target_p50+{c}{lm50}/dscr_merchant)")
    g.row("t99", "Target DS - P99", "$", "={c}{dflag}*MAX({c}{lc99},0)/dscr_target_p99")
    g.blank()

    g.section("Debt sizing")
    yr = lambda key: YR_RANGE.format(r=R[key])  # noqa: E731
    C = _col(0)
    _kv_block(bk, ws, g, [
        ("cap50", "Debt capacity - P50 sculpt (NPV of target DS)", f"=NPV(debt_rate_pct,{yr('t50')})", FMT_USD, "debt_p50", False),
        ("cap99", "Debt capacity - P99 sculpt (NPV of target DS)", f"=NPV(debt_rate_pct,{yr('t99')})", FMT_USD, "debt_p99", False),
        ("capg", "Max gearing x project cost before fees and reserves", "=max_gearing_pct*tpc_pre_fee", FMT_USD, "gearing_cap", False),
        ("capf", "Funding need (project cost before fees - ITC proceeds)", "=tpc_pre_fee-itc_proceeds", FMT_USD, "funding_cap", False),
        ("capc", "Construction loan balance (term conversion only)", "=IF(conv_on=1,cons_loan_cod,debt_p50)", FMT_USD, "conv_cap", False),
    ])
    _kv_block(bk, ws, g, [
        ("td", "TERM DEBT = MAX(0, MIN of the above) x OpCo switch",
         "=opco_on*MAX(0,MIN(debt_p50,debt_p99,gearing_cap,funding_cap,conv_cap))", FMT_USD, "term_debt", True),
        ("bind", "Binding constraint",
         '=IF(term_debt<=0,"No debt",IF(term_debt=debt_p50,"P50 DSCR",IF(term_debt=debt_p99,"P99 DSCR",'
         'IF(term_debt=gearing_cap,"Max gearing",IF(term_debt=funding_cap,"Funding need","Construction loan balance")))))',
         FMT_GEN, "debt_binding", False),
        ("scale", "Sculpt scaling factor (term debt / binding sculpt capacity)",
         "=IF(MIN(debt_p50,debt_p99)>0,term_debt/MIN(debt_p50,debt_p99),0)", FMT_NUM2, "ds_scale", False),
    ])
    g.blank()

    g.section("Scheduled amortization (sculpted to the binding case, before any sweep)")
    g.row("sds", "Scheduled debt service", "$", "=IF(debt_p50<=debt_p99,{c}{t50},{c}{t99})*ds_scale")
    g.row("sopen", "Scheduled opening balance", "$", "={p}[[Debt.sclose]]")
    g.row("sint", "Scheduled interest", "$", "={c}{sopen}*debt_rate_pct")
    g.row("sprin", "Scheduled principal", "$", "={c}{sds}-{c}{sint}")
    g.row("sclose", "Scheduled closing balance", "$", "={c}{sopen}-{c}{sprin}", y0="=term_debt")
    g.blank()
    g.section("Actual amortization (with merchant-period cash sweep)")
    g.row("open", "Opening balance", "$", "={p}[[Debt.close]]")
    g.row("int", "Interest", "$", "={c}{open}*debt_rate_pct")
    g.row("prin", "Principal (scheduled, capped at balance)", "$", "=MIN({c}{sprin},{c}{open})")
    g.row("dsv", "Debt service", "$", "={c}{int}+{c}{prin}", bold=True)
    g.row("sweep", "Cash sweep (merchant years)", "$",
          "=MIN(cash_sweep_pct_merchant*MAX({c}{cfads}-{c}{int}-{c}{prin},0)*(1-{c}{ppa}),{c}{open}-{c}{prin})")
    g.row("close", "Closing balance", "$", "={c}{open}-{c}{prin}-{c}{sweep}", y0="=term_debt", bold=True, total=True)
    g.blank()
    g.section("DSCRs (OpCo)")
    g.row("dscr", "DSCR - selected case", "x", '=IF({c}{dsv}>0,{c}{cfads}/{c}{dsv},"")', FMT_X, bold=True)
    g.row("dscr50", "DSCR - P50", "x", '=IF({c}{dsv}>0,{c}{c50}/{c}{dsv},"")', FMT_X)
    g.row("dscr90", "DSCR - P90", "x", '=IF({c}{dsv}>0,{c}{c90}/{c}{dsv},"")', FMT_X)
    g.row("dscr99", "DSCR - P99", "x", '=IF({c}{dsv}>0,{c}{c99}/{c}{dsv},"")', FMT_X)
    g.row("cf_ten", "CFADS within OpCo tenor (for LLCR)", "$", "={c}{cfads}*{c}{in_ten}")
    g.blank()
    g.section("Reserves")
    _kv_block(bk, ws, g, [
        ("dsra", "DSRA = months / 12 x year-1 OpCo debt service", f"=dsra_months/12*{_col(1)}{R['dsv']}", FMT_USD, "dsra_amt", False),
        ("omr", "O&M reserve = months / 12 x year-1 opex", f"=om_reserve_months/12*{_col(1)}{R['opex']}", FMT_USD, "om_reserve_amt", False),
    ])
    g.row("res_int", "Interest earned on reserves", "$",
          "=reserve_interest_pct*(dsra_amt*{c}{in_ten}+om_reserve_amt*{c}$5)")
    g.row("res_rel", "Reserve releases (DSRA at maturity, O&M at end of life)", "$",
          "=dsra_amt*IF({c}$3=tenor_eff,1,0)+om_reserve_amt*IF({c}$3=project_life_yrs,1,0)")
    g.blank()
    g.section("Debt metrics (OpCo)")
    cnt = lambda key: f"COUNT({yr(key)})"  # noqa: E731
    na = lambda key, f: f'=IF({cnt(key)}=0,"n/a",{f})'  # noqa: E731
    _kv_block(bk, ws, g, [
        ("mind", "Minimum DSCR (selected case)", na("dscr", f"MIN({yr('dscr')})"), FMT_X, "min_dscr", True),
        ("avgd", "Average DSCR (selected case)", na("dscr", f"AVERAGE({yr('dscr')})"), FMT_X, "avg_dscr", False),
        ("min50", "Minimum DSCR - P50", na("dscr50", f"MIN({yr('dscr50')})"), FMT_X, "min_dscr_p50", False),
        ("avg50", "Average DSCR - P50", na("dscr50", f"AVERAGE({yr('dscr50')})"), FMT_X, "avg_dscr_p50", False),
        ("min90", "Minimum DSCR - P90", na("dscr90", f"MIN({yr('dscr90')})"), FMT_X, "min_dscr_p90", False),
        ("min99", "Minimum DSCR - P99", na("dscr99", f"MIN({yr('dscr99')})"), FMT_X, "min_dscr_p99", False),
        ("avg99", "Average DSCR - P99", na("dscr99", f"AVERAGE({yr('dscr99')})"), FMT_X, "avg_dscr_p99", False),
        ("llcr", "LLCR = NPV(rate, CFADS over tenor) / term debt",
         f'=IF(term_debt>0,NPV(debt_rate_pct,{yr("cf_ten")})/term_debt,"n/a")', FMT_X, "llcr", True),
        ("plcr", "PLCR = NPV(rate, CFADS over life) / term debt",
         f'=IF(term_debt>0,NPV(debt_rate_pct,{yr("cfads")})/term_debt,"n/a")', FMT_X, "plcr", False),
        ("lock", "Years below lock-up DSCR (OpCo; HoldCo if no OpCo debt)",
         f'=IF(term_debt>0,COUNTIF({yr("dscr")},"<"&lockup_dscr),COUNTIF(BackLeverage!{_col(1)}[[BackLeverage.dscr]]:{_col(N_YRS)}[[BackLeverage.dscr]],"<"&lockup_dscr))',
         FMT_INT, "lockup_years", False),
        ("swt", "Total cash sweep", f"=SUM({yr('sweep')})", FMT_USD, "sweep_total", False),
        ("chk", "Check: balance at end of tenor (should be 0)",
         f"=IF(tenor_eff>0,INDEX({yr('close')},tenor_eff),0)", FMT_USD, None, False),
    ])
    ws.freeze_panes = f"{_col(1)}{R['op'] + 1}"
    _annual_widths(ws, 60)
    bk.rows["Debt"] = R


def _backleverage_sheet(bk: _Book) -> None:
    ws = bk.sheet("BackLeverage")
    _title(ws, "HoldCo back-leverage: sized on sponsor distributions (structurally subordinated)",
           "Sizing base = (lender CFADS - OpCo debt service) x (1 - tax equity cash share). With tax "
           "equity, back-leverage relies on a TE forbearance; DSCR is on sponsor cash only.")
    R = _year_header(ws)
    g = _Grid(ws, R, R["op"] + 1)
    g.row("flag", "Back-leverage flag (in tenor and structure on)", "1/0",
          "=IF({c}$3<=bl_tenor_eff,1,0)*{c}$5*bl_on", FMT_INT)
    g.row("in_ten", "Within back-leverage tenor", "1/0", "=IF({c}$3<=bl_tenor_eff,1,0)*{c}$5", FMT_INT)
    g.row("share", "Sponsor cash share (1 - TE cash share)", "%",
          "=1-TaxEquity!{c}[[TaxEquity.a_cash]]", FMT_PCT, font=F_LINK)
    g.row("opds", "OpCo debt service", "$", "=Debt!{c}[[Debt.dsv]]", font=F_LINK)
    g.row("sd50", "Sponsor distributions for sizing - P50", "$",
          "={c}{share}*(Debt!{c}[[Debt.lc50]]-{c}{opds})")
    g.row("sd99", "Sponsor distributions for sizing - P99", "$",
          "={c}{share}*(Debt!{c}[[Debt.lc99]]-{c}{opds})")
    g.row("t50", "Target DS - P50", "$", "={c}{flag}*MAX({c}{sd50},0)/bl_dscr_target")
    g.row("t99", "Target DS - P99", "$", "={c}{flag}*MAX({c}{sd99},0)/bl_dscr_p99")
    g.blank()
    g.section("Back-leverage sizing")
    yr = lambda key: YR_RANGE.format(r=R[key])  # noqa: E731
    _kv_block(bk, ws, g, [
        ("cap50", "Capacity - P50 sculpt (NPV of target DS)", f"=NPV(bl_rate_pct,{yr('t50')})", FMT_USD, "bl_p50", False),
        ("cap99", "Capacity - P99 sculpt (NPV of target DS)", f"=NPV(bl_rate_pct,{yr('t99')})", FMT_USD, "bl_p99", False),
        ("capc", "Max % x project cost before fees and reserves", "=bl_max_pct_of_cost*tpc_pre_fee", FMT_USD, "bl_cap_cost", False),
        ("capf", "Funding need = (uses before BL fee - debt - ITC - TE) / (1 - BL fee)",
         "=(uses_pre_bl-term_debt-itc_proceeds-te_investment)/(1-bl_fee_pct)", FMT_USD, "bl_cap_need", False),
    ])
    _kv_block(bk, ws, g, [
        ("amt", "BACK-LEVERAGE = MAX(0, MIN of the above) x HoldCo switch",
         "=bl_on*MAX(0,MIN(bl_p50,bl_p99,bl_cap_cost,bl_cap_need))", FMT_USD, "bl_amount", True),
        ("bind", "Binding constraint",
         '=IF(bl_on=0,"n/a",IF(bl_amount<=0,"None",IF(bl_amount=bl_p50,"P50 DSCR",IF(bl_amount=bl_p99,"P99 DSCR",'
         'IF(bl_amount=bl_cap_cost,"Max % of project cost","Funding need")))))', FMT_GEN, "bl_binding", False),
        ("scale", "Sculpt scaling factor", "=IF(MIN(bl_p50,bl_p99)>0,bl_amount/MIN(bl_p50,bl_p99),0)",
         FMT_NUM2, "bl_scale", False),
    ])
    g.blank()
    g.section("Amortization")
    g.row("dsv", "Debt service", "$", "=IF(bl_p50<=bl_p99,{c}{t50},{c}{t99})*bl_scale", bold=True)
    g.row("open", "Opening balance", "$", "={p}[[BackLeverage.close]]")
    g.row("int", "Interest", "$", "={c}{open}*bl_rate_pct")
    g.row("prin", "Principal", "$", "={c}{dsv}-{c}{int}")
    g.row("close", "Closing balance", "$", "={c}{open}-{c}{prin}", y0="=bl_amount", bold=True, total=True)
    g.blank()
    g.section("HoldCo coverage (selected case, actual sponsor distributions)")
    g.row("sd", "Sponsor distributions (before back-leverage)", "$",
          "=CashFlow!{c}[[CashFlow.sp_dist]]", font=F_LINK)
    g.row("dscr", "HoldCo DSCR", "x", '=IF({c}{dsv}>0,{c}{sd}/{c}{dsv},"")', FMT_X, bold=True)
    g.row("sd_ten", "Distributions within tenor (for LLCR)", "$", "={c}{sd}*{c}{in_ten}")
    g.blank()
    cnt = f"COUNT({yr('dscr')})"
    _kv_block(bk, ws, g, [
        ("mind", "Minimum HoldCo DSCR", f'=IF({cnt}=0,"n/a",MIN({yr("dscr")}))', FMT_X, "bl_min_dscr", True),
        ("avgd", "Average HoldCo DSCR", f'=IF({cnt}=0,"n/a",AVERAGE({yr("dscr")}))', FMT_X, "bl_avg_dscr", False),
        ("llcr", "HoldCo LLCR", f'=IF(bl_amount>0,NPV(bl_rate_pct,{yr("sd_ten")})/bl_amount,"n/a")', FMT_X, "bl_llcr", False),
        ("chk", "Check: balance at end of tenor (should be 0)",
         f"=IF(bl_tenor_eff>0,INDEX({yr('close')},bl_tenor_eff),0)", FMT_USD, None, False),
    ])
    ws.freeze_panes = f"{_col(1)}{R['op'] + 1}"
    _annual_widths(ws, 60)
    bk.rows["BackLeverage"] = R


def _tax_equity_sheet(bk: _Book) -> None:
    """Partnership flip: sizing passes, yield-based flip, capital accounts / DRO, buyout."""
    ws = bk.sheet("TaxEquity")
    _title(ws, "Tax equity partnership flip: sizing, flip, capital accounts, DRO",
           "Active only when Tax-credit structure = 'Tax equity partnership flip'. Sizing: NPV at the "
           "target IRR of the pre-flip stream through the target flip year, re-run twice with "
           "capital-account limits, then an Aitken step. Flip: when the TE's cumulative IRR reaches "
           "target (on/after the target year), or a fixed year. Losses beyond capital account + DRO + "
           "minimum gain go to the sponsor and are charged back from later income.")
    R = _year_header(ws)
    g = _Grid(ws, R, R["op"] + 1)
    LAST = _col(N_YRS)

    g.section("Project-level items (from CashFlow / Debt)")
    g.row("ti", "Taxable income / (loss)", "$", "=CashFlow!{c}[[CashFlow.ti]]", font=F_LINK)
    g.row("tax_pre", "Tax before credits (negative = benefit)", "$", "=CashFlow!{c}[[CashFlow.tax_pre]]", font=F_LINK)
    g.row("itc", "ITC generated (year 1)", "$", "=CashFlow!{c}[[CashFlow.itc_face]]", font=F_LINK)
    g.row("cred", "Credits generated (ITC + PTC)", "$", "={c}{itc}+CashFlow!{c}[[CashFlow.ptc]]", font=F_LINK)
    g.row("cad", "Cash available for distribution (after OpCo debt service)", "$", "=CashFlow!{c}[[CashFlow.cad]]", font=F_LINK)
    g.row("debt", "OpCo debt closing balance (nonrecourse)", "$", "=Debt!{c}[[Debt.close]]", font=F_LINK)
    g.row("book", "Book value of assets (basis + land - depreciation)", "$",
          "={p}{book}-CashFlow!{c}[[CashFlow.dep]]", y0="=dep_basis+land_purchase")
    g.row("mg", "Partnership minimum gain = MAX(0, debt - book value)", "$", "=MAX(0,{c}{debt}-{c}{book})*{c}$5")
    g.row("mg_room", "TE share of minimum gain (pre-flip allocation %)", "$", "=te_on*te_pre_flip_alloc_pct*{c}{mg}",
          note="Losses funded by nonrecourse OpCo debt can be allocated beyond capital (Treas. Reg. 1.704-2). "
                "Minimum-gain chargeback after the flip is not modelled.")
    g.blank()

    g.section("Sizing: pre-flip shares through the target flip year")
    g.row("s_flag", "Sizing window (t <= target flip year)", "1 = in", "=te_on*IF({c}$3<=te_flip_eff,1,0)*{c}$5", FMT_INT)
    g.row("s_dist", "Cash share of CAD", "$", "={c}{s_flag}*te_pre_flip_cash_pct*{c}{cad}")
    g.row("s_itc", "Capital account ITC adjustment (50% of allocated ITC)", "$", "={c}{s_flag}*0.5*te_pre_flip_alloc_pct*{c}{itc}")
    g.row("s_raw", "Allocated taxable income / (loss), unlimited", "$", "={c}{s_flag}*te_pre_flip_alloc_pct*{c}{ti}")
    g.row("s_cred", "Allocated credits", "$", "={c}{s_flag}*te_pre_flip_alloc_pct*{c}{cred}")
    g.row("s0", "Pass 0 stream: -tax x income + credits + cash (no capital-account limit)", "$",
          "=-tax_rate_pct*{c}{s_raw}+{c}{s_cred}+{c}{s_dist}", bold=True)
    for k in (1, 2):
        prev = "te_inv0" if k == 1 else "te_inv1"
        g.row(f"cb{k}", f"Pass {k}: chargeback of earlier reallocations", "$",
              f"=IF({{c}}{{s_raw}}>0,MIN({{c}}{{s_raw}},{{p}}[[TaxEquity.bal{k}]]),0)")
        g.row(f"inc{k}", f"Pass {k}: allocated income after DRO / minimum-gain floor", "$",
              f"={{c}}{{s_flag}}*MAX({{c}}{{s_raw}}-{{c}}{{cb{k}}},-({{p}}[[TaxEquity.ca{k}]]-{{c}}{{s_dist}}-{{c}}{{s_itc}}"
              f"+te_dro_pct*{prev}+{{c}}{{mg_room}}))")
        g.row(f"bal{k}", f"Pass {k}: reallocations not yet charged back", "$",
              f"={{p}}{{bal{k}}}-{{c}}{{cb{k}}}+({{c}}{{inc{k}}}-({{c}}{{s_raw}}-{{c}}{{cb{k}}}))", y0=0)
        g.row(f"ca{k}", f"Pass {k}: TE capital account (opening = pass {k - 1} investment)", "$",
              f"={{p}}{{ca{k}}}-{{c}}{{s_dist}}-{{c}}{{s_itc}}+{{c}}{{inc{k}}}", y0=f"={prev}")
        g.row(f"s{k}", f"Pass {k} stream", "$", f"=-tax_rate_pct*{{c}}{{inc{k}}}+{{c}}{{s_cred}}+{{c}}{{s_dist}}", bold=True)
    g.blank()

    g.section("Flip and allocations")
    g.row("pre", "Pre-flip flag", "1 = pre-flip",
          '=IF(te_flip_mode="Fixed year",IF({c}$3<=te_flip_eff,1,0),IF({p}{pre}=0,0,'
          'IF(AND({c}$3-1>=te_flip_eff,{p}[[TaxEquity.cumirr]]>=te_target_irr_pct-0.0001),0,1)))*{c}$5',
          FMT_INT, y0=1,
          note="Yield-based: flips after the first year (on or after the target year) in which the TE's "
               "cumulative IRR reaches the target (0.01% tolerance). Fixed: t <= flip year.")
    g.row("a_tax", "TE share of taxable income / loss and credits", "%",
          "=te_on*IF({c}{pre}=1,te_pre_flip_alloc_pct,IF(te_buyout,0,te_post_flip_pct))*{c}$5", FMT_PCT)
    g.row("a_cash", "TE share of cash available for distribution", "%",
          "=te_on*IF({c}{pre}=1,te_pre_flip_cash_pct,IF(te_buyout,0,te_post_flip_pct))*{c}$5", FMT_PCT)
    g.blank()

    g.section("TE capital account (704(b), book = tax)")
    g.row("dist", "Cash distributed to TE", "$", "={c}{a_cash}*{c}{cad}")
    g.row("itc_adj", "ITC adjustment (50% of allocated ITC)", "$", "=0.5*{c}{a_tax}*{c}{itc}")
    g.row("raw", "Allocated income / (loss) before limit", "$", "={c}{a_tax}*{c}{ti}")
    g.row("room", "Deficit allowed: DRO + TE share of minimum gain", "$", "=te_dro_amt+{c}{mg_room}")
    g.row("cb", "Chargeback: income allocated to sponsor first", "$",
          "=IF(AND(te_buyout,{c}{pre}=0),0,IF({c}{raw}>0,MIN({c}{raw},{p}[[TaxEquity.bal]]),0))")
    g.row("inc", "Allocated income / (loss) to TE (floored at -room; QIO)", "$",
          "=IF(AND(te_buyout,{c}{pre}=0),0,MAX({c}{raw}-{c}{cb},-({p}[[TaxEquity.ca]]-{c}{dist}-{c}{itc_adj}+{c}{room})))",
          bold=True, note="Zero after a buyout (the TE has exited).")
    g.row("realloc", "Reallocated to sponsor (losses beyond limit / QIO income)", "$", "={c}{inc}-({c}{raw}-{c}{cb})")
    g.row("bal", "Reallocations not yet charged back", "$", "={p}{bal}-{c}{cb}+{c}{realloc}", y0=0)
    g.row("ca", "TE capital account, closing", "$", "={p}{ca}-{c}{dist}-{c}{itc_adj}+{c}{inc}",
          y0="=te_investment", bold=True, total=True)
    g.row("dro_used", "DRO used = MAX(0, deficit - minimum-gain share)", "$", "=MAX(0,-{c}{ca}-{c}{mg_room})*{c}$5")
    g.row("dro_pre", "memo: DRO used, pre-flip years", "$", "={c}{dro_used}*{c}{pre}")
    g.row("def_pre", "memo: capital account deficit, pre-flip years", "$", "=MAX(0,-{c}{ca})*{c}{pre}")
    g.row("sp_ca", "Sponsor capital account, closing (memo)", "$",
          "={p}{sp_ca}-({c}{cad}-{c}{dist})-0.5*(1-{c}{a_tax})*{c}{itc}+({c}{ti}-{c}{inc})",
          y0="=sponsor_equity_pre_bl")
    g.blank()

    g.section("Optional sponsor buyout of the TE's post-flip interest")
    g.row("asif", "TE post-flip share of (credits - tax + CAD), as if not bought out", "$",
          "=te_on*te_post_flip_pct*(-{c}{tax_pre}+{c}{cred}+{c}{cad})")
    g.row("buy", "Buyout price paid to TE (first post-flip year)", "$",
          f"=IF(AND(te_buyout,te_on=1,{{p}}{{pre}}=1,{{c}}{{pre}}=0,{{c}}$5=1),"
          f"NPV(te_target_irr_pct,{{c}}{{asif}}:{LAST}{{asif}})*(1+te_target_irr_pct),0)")
    g.blank()

    g.section("Tax equity cash flow")
    g.row("b_tax", "Tax benefit / (cost) = -tax rate x allocated income", "$", "=-tax_rate_pct*{c}{inc}")
    g.row("b_cred", "Allocated credits", "$", "={c}{a_tax}*{c}{cred}")
    g.row("b_cash", "Cash distributions", "$", "={c}{dist}")
    g.row("b_buy", "Buyout proceeds", "$", "={c}{buy}")
    g.row("te_cf", "Tax equity cash flow", "$", "=SUM({c}{b_tax}:{c}{b_buy})",
          y0="=-te_investment", bold=True, total=True)
    C = _col(0)
    g.row("cumirr", "Cumulative TE IRR (through this year)", "%",
          f"=IFERROR(IRR(${C}${{te_cf}}:{{c}}{{te_cf}}),-1)", FMT_PCT2, y0=-1)
    g.blank()

    g.section("Sizing and returns")
    yr = lambda key: YR_RANGE.format(r=R[key])  # noqa: E731
    full = f"{C}{R['te_cf']}:{LAST}{R['te_cf']}"
    _kv_block(bk, ws, g, [
        ("cap_pct", "Cap: max % of project cost (uses before BL fee)", "=te_max_pct_of_cost*uses_pre_bl", FMT_USD, "te_cap_pct", False),
        ("cap_need", "Cap: remaining funding need (uses before BL fee - debt - ITC proceeds)",
         "=uses_pre_bl-term_debt-itc_proceeds", FMT_USD, "te_cap_need", False),
        ("npv0", "Pass 0: NPV of stream at target IRR (no capital-account limit)", f"=NPV(te_target_irr_pct,{yr('s0')})", FMT_USD, "te_npv0", False),
        ("inv0", "Pass 0 investment = MAX(0, MIN(NPV, caps))", "=te_on*MAX(0,MIN(te_npv0,te_cap_pct,te_cap_need))", FMT_USD, "te_inv0", False),
        ("npv1", "Pass 1: NPV with DRO / minimum-gain limits", f"=NPV(te_target_irr_pct,{yr('s1')})", FMT_USD, "te_npv1", False),
        ("inv1", "Pass 1 investment", "=te_on*MAX(0,MIN(te_npv1,te_cap_pct,te_cap_need))", FMT_USD, "te_inv1", False),
        ("npv", "Pass 2: NPV with DRO / minimum-gain limits", f"=NPV(te_target_irr_pct,{yr('s2')})", FMT_USD, "te_npv_target", False),
        ("inv2", "Pass 2 investment", "=te_on*MAX(0,MIN(te_npv_target,te_cap_pct,te_cap_need))", FMT_USD, "te_inv2", False),
        ("bind", "Binding constraint", '=IF(te_on=0,"n/a",IF(te_inv2<=0,"None",IF(te_npv_target<=MIN(te_cap_pct,te_cap_need),'
         '"Target-IRR NPV",IF(te_cap_pct<=te_cap_need,"Max % of project cost","Remaining funding need"))))',
         FMT_GEN, "te_binding", False),
        ("inv", "TAX EQUITY INVESTMENT AT COD (Aitken step on passes 0-2)",
         '=IF(te_on=0,0,IF(OR(te_binding<>"Target-IRR NPV",ABS(te_inv1-te_inv0)<=0.000001),te_inv2,'
         'IF(ABS(1-(te_inv2-te_inv1)/(te_inv1-te_inv0))<=1E-9,te_inv2,'
         'MAX(0,MIN(te_inv2,te_inv1+(te_inv2-te_inv1)/(1-(te_inv2-te_inv1)/(te_inv1-te_inv0)))))))',
         FMT_USD, "te_investment", True),
        ("dro_amt", "DRO limit = DRO % x investment", "=te_dro_pct*te_investment", FMT_USD, "te_dro_amt", False),
        ("flip_t", "Target flip year", "=te_flip_eff", FMT_INT, None, False),
        ("flip", "Actual flip year (last pre-flip year)",
         f'=IF(te_on=0,"n/a",IF(INDEX({yr("pre")},1,project_life_yrs)=1,"No flip",SUM({yr("pre")})))',
         FMT_INT, "te_flip_actual", True),
        ("flip_irr", "TE IRR at the flip",
         f'=IF(te_on=0,"n/a",IF(ISNUMBER(te_flip_actual),INDEX({yr("cumirr")},1,te_flip_actual),IFERROR(IRR({full}),"n/a")))',
         FMT_PCT2, "te_flip_irr", True),
        ("irr", "TE IRR over project life (incl. post-flip residual / buyout)",
         f'=IF(te_on=1,IFERROR(IRR({full}),"n/a"),"n/a")', FMT_PCT2, "te_irr", False),
        ("dro_peak", "Peak DRO used (pre-flip)", f"=MAX({yr('dro_pre')})", FMT_USD, "te_dro_peak", False),
        ("def_peak", "Peak capital account deficit (pre-flip)", f"=MAX({yr('def_pre')})", FMT_USD, "te_deficit_peak", False),
        ("realloc_t", "Pre-flip tax items reallocated to sponsor, total", f"=SUMPRODUCT({yr('realloc')},{yr('pre')})", FMT_USD, "te_loss_realloc", False),
        ("realloc_n", "Pre-flip years with reallocation", f'=COUNTIFS({yr("realloc")},">0.000001",{yr("pre")},1)', FMT_INT, "te_dro_years", False),
        ("buy_t", "Buyout price", f"=SUM({yr('buy')})", FMT_USD, "te_buyout_price", False),
    ])
    ws.freeze_panes = f"{_col(1)}{R['op'] + 1}"
    _annual_widths(ws, 62)
    bk.rows["TaxEquity"] = R


# --------------------------------------------------------------------------------------
# Summary
# --------------------------------------------------------------------------------------
F_STATIC = Font(name=FONT, size=10, italic=True, color="7F7F7F")


def _summary_sheet(bk: _Book, case: str, sens: dict | None) -> None:
    ws = bk.wb.create_sheet("Summary", 0)
    _title(ws, "=project_name", "Solar + storage project finance summary. All outputs are formulas "
           "(except the labelled static sensitivity table); change blue cells here or on Inputs.")
    ws["A1"].font = F_TITLE
    ws["A4"] = "Production case (drives energy everywhere)"
    ws["A4"].font = F_BOLD
    _put(ws, "B4", case, FMT_GEN, Font(name=FONT, size=11, bold=True, color="0000FF"), FILL_YELLOW)
    ws["B4"].alignment = Alignment(horizontal="center")
    bk.name("case_sel", ws, "B4")
    bk.validate_list(ws, "B4", "case_sel")
    ws["C4"] = "<- select P50 / P75 / P90 / P99. Debt is always sized on P50 and P99."
    ws["C4"].font = F_NOTE

    def block(r0: int, col: int, title, items: list, pct_col: bool = False) -> int:
        cl, cv, cp = (get_column_letter(col), get_column_letter(col + 1), get_column_letter(col + 2))
        _section_cols(ws, r0, col, col + (2 if pct_col else 1), title)
        if pct_col:
            ws[f"{cp}{r0}"] = "% of total"
            ws[f"{cp}{r0}"].font = F_SECTION
        r = r0 + 1
        for lbl, f, fmt in items:
            ws[f"{cl}{r}"] = lbl
            ws[f"{cl}{r}"].font = F_BOLD if lbl.startswith("Total") else F_CALC
            _put(ws, f"{cv}{r}", f, fmt, F_CALC if f.startswith("=IF") else F_LINK)
            ws[f"{cv}{r}"].alignment = Alignment(horizontal="right")
            if pct_col:
                _put(ws, f"{cp}{r}", f"=IF(total_uses=0,0,{cv}{r}/total_uses)", FMT_PCT)
            r += 1
        return r

    block(6, 1, "Project", [
        ("Location", "=location_text", FMT_GEN),
        ("Latitude", "=latitude", "0.0000"),
        ("Longitude", "=longitude", "0.0000"),
        ("Technology", "=technology", FMT_GEN),
        ("PV capacity (MWdc)", "=mwdc", FMT_NUM1),
        ("PV capacity (MWac)", "=mwac", FMT_NUM1),
        ("BESS power (MW)", "=IF(storage_enabled,bess_mw,0)", FMT_NUM1),
        ("BESS energy (MWh)", "=IF(storage_enabled,bess_mwh,0)", FMT_NUM1),
        ("Point of interconnection", "=poi_name", FMT_GEN),
        ("Gen-tie distance (mi)", "=gen_tie_mi", FMT_NUM1),
        ("COD year", "=cod_year", FMT_INT),
    ])
    block(19, 1, "Energy (year-1 net AC, MWh)", [
        ("P50", "=p50_mwh", FMT_NUM),
        ("P75", "=p75_mwh", FMT_NUM),
        ("P90", "=p90_mwh", FMT_NUM),
        ("P99 (1-yr)", "=p99_mwh", FMT_NUM),
        ("Selected case", "=energy_y1_sel", FMT_NUM),
    ])
    block(26, 1, '="Capital structure ("&currency&")"', [
        ("OpCo senior debt", "=term_debt", FMT_USD),
        ("HoldCo back-leverage", "=bl_amount", FMT_USD),
        ("Tax equity", "=te_investment", FMT_USD),
        ("Credit transfer proceeds", "=itc_proceeds", FMT_USD),
        ("Sponsor equity", "=sponsor_equity", FMT_USD),
        ("Total sources = total uses", "=total_uses", FMT_USD),
    ], pct_col=True)
    block(34, 1, '="Uses ("&currency&")"', [
        ("Capex", "=capex_total", FMT_USD),
        ("IDC (incl. bridge interest)", "=idc", FMT_USD),
        ("Construction loan fee", "=cons_fee", FMT_USD),
        ("Equity LC fee", "=lc_fee", FMT_USD),
        ("Term debt / conversion fee", "=debt_fee", FMT_USD),
        ("DSRA funding", "=dsra_amt", FMT_USD),
        ("O&M reserve funding", "=om_reserve_amt", FMT_USD),
        ("Back-leverage fee", "=bl_fee_amt", FMT_USD),
        ("Total uses", "=total_uses", FMT_USD),
    ], pct_col=True)
    block(45, 1, "Checks and warnings", [
        ("Sponsor equity % of total uses", "=IF(total_uses=0,0,sponsor_equity/total_uses)", FMT_PCT),
        ("Thin sponsor equity", '=IF(IF(total_uses=0,0,sponsor_equity/total_uses)<equity_warning_pct,'
         '"WARNING: below threshold - sponsor IRR not meaningful","OK")', FMT_GEN),
        ("Sponsor IRR (flag above 30%)", '=IF(ISNUMBER(equity_irr),IF(equity_irr>0.3,'
         '"WARNING: check capital structure","OK"),"WARNING: IRR undefined")', FMT_GEN),
        ("Tax equity sizing", '=IF(te_on=1,IF(te_binding="Target-IRR NPV","OK - at target IRR",'
         '"NOTE: limited by "&te_binding&"; TE IRR above target"),"n/a")', FMT_GEN),
        ("Tax equity flip", '=IF(te_on=1,IF(ISNUMBER(te_flip_actual),IF(te_flip_actual>te_flip_eff,'
         '"NOTE: flip delayed to year "&te_flip_actual,"OK - year "&te_flip_actual),"WARNING: no flip"),"n/a")', FMT_GEN),
        ("Tax equity capital account", '=IF(te_on=1,IF(te_loss_realloc>1,"NOTE: "&TEXT(te_loss_realloc,"#,##0")&'
         '" reallocated to sponsor (DRO binds)","OK - within DRO + minimum gain"),"n/a")', FMT_GEN),
        ("Min OpCo DSCR", '=IF(ISNUMBER(min_dscr),IF(min_dscr<1,"WARNING: below 1.00x","OK"),"n/a")', FMT_GEN),
        ("Distribution lock-up", '=IF(lockup_years>0,"NOTE: "&lockup_years&" year(s) below lock-up DSCR","OK")', FMT_GEN),
    ])

    block(6, 5, "Returns", [
        ("Sponsor equity IRR (after back-leverage)", "=equity_irr", FMT_PCT2),
        ("Sponsor equity IRR without back-leverage", "=equity_irr_pre_bl", FMT_PCT2),
        ("Back-leverage IRR effect", "=bl_irr_effect", FMT_PCT2),
        ("Sponsor equity NPV @ discount rate", "=equity_npv", FMT_USD),
        ("Project IRR (pre-tax, unlevered)", "=project_irr_pre_tax", FMT_PCT2),
        ("Project IRR (after tax, unlevered, incl. credits)", "=project_irr_after_tax", FMT_PCT2),
        ("Tax equity IRR at flip / over life", '=IF(te_on=1,TEXT(te_flip_irr,"0.00%")&" / "&IF(ISNUMBER(te_irr),TEXT(te_irr,"0.00%"),"n/a"),"n/a")', FMT_GEN),
        ("LCOE, simple (per MWh)", "=lcoe_mwh", FMT_USD2),
    ])
    block(16, 5, "Valuation (contracted vs merchant)", [
        ("NPV contracted CFADS @ contracted rate", "=npv_contracted", FMT_USD),
        ("NPV merchant CFADS @ merchant rate", "=npv_merchant", FMT_USD),
        ("Project value (unlevered pre-tax, at COD)", "=project_value", FMT_USD),
        ("Implied blended discount rate", "=blended_discount_rate", FMT_PCT2),
        ("Terminal value less decommissioning", "=terminal_total", FMT_USD),
    ])
    block(23, 5, "Debt metrics", [
        ("Debt structure", "=debt_structure", FMT_GEN),
        ("OpCo senior debt", "=term_debt", FMT_USD),
        ("OpCo binding constraint", "=debt_binding", FMT_GEN),
        ("OpCo tenor used (years)", "=IF(opco_on=1,tenor_eff,0)", FMT_INT),
        ("Min / avg DSCR - selected case", '=IF(ISNUMBER(min_dscr),TEXT(min_dscr,"0.00")&"x / "&TEXT(avg_dscr,"0.00")&"x","n/a")', FMT_GEN),
        ("Min / avg DSCR - P50", '=IF(ISNUMBER(min_dscr_p50),TEXT(min_dscr_p50,"0.00")&"x / "&TEXT(avg_dscr_p50,"0.00")&"x","n/a")', FMT_GEN),
        ("Min DSCR - P90", "=min_dscr_p90", FMT_X),
        ("Min / avg DSCR - P99", '=IF(ISNUMBER(min_dscr_p99),TEXT(min_dscr_p99,"0.00")&"x / "&TEXT(avg_dscr_p99,"0.00")&"x","n/a")', FMT_GEN),
        ("LLCR (OpCo)", "=llcr", FMT_X),
        ("PLCR (OpCo)", "=plcr", FMT_X),
        ("Gearing - OpCo debt / total uses", "=IF(total_uses=0,0,term_debt/total_uses)", FMT_PCT),
        ("Gearing - all debt / total uses", "=IF(total_uses=0,0,(term_debt+bl_amount)/total_uses)", FMT_PCT),
        ("HoldCo back-leverage", "=bl_amount", FMT_USD),
        ("HoldCo binding constraint", "=bl_binding", FMT_GEN),
        ("Min / avg HoldCo DSCR", '=IF(ISNUMBER(bl_min_dscr),TEXT(bl_min_dscr,"0.00")&"x / "&TEXT(bl_avg_dscr,"0.00")&"x","n/a")', FMT_GEN),
        ("HoldCo LLCR", "=bl_llcr", FMT_X),
        ("Lock-up years", "=lockup_years", FMT_INT),
        ("Cash sweep, total", "=sweep_total", FMT_USD),
        ("DSRA at COD", "=dsra_amt", FMT_USD),
        ("Construction loan balance at COD", "=cons_loan_cod", FMT_USD),
    ])
    block(45, 5, "Year 1, incentives, tax and construction", [
        ("Year-1 revenue", "=year1_revenue", FMT_USD),
        ("Year-1 EBITDA", "=year1_ebitda", FMT_USD),
        ("Capex (per Wdc)", "=IF(mwdc=0,0,capex_total/(mwdc*1000000))", FMT_USD2),
        ("Incentive regime / credit type", '=IF(ira_on=1,"US IRA","None")&" / "&credit_type', FMT_GEN),
        ("Tax-credit structure", "=tax_structure", FMT_GEN),
        ("ITC amount", "=itc_amount", FMT_USD),
        ("PTC generated, total nominal", "=ptc_total", FMT_USD),
        ("Tax equity investment / constraint", '=IF(te_on=1,TEXT(te_investment,"#,##0")&" / "&te_binding,"n/a")', FMT_GEN),
        ("Tax equity flip year (target / actual)", '=IF(te_on=1,te_flip_eff&" / "&te_flip_actual,"n/a")', FMT_GEN),
        ("Depreciation method", "=depreciation_method", FMT_GEN),
        ("Construction take-out / equity funding", '=construction_takeout&" / "&equity_funding', FMT_GEN),
        ("Bridge interest (in IDC)", "=bridge_interest", FMT_USD),
    ])

    r0 = 58
    _section_cols(ws, r0, 1, 6, "Sponsor equity IRR sensitivity - STATIC values from the Python "
                  "model at build time (regenerate from the app)")
    if sens:
        ws.cell(row=r0 + 1, column=1, value="PPA price change (rows) x capex change (columns)").font = F_NOTE
        for j, dc in enumerate(sens["capex_steps"]):
            c = ws.cell(row=r0 + 1, column=2 + j, value=f"Capex {dc:+.0%}")
            c.font = F_HDR
            c.fill = FILL_HDR
            c.alignment = Alignment(horizontal="center")
        for i, dp in enumerate(sens["ppa_steps"]):
            rr = r0 + 2 + i
            ws.cell(row=rr, column=1, value=f"PPA price {dp:+.0%}").font = F_HDR
            for j, v in enumerate(sens["irr"][i]):
                c = ws.cell(row=rr, column=2 + j, value=v if v is not None else "n/a")
                c.font = F_STATIC
                c.number_format = FMT_PCT2
                c.alignment = Alignment(horizontal="right")
        rr = r0 + 2 + len(sens["ppa_steps"])
        ws.cell(row=rr, column=1, value=f"Static values for the {case} case; the centre cell equals the "
                "live sponsor IRR only until an input is changed. Live value:").font = F_NOTE
        _put(ws, f"E{rr}", "=equity_irr", FMT_PCT2, F_LINK)
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 22
    ws.column_dimensions["C"].width = 11
    ws.column_dimensions["D"].width = 11
    ws.column_dimensions["E"].width = 46
    ws.column_dimensions["F"].width = 30
    ws.freeze_panes = "A5"


def _section_cols(ws, row, c1, c2, text):
    for c in range(c1, c2 + 1):
        ws.cell(row=row, column=c).fill = FILL_SECTION
    ws.cell(row=row, column=c1, value=text).font = F_SECTION


def _assumptions_sheet(bk: _Book, project: dict) -> None:
    ws = bk.sheet("Assumptions")
    _title(ws, "Assumptions, data sources and model simplifications",
           f"Workbook generated {_dt.date.today().isoformat()} by solar-site-planner")
    r = 4
    _section(ws, r, "Assumption notes (from the site planner)", 2); r += 1
    for i, note in enumerate(project.get("assumptions") or [], start=1):
        ws.cell(row=r, column=1, value=i).font = F_CALC
        c = ws.cell(row=r, column=2, value=note)
        c.font = F_CALC
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    r += 1
    _section(ws, r, "Data sources", 2); r += 1
    prod = project.get("production") or {}
    ic = project.get("interconnection") or {}
    for lbl, val in [
        ("Energy production", prod.get("source")),
        ("Interconnection", f"{ic.get('name', '')} ({ic.get('kind', '')}, {ic.get('voltage_kv', '')} kV) - {ic.get('source', '')}"),
        ("Interconnection queue context", ic.get("queue_context")),
        ("Terrain / slope", "AWS Terrain Tiles (Terrarium; USGS 3DEP/NED in the US)"),
        ("Finance inputs", "Placeholder market estimates unless replaced (see Inputs status column)"),
    ]:
        ws.cell(row=r, column=1, value=lbl).font = F_BOLD
        c = ws.cell(row=r, column=2, value=str(val) if val is not None else "n/a")
        c.font = F_CALC
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    r += 1
    _section(ws, r, "Model conventions and simplifications", 2); r += 1
    for lbl, note in MODEL_NOTES:
        ws.cell(row=r, column=1, value=lbl).font = F_BOLD
        c = ws.cell(row=r, column=2, value=note)
        c.font = F_CALC
        c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 130


MODEL_NOTES = [
    ("Timing", "Annual model; time 0 = COD. Sponsor equity, tax equity, back-leverage and transfer "
     "proceeds are single amounts at COD; construction-period equity draws are not discounted "
     "separately (equity timing affects IDC and fees only)."),
    ("Construction", "S-curve draws. Equity funding: pro-rata, equity first (equity commitment = "
     "(1 - loan share) x capex drawn first), or back-ended (loan funds 100%, equity at COD, LC fee "
     "on committed equity over the construction months). Monthly interest on prior-month balances "
     "is capitalized. No circular references."),
    ("ITC bridge", "Bridge size = ITC amount x ITC transfer price (Transfer or tax equity; none for "
     "Self-use). It funds the equity share of draws first; interest is capitalized into IDC and the "
     "balance is repaid at COD from ITC proceeds / TE funding. Not used with back-ended equity."),
    ("Take-out", "Refinanced at COD: term debt replaces the construction loan. Term conversion: "
     "term loan = MIN(sized debt, construction loan balance at COD); the conversion fee replaces "
     "the term debt fee; any shortfall is funded by ITC proceeds, TE and sponsor equity."),
    ("OpCo sizing", "Sculpted over the tenor on lender CFADS. P50: DS = CFADS x [(1 - m)/DSCR "
     "contracted + m/DSCR merchant], m = merchant revenue share (PV energy outside the PPA, RECs and "
     "BESS arbitrage; opex allocated pro rata to revenue). P99: single DSCR. Lender cases apply the "
     "merchant revenue haircut. Debt = MIN(P50, P99, max gearing x cost before fees/reserves, "
     "funding need, construction loan balance if converting)."),
    ("Debt structure", "Project-level: senior debt at OpCo, ahead of tax equity cash. HoldCo "
     "back-leverage: sized on sponsor distributions = (lender CFADS - OpCo DS) x (1 - TE cash share); "
     "structurally subordinated to TE (assumes a TE forbearance), DSCR on sponsor cash only; "
     "interest is deductible to the sponsor. Back-leverage cap = MIN(P50, P99, max % of cost "
     "before fees/reserves, funding need net of its own fee) so sponsor equity >= 0."),
    ("Reserves", "DSRA = months x year-1 OpCo DS (OpCo debt only; no HoldCo DSRA), O&M reserve = "
     "months x year-1 opex; both funded at COD as uses, earn interest (taxable, into the "
     "distribution waterfall) and are released at OpCo maturity / end of life. Debt sizing excludes "
     "reserve flows."),
    ("Cash sweep / lock-up", "Sweep = % of (CFADS - interest - scheduled principal) in years outside "
     "the PPA, prepaying OpCo debt (sizing ignores the sweep). Lock-up years are counted against the "
     "lock-up DSCR; cash is not trapped in v1."),
    ("Tax equity", "Partnership flip: TE receives its share of taxable income/loss x tax rate, credits "
     "(ITC year 1, PTC annually) and cash available after OpCo DS. Investment = MAX(0, MIN(NPV at "
     "target IRR of the pre-flip stream through the target flip year, max % of uses before BL fee, "
     "remaining funding need)), re-sized twice with capital-account limits plus an Aitken step. "
     "Yield-based flip (or fixed year). 704(b) capital accounts with book = tax; ITC reduces the "
     "account by 50%; deficits allowed up to DRO + TE share of minimum gain from OpCo debt; excess "
     "losses go to the sponsor, QIO income to the TE, both charged back first from later income. "
     "Optional buyout at NPV of the TE's post-flip share. Terminal value goes 100% to the sponsor."),
    ("Taxes", "Losses usable (negative tax = benefit). Depreciable basis = capex ex land + IDC + "
     "construction and LC fees - 50% of ITC. Debt fees, reserves and terminal value are not taxed / "
     "amortized. 'None' regime = no ITC/PTC."),
    ("Credits", "ITC = (base + 10 pts per adder) x eligible % x basis; with PV PTC only the "
     "BESS-allocated capex is ITC basis. PTC = PV energy x rate x escalator x (1 + 10% per adder) "
     "for the PTC term. Transfer: ITC sold at COD, PTC sold annually (cash to sponsor)."),
    ("Valuation", "Unlevered pre-tax CFADS split into contracted (1 - m) and merchant (m, plus "
     "terminal value) streams, discounted at their own rates; the implied blended rate is the IRR "
     "of the total stream against that value."),
    ("Terminal value", "Multiple x final-year EBITDA less decommissioning net of salvage, in the "
     "final year; untaxed."),
    ("Sensitivity", "The Summary sensitivity grid is static (computed by the Python model when the "
     "workbook was built); every other output is a live formula."),
    ("Other", "No working capital, no MRA, no REC escalation, no inflation on terminal value. "
     f"Workbook carries {N_YRS} operating years and {N_MONTHS} construction months. Currency is a "
     "label only."),
]


# --------------------------------------------------------------------------------------
# Public API
# --------------------------------------------------------------------------------------

# --------------------------------------------------------------------------------------
# Dashboard: KPI band, banking-style annual summary and native Excel charts (all live)
# --------------------------------------------------------------------------------------
D_NAVY, D_AMBER, D_TEAL, D_SKY, D_SLATE, D_GRID = "0B1F3A", "F2A51A", "149E8E", "6FA8DC", "5B677A", "DDE2EA"


def _dashboard_sheet(bk: _Book, fi: dict) -> None:
    from openpyxl.chart import AreaChart, BarChart, LineChart, Reference
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties

    ws = bk.wb.create_sheet("Dashboard", 1)
    life = int(fi["project_life_yrs"])
    cf, dr = bk.rows["CashFlow"], bk.rows["Debt"]
    navy = PatternFill("solid", fgColor=D_NAVY)
    light = PatternFill("solid", fgColor="F3F5F8")
    hair = Border(bottom=Side(style="hair", color="BFC6D1"))
    top = Border(top=Side(style="thin", color=D_NAVY))
    f_lbl = Font(name=FONT, size=8, bold=True, color=D_SLATE)
    f_val = Font(name=FONT, size=16, bold=True, color=D_NAVY)
    f_val_w = Font(name=FONT, size=16, bold=True, color="FFFFFF")
    f_lbl_w = Font(name=FONT, size=8, bold=True, color=D_AMBER)
    ws["A1"] = "=project_name&\" - dashboard\""
    ws["A1"].font = Font(name=FONT, size=16, bold=True, color=D_NAVY)
    ws["A2"] = ("All figures are live formulas linked to CashFlow / Debt / Summary; charts update when "
                "inputs change. Annual summary in thousands.")
    ws["A2"].font = F_NOTE
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 9

    # ---- KPI band (row 4 labels, row 5 values, row 6 notes), two columns per tile
    tiles = [("SPONSOR EQUITY IRR", "=equity_irr", FMT_PCT, "after tax, levered"),
             ("PROJECT IRR", "=project_irr_after_tax", FMT_PCT, "after tax, unlevered"),
             ("EQUITY NPV", "=equity_npv/1000000", '"$"#,##0.0"M"', "at discount rate"),
             ("MIN DSCR", "=min_dscr", FMT_X, "selected case"),
             ("TERM DEBT", "=term_debt/1000000", '"$"#,##0.0"M"', "OpCo senior"),
             ("TOTAL CAPEX", "=capex_total/1000000", '"$"#,##0.0"M"', "before financing costs"),
             ("LCOE", "=lcoe_mwh", '"$"#,##0.0', "per MWh, simple"),
             ("YEAR-1 EBITDA", "=year1_ebitda/1000000", '"$"#,##0.0"M"', "selected case")]
    for i, (lbl, f, fmt, note) in enumerate(tiles):
        c1 = 3 + i * 2
        a, b = get_column_letter(c1), get_column_letter(c1 + 1)
        for r in (4, 5, 6):
            ws.merge_cells(f"{a}{r}:{b}{r}")
            for col in (a, b):
                ws[f"{col}{r}"].fill = navy if i == 0 else light
        ws[f"{a}4"] = lbl
        ws[f"{a}4"].font = f_lbl_w if i == 0 else f_lbl
        _put(ws, f"{a}5", f, fmt, f_val_w if i == 0 else f_val, navy if i == 0 else light)
        ws[f"{a}6"] = note
        ws[f"{a}6"].font = Font(name=FONT, size=8, italic=True, color="DDE2EA" if i == 0 else D_SLATE)
        for r in (4, 5, 6):
            ws[f"{a}{r}"].alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[5].height = 26

    # ---- annual summary (years 1-10 then every 5th year up to life), thousands
    yrs = [t for t in range(1, min(life, 10) + 1)] + [t for t in range(15, life + 1, 5)]
    r0 = 8
    ws.cell(row=r0, column=1, value="Annual summary (selected case)").font = Font(name=FONT, size=11, bold=True,
                                                                                 color=D_NAVY)
    for j in range(1, 3 + len(yrs)):
        ws.cell(row=r0, column=j).border = Border(bottom=Side(style="medium", color=D_NAVY))
    hdr = r0 + 1
    ws.cell(row=hdr, column=1, value="Thousands unless noted")
    ws.cell(row=hdr + 1, column=1, value="Calendar year")
    for j, t in enumerate(yrs):
        col = 3 + j
        ws.column_dimensions[get_column_letter(col)].width = 9.5
        _put(ws, f"{get_column_letter(col)}{hdr}", f'="Yr "&CashFlow!{_col(t)}3', FMT_GEN,
             Font(name=FONT, size=9, bold=True, color="FFFFFF"), navy)
        _put(ws, f"{get_column_letter(col)}{hdr + 1}", f"=CashFlow!{_col(t)}4", FMT_INT,
             Font(name=FONT, size=9, italic=True, color=D_SLATE))
        ws[f"{get_column_letter(col)}{hdr}"].alignment = Alignment(horizontal="right")
    for col in (1, 2):
        ws.cell(row=hdr, column=col).fill = navy
        ws.cell(row=hdr, column=col).font = Font(name=FONT, size=9, bold=True, color="FFFFFF")
    lines = [("Net energy (GWh)", "energy", 1000, FMT_NUM1, False),
             ("Realized PV price ($/MWh)", "pv_px", None, FMT_USD2, False),
             ("PV energy + REC revenue", ("pv_rev", "rec_rev"), 1, FMT_USD, False),
             ("BESS revenue", ("b_toll", "b_arb"), 1, FMT_USD, False),
             ("Total revenue", "rev", 1, FMT_USD, True),
             ("Operating expenses", "opex", -1, FMT_USD, False),
             ("EBITDA (= CFADS)", "ebitda", 1, FMT_USD, True),
             ("EBITDA margin", "margin", None, FMT_PCT, False),
             ("Interest", "int", -1, FMT_USD, False),
             ("Principal (incl. sweep)", ("prin", "sweep"), -1, FMT_USD, False),
             ("DSCR", "dscr", None, FMT_X, False),
             ("Sponsor tax (paid) / benefit", "tax", -1, FMT_USD, False),
             ("Sponsor equity cash flow", "eq", 1, FMT_USD, True)]
    r = hdr + 2
    for lbl, key, k, fmt, bold in lines:
        ws.cell(row=r, column=1, value=lbl).font = Font(name=FONT, size=9, bold=bold, color=D_NAVY if bold else "1A2233")
        for j, t in enumerate(yrs):
            c = _col(t)
            if key == "margin":
                f = f"=IF(CashFlow!{c}{cf['rev']}=0,0,CashFlow!{c}{cf['ebitda']}/CashFlow!{c}{cf['rev']})"
            elif key == "dscr":
                f = f'=IF(ISNUMBER(CashFlow!{c}{cf["dscr"]}),CashFlow!{c}{cf["dscr"]},"-")'
            elif key == "pv_px":
                f = f"=CashFlow!{c}{cf['pv_px']}"
            else:
                keys = key if isinstance(key, tuple) else (key,)
                ssum = "+".join(f"CashFlow!{c}{cf[kk]}" for kk in keys)
                f = f"=({ssum})/{1000 if k in (1, -1) else k}" + ("*-1" if k == -1 else "")
            _put(ws, f"{get_column_letter(3 + j)}{r}", f, fmt if key not in ("energy",) else FMT_NUM1,
                 Font(name=FONT, size=9, bold=bold, color="1A2233"))
        for j in range(1, 3 + len(yrs)):
            ws.cell(row=r, column=j).border = top if bold else hair
            if bold:
                ws.cell(row=r, column=j).fill = light
        r += 1
    ws.freeze_panes = "C4"

    # ---- charts
    last = _col(life)
    cats = Reference(bk.wb["CashFlow"], range_string=f"CashFlow!$D$3:${last}$3")

    def ref(sheet, row):
        return Reference(bk.wb[sheet], range_string=f"{sheet}!$D${row}:${last}${row}")

    def style(ch, title, ytitle, h=7.2, w=15.5):
        ch.title = title
        ch.y_axis.title = ytitle
        ch.height, ch.width = h, w
        ch.legend.position = "b"
        ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=D_GRID))
        ch.y_axis.delete = False
        ch.x_axis.delete = False
        ch.x_axis.tickLblSkip = 2
        if ytitle == "$":
            ch.y_axis.title = "$M"
            ch.y_axis.number_format = '#,##0,,'
        elif ytitle == "x":
            ch.y_axis.number_format = '0.00"x"'
        return ch

    def color(series, hexc, line=False):
        if line:
            series.graphicalProperties.line.solidFill = hexc
            series.graphicalProperties.line.width = 22000
            series.smooth = False
        else:
            series.graphicalProperties.solidFill = hexc
            series.graphicalProperties.line.solidFill = hexc

    anchor_r = r + 2
    # 1 revenue build
    c1 = BarChart()
    c1.type, c1.grouping, c1.overlap, c1.gapWidth = "col", "stacked", 100, 40
    for key, name, col in (("pv_rev", "PV energy", D_NAVY), ("rec_rev", "RECs", D_SKY),
                           ("b_toll", "BESS toll", D_TEAL), ("b_arb", "BESS arbitrage", D_AMBER)):
        c1.add_data(ref("CashFlow", cf[key]), from_rows=True, titles_from_data=False)
        c1.series[-1].tx = None
        from openpyxl.chart.series import SeriesLabel
        c1.series[-1].tx = SeriesLabel(v=name)
        color(c1.series[-1], col)
    c1.set_categories(cats)
    ws.add_chart(style(c1, "Revenue build", "$"), f"A{anchor_r}")
    # 2 CFADS vs debt service (bar + line)
    c2 = BarChart()
    c2.type, c2.gapWidth = "col", 40
    c2.add_data(ref("CashFlow", cf["ebitda"]), from_rows=True)
    from openpyxl.chart.series import SeriesLabel
    c2.series[0].tx = SeriesLabel(v="CFADS")
    color(c2.series[0], D_SKY)
    l2 = LineChart()
    l2.add_data(ref("CashFlow", cf["ds"]), from_rows=True)
    l2.series[0].tx = SeriesLabel(v="Debt service")
    color(l2.series[0], D_NAVY, line=True)
    c2.set_categories(cats)
    c2 += l2
    ws.add_chart(style(c2, "CFADS vs. debt service", "$"), f"H{anchor_r}")
    # 3 DSCR by case (Debt sheet rows)
    c3 = LineChart()
    tl = _col(max(1, min(life, int(fi.get("debt_tenor_yrs") or life))))
    c3.add_data(Reference(bk.wb["Debt"], range_string=f"Debt!$D${dr['dscr']}:${tl}${dr['dscr']}"), from_rows=True)
    c3.series[-1].tx = SeriesLabel(v="DSCR (selected case, within tenor)")
    color(c3.series[-1], D_AMBER, line=True)
    c3.set_categories(Reference(bk.wb["CashFlow"], range_string=f"CashFlow!$D$3:${tl}$3"))
    ws.add_chart(style(c3, "DSCR", "x"), f"A{anchor_r + 16}")
    # 4 debt balance
    c4 = AreaChart()
    c4.add_data(ref("Debt", dr["close"]), from_rows=True)
    c4.series[0].tx = SeriesLabel(v="OpCo debt closing balance")
    color(c4.series[0], "1E3A5F")
    c4.set_categories(cats)
    ws.add_chart(style(c4, "Debt balance", "$"), f"H{anchor_r + 16}")
    # 5 sponsor equity cash flow
    c5 = BarChart()
    c5.type, c5.gapWidth = "col", 40
    c5.add_data(ref("CashFlow", cf["eq"]), from_rows=True)
    c5.series[0].tx = SeriesLabel(v="Sponsor equity cash flow")
    color(c5.series[0], D_AMBER)
    c5.set_categories(cats)
    ws.add_chart(style(c5, "Sponsor equity cash flow", "$"), f"A{anchor_r + 32}")
    # 6 opex build
    c6 = BarChart()
    c6.type, c6.grouping, c6.overlap, c6.gapWidth = "col", "stacked", 100, 40
    for key, name, col in (("pv_om", "PV O&M", D_NAVY), ("b_om", "BESS O&M", D_TEAL), ("b_aug", "Augmentation", D_SKY),
                           ("lease", "Land lease", D_AMBER), ("ptax", "Property tax", D_SLATE)):
        c6.add_data(ref("CashFlow", cf[key]), from_rows=True)
        c6.series[-1].tx = SeriesLabel(v=name)
        color(c6.series[-1], col)
    c6.set_categories(cats)
    ws.add_chart(style(c6, "Operating cost build", "$"), f"H{anchor_r + 32}")
    ws.sheet_view.zoomScale = 90
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def build_workbook(project: dict, path: str, case: str = "P50") -> str:
    """Write the live-formula project-finance workbook to ``path`` and return the path.

    The file has no cached values until opened in Excel (or recalculated by LibreOffice);
    Excel computes everything on open.
    """
    case = case.upper()
    if case not in CASES:
        raise ValueError(f"case must be one of {CASES}")
    fi = finance_inputs(project)
    raw = project.get("finance_inputs") or {}
    fi["tax_structure"] = tax_structure(project)   # resolves the legacy itc_monetization key
    fi["dscr_target_p50"] = raw.get("dscr_contracted", fi["dscr_target_p50"])
    if not 1 <= int(fi["project_life_yrs"]) <= N_YRS:
        raise ValueError(f"project_life_yrs must be 1..{N_YRS} for the workbook")
    if not 1 <= int(fi["construction_months"]) <= N_MONTHS:
        raise ValueError(f"construction_months must be 1..{N_MONTHS} for the workbook")
    try:
        sens = sensitivity_table(project, case)
    except Exception:  # pragma: no cover - never block the export on the static table
        sens = None

    bk = _Book()
    _inputs_sheet(bk, project, fi)
    _capex_sheet(bk)
    _construction_sheet(bk)
    _debt_sheet(bk)
    _backleverage_sheet(bk)
    _cashflow_sheet(bk, fi)
    _tax_equity_sheet(bk)
    _summary_sheet(bk, case, sens)
    _dashboard_sheet(bk, fi)
    _assumptions_sheet(bk, project)
    _resolve_tokens(bk)

    order = ["Summary", "Dashboard", "Inputs", "Capex", "Construction", "CashFlow", "Debt", "BackLeverage",
             "TaxEquity", "Assumptions"]
    bk.wb._sheets = [bk.wb[n] for n in order]
    bk.wb.active = 0
    for ws in bk.wb.worksheets:
        ws.sheet_view.showGridLines = False
    bk.wb.calculation.fullCalcOnLoad = True

    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    bk.wb.save(path)
    return path
