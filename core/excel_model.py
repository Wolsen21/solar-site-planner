"""Live-formula Excel project-finance model.

``build_workbook(project, path, case)`` writes an .xlsx whose every output is an Excel
formula driven by the blue input cells on the "Inputs" sheet (and the case selector on
"Summary"). It mirrors ``core.finance.run_finance`` line for line -- see that module's
docstring for the methodology. Nothing in a formula cell is a hard-coded result.

Sheets
------
Summary       project description, case selector, sources & uses, returns, DSCRs
Inputs        every input (blue), units, range name, status (PLACEHOLDER flagged), notes
Capex         capex build-up, financing costs, ITC, tax basis, sources & uses
Construction  monthly S-curve draws, construction loan, capitalized interest (IDC)
Debt          CFADS under P50 / P99, sculpted target debt service, NPV sizing, MIN logic,
              amortization schedule, DSCR
CashFlow      annual operating model (50 columns; years beyond project life are zero),
              tax, equity and unlevered cash flows, IRR / NPV / LCOE
Assumptions   assumption notes and data sources from the project dict

Colour convention: blue font = hard-coded input; black = formula; green = link to
another sheet; yellow fill = placeholder assumption the user should replace.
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
                              TRACKER, finance_inputs, tax_structure)
except ImportError:  # pragma: no cover
    from finance import (CASES, MACRS_5YR, MAX_CONSTRUCTION_MONTHS,  # type: ignore
                         MAX_LIFE_YRS, TRACKER, finance_inputs, tax_structure)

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
#   status: PLACEHOLDER (yellow) | Site analysis | Policy / tax | Model setting | Financing
# --------------------------------------------------------------------------------------
FIN_SECTIONS = [
    ("Timing", [
        ("cod_year", "COD / first full operating year", "year", "int", "Model setting", "Operating year 1"),
        ("construction_months", "Construction period", "months", "int", "PLACEHOLDER", f"Max {N_MONTHS}"),
        ("project_life_yrs", "Project useful life", "years", "int", "Model setting", f"Max {N_YRS}; no terminal value / decommissioning"),
    ]),
    ("Capex", [
        ("pv_capex_per_wdc", "PV EPC (modules, racking, BOS, labor)", "$/Wdc", "usd2", "PLACEHOLDER", "All-in EPC, late-2026 US utility-scale estimate"),
        ("tracker_adder_per_wdc", "Single-axis tracker adder", "$/Wdc", "usd2", "PLACEHOLDER", "Applied only if Technology = Single-axis tracker"),
        ("bess_capex_per_kwh", "BESS installed cost", "$/kWh", "usd2", "PLACEHOLDER", "AC block, PCS, EPC"),
        ("interconnection_fixed", "Interconnection: substation / network upgrades", "$", "usd", "PLACEHOLDER", "Depends on utility study; highly uncertain"),
        ("gen_tie_per_mile", "Gen-tie line cost", "$/mile", "usd", "PLACEHOLDER", "x distance to POI"),
        ("dev_cost_pct", "Development, legal, permitting", "% hard cost", "pct", "PLACEHOLDER", ""),
        ("contingency_pct", "Contingency", "% hard cost", "pct", "PLACEHOLDER", ""),
        ("land_purchase", "Land purchase (0 = lease)", "$", "usd", "PLACEHOLDER", ">0 switches the land lease off; land is not ITC-eligible or depreciable"),
    ]),
    ("Opex (year-1 $, escalated)", [
        ("pv_opex_per_kwdc_yr", "PV O&M + asset mgmt + insurance", "$/kWdc-yr", "usd2", "PLACEHOLDER", ""),
        ("bess_opex_per_kwh_yr", "BESS O&M", "$/kWh-yr", "usd2", "PLACEHOLDER", ""),
        ("bess_augmentation_per_kwh_yr", "BESS augmentation reserve", "$/kWh-yr", "usd2", "PLACEHOLDER", "Covers capacity fade; BESS revenue not degraded"),
        ("land_lease_per_acre_yr", "Land lease", "$/acre-yr", "usd2", "PLACEHOLDER", "On gross acres"),
        ("property_tax_pct_capex", "Property tax", "% of capex / yr", "pct", "PLACEHOLDER", "Simple proxy; escalates with opex"),
        ("opex_escalator_pct", "Opex escalator", "% / yr", "pct", "PLACEHOLDER", ""),
        ("degradation_pct", "PV degradation", "% / yr", "pct", "PLACEHOLDER", ""),
    ]),
    ("Revenue: PV energy", [
        ("revenue_mode", "Revenue mode", "list", "text", "Model setting", "PPA then merchant | Merchant only"),
        ("ppa_price_mwh", "PPA price (year 1)", "$/MWh", "usd2", "PLACEHOLDER", "Bundled energy + RECs"),
        ("ppa_escalator_pct", "PPA escalator", "% / yr", "pct", "PLACEHOLDER", ""),
        ("ppa_term_yrs", "PPA term", "years", "int", "PLACEHOLDER", ""),
        ("merchant_price_mwh", "Merchant capture price (year 1 $)", "$/MWh", "usd2", "PLACEHOLDER", "Override any year on CashFlow 'Merchant curve override' row"),
        ("merchant_escalator_pct", "Merchant price escalator", "% / yr", "pct", "PLACEHOLDER", ""),
        ("rec_price_mwh", "REC price (merchant years only)", "$/MWh", "usd2", "PLACEHOLDER", "Not escalated; zero during PPA (bundled)"),
    ]),
    ("Revenue: BESS", [
        ("bess_revenue_mode", "BESS revenue mode", "list", "text", "Model setting", "Tolling / capacity | Merchant arbitrage"),
        ("bess_toll_per_kw_month", "Toll / RA price (year 1)", "$/kW-month", "usd2", "PLACEHOLDER", "x BESS MW x 1000 x 12"),
        ("bess_toll_term_yrs", "Toll term", "years", "int", "PLACEHOLDER", "Merchant arbitrage thereafter"),
        ("bess_merchant_spread_mwh", "Arbitrage spread (year 1)", "$/MWh", "usd2", "PLACEHOLDER", "Average daily buy/sell spread"),
        ("bess_cycles_per_yr", "Cycles per year", "cycles", "int", "PLACEHOLDER", ""),
        ("bess_rte_pct", "Round-trip efficiency", "%", "pct", "PLACEHOLDER", ""),
        ("bess_revenue_escalator_pct", "BESS revenue escalator", "% / yr", "pct", "PLACEHOLDER", "Applies to toll and arbitrage from year 1"),
    ]),
    ("Incentives (US IRA)", [
        ("incentive_regime", "Incentive regime", "list", "text", "Policy / tax", "US IRA | None (no ITC/PTC, e.g. non-US; depreciation still applies)"),
        ("pv_credit_type", "PV credit type", "list", "text", "Policy / tax", "ITC | PTC. BESS always takes the ITC under US IRA"),
        ("itc_pct", "ITC base rate", "%", "pct", "Policy / tax", "Confirm eligibility / begin-construction rules"),
        ("itc_energy_community", "Energy community adder", "TRUE/FALSE", "bool", "Policy / tax", "ITC +10 pts; PTC x (1 + 10%)"),
        ("itc_domestic_content", "Domestic content adder", "TRUE/FALSE", "bool", "Policy / tax", "ITC +10 pts; PTC x (1 + 10%)"),
        ("itc_eligible_pct", "ITC-eligible share of basis", "%", "pct", "PLACEHOLDER", "Basis = capex ex land (PV ITC) or BESS-allocated capex (PV PTC)"),
        ("itc_transfer_price", "ITC transfer price", "$ per $1 credit", "usd2", "PLACEHOLDER", "Transfer structure only; cash at COD"),
        ("ptc_rate_mwh", "PTC rate (year 1)", "$/MWh", "usd2", "PLACEHOLDER", "Prevailing-wage rate, inflation-adjusted; PV energy only"),
        ("ptc_escalator_pct", "PTC inflation adjustment", "% / yr", "pct", "PLACEHOLDER", ""),
        ("ptc_term_yrs", "PTC term", "years", "int", "Policy / tax", ""),
        ("ptc_transfer_price", "PTC transfer price", "$ per $1 credit", "usd2", "PLACEHOLDER", "Transfer structure only; sold each year"),
    ]),
    ("Tax structure & depreciation", [
        ("tax_structure", "Tax-credit structure", "list", "text", "Model setting", "Transfer | Tax equity partnership flip | Self-use"),
        ("tax_rate_pct", "Combined federal + state tax rate", "%", "pct", "Policy / tax", "Losses assumed usable (negative tax = benefit)"),
        ("depreciation_method", "Depreciation method", "list", "text", "Policy / tax", "5-yr MACRS | Straight-line (years)"),
        ("macrs_bonus_pct", "Bonus depreciation (MACRS only)", "% of basis", "pct", "Policy / tax", "Remainder on 5-yr MACRS"),
        ("depreciation_years", "Straight-line life", "years", "int", "Policy / tax", "Used only when method = Straight-line"),
    ]),
    ("Tax equity (partnership flip; used when structure = Tax equity)", [
        ("te_target_irr_pct", "Tax equity target IRR (after tax)", "%", "pct", "PLACEHOLDER", "Sizes the TE investment = NPV of its benefit stream"),
        ("te_flip_year", "Flip year (last pre-flip year)", "year #", "int", "PLACEHOLDER", "Blank = auto: 6 for PV ITC, 11 for PV PTC"),
        ("te_pre_flip_alloc_pct", "TE share of tax items pre-flip", "%", "pct", "PLACEHOLDER", "Taxable income/loss and credits"),
        ("te_pre_flip_cash_pct", "TE share of cash pre-flip", "%", "pct", "PLACEHOLDER", "Of cash after debt service"),
        ("te_post_flip_pct", "TE share of tax items and cash post-flip", "%", "pct", "PLACEHOLDER", ""),
        ("te_max_pct_of_cost", "Max TE investment", "% of total project cost", "pct", "PLACEHOLDER", "Market range ~30-45%; when binding, TE IRR exceeds target"),
    ]),
    ("Construction financing", [
        ("construction_loan_pct", "Construction loan share of draws", "%", "pct", "Financing", "Pro rata with equity"),
        ("construction_loan_rate_pct", "Construction loan rate", "% / yr", "pct", "PLACEHOLDER", "Monthly = annual / 12, on prior-month balance"),
        ("construction_fee_pct", "Construction loan upfront fee", "% of commitment", "pct", "PLACEHOLDER", "Commitment = loan share x capex"),
    ]),
    ("Term debt", [
        ("debt_rate_pct", "Term debt all-in rate", "% / yr", "pct", "PLACEHOLDER", ""),
        ("debt_tenor_yrs", "Tenor", "years", "int", "Financing", "Capped at project life"),
        ("dscr_target_p50", "Target DSCR on P50 CFADS", "x", "x", "Financing", ""),
        ("dscr_target_p99", "Target DSCR on P99 (1-yr) CFADS", "x", "x", "Financing", ""),
        ("debt_fee_pct", "Term debt upfront fee", "% of term debt", "pct", "PLACEHOLDER", ""),
        ("max_gearing_pct", "Max gearing", "% of project cost", "pct", "Financing", "Applied to project cost before the term-debt fee (avoids circularity)"),
    ]),
    ("Returns", [
        ("discount_rate_pct", "Discount rate (equity NPV, LCOE)", "%", "pct", "Model setting", "Nominal"),
        ("equity_warning_pct", "Thin sponsor-equity warning threshold", "% of total project cost", "pct", "Model setting", "Summary flags sponsor IRR as not meaningful below this"),
    ]),
]

STATUS_NOTE = {
    "PLACEHOLDER": "Placeholder market estimate - replace with project-specific value",
    "Site analysis": "From the site planner (map / PVWatts / OSM)",
}

KIND_FMT = {"pct": FMT_PCT, "usd": FMT_USD, "usd2": FMT_USD2, "num": FMT_NUM,
            "num1": FMT_NUM1, "num2": FMT_NUM2, "int": FMT_INT, "x": FMT_X,
            "bool": FMT_GEN, "text": FMT_GEN}

VALIDATION_LISTS = {
    "revenue_mode": '"PPA then merchant,Merchant only"',
    "bess_revenue_mode": '"Tolling / capacity,Merchant arbitrage"',
    "tax_structure": '"Transfer,Tax equity partnership flip,Self-use"',
    "incentive_regime": '"US IRA,None"',
    "pv_credit_type": '"ITC,PTC"',
    "depreciation_method": '"5-yr MACRS,Straight-line (years)"',
    "technology": '"Fixed tilt,Single-axis tracker"',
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
           "Blue = input (change freely). Black = formula. Yellow fill = PLACEHOLDER "
           "estimate to replace. Percentages are entered as % (e.g. 4.0%).")
    _hdr(ws, 3, ["Parameter", "Value", "Units", "Range name", "Status", "Notes / source"])
    ws.freeze_panes = "B4"
    row = 4

    def put_input(key, label, unit, kind, status, note, value, name=None):
        nonlocal row
        name = name or key
        ws.cell(row=row, column=1, value=label).font = F_CALC
        if kind == "pct" and value is not None:
            value = float(value) / 100.0
        c = ws.cell(row=row, column=2, value=value)
        c.font = F_IN
        c.number_format = KIND_FMT[kind]
        c.alignment = Alignment(horizontal="right")
        if status == "PLACEHOLDER":
            c.fill = FILL_YELLOW
        ws.cell(row=row, column=3, value=_unit(unit)).font = F_CALC
        ws.cell(row=row, column=4, value=name).font = F_NOTE
        st = ws.cell(row=row, column=5, value=status)
        st.font = Font(name=FONT, size=10, bold=status == "PLACEHOLDER",
                       color="C00000" if status == "PLACEHOLDER" else "000000")
        ws.cell(row=row, column=6, value=note or STATUS_NOTE.get(status, "")).font = F_NOTE
        bk.name(name, ws, f"B{row}")
        if kind == "bool":
            bk.validate_bool(ws, f"B{row}")
        if name in VALIDATION_LISTS:
            bk.validate_list(ws, f"B{row}", name)
        row += 1

    loc = project.get("location", {})
    design = project.get("design", {})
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
        ("gen_tie_mi", "Gen-tie distance to POI", "miles", "num1", "Site analysis", f"Straight-line, {src_ic}", float(ic.get("distance_mi") or 0.0)),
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

    for col, w in zip("ABCDEF", (46, 16, 16, 26, 15, 70)):
        ws.column_dimensions[col].width = w


def _capex_sheet(bk: _Book) -> None:
    ws = bk.sheet("Capex")
    _title(ws, "Capex, financing costs, ITC and sources & uses", "All figures in nominal $")
    _hdr(ws, 3, ["Item", _unit("$"), "% of capex", "Formula logic"])
    ws.freeze_panes = "A4"
    r = 4
    rows: dict[str, int] = {}

    def line(key, label, formula, note="", fmt=FMT_USD, bold=False, name=None, pct=True):
        nonlocal r
        ws.cell(row=r, column=1, value=label).font = F_BOLD if bold else F_CALC
        _put(ws, f"B{r}", formula, fmt, F_BOLD_CALC if bold else F_CALC)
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

    _section(ws, r, "Capex (construction costs)", 4); r += 1
    line("pv", "PV EPC", "=pv_capex_per_wdc*mwdc*1000000", "$/Wdc x MWdc x 1e6")
    line("trk", "Tracker adder", f'=IF(technology="{TRACKER}",tracker_adder_per_wdc*mwdc*1000000,0)',
         "Only when Technology = Single-axis tracker")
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

    _section(ws, r, "Financing costs", 4); r += 1
    line("idc", "Interest during construction (IDC)", "=Construction!C4", "From Construction sheet",
         name="idc")
    ws[f"B{rows['idc']}"].font = F_LINK
    line("commit", "Construction loan commitment", "=construction_loan_pct*capex_total",
         "Loan share x capex (memo; excludes IDC)", name="cons_commit", pct=False)
    line("cfee", "Construction loan fee", "=construction_fee_pct*cons_commit", "Fee % x commitment",
         name="cons_fee")
    line("tpc0", "Project cost before term-debt fee", f"=capex_total+idc+cons_fee", bold=True,
         name="tpc_pre_fee", note="Basis for the max-gearing test")
    line("dfee", "Term debt fee", "=debt_fee_pct*term_debt", "Fee % x term debt (Debt sheet)",
         name="debt_fee")
    line("tpc", "Total project cost (uses)", "=tpc_pre_fee+debt_fee", bold=True, name="total_uses")
    r += 1

    _section(ws, r, "Incentives, tax structure switches and tax basis", 4); r += 1
    line("ira", "US IRA incentives on? (1/0)", '=IF(incentive_regime="US IRA",1,0)', "Incentive regime",
         FMT_INT, name="ira_on", pct=False)
    line("pvptc", "PV takes the PTC? (1/0)", '=IF(AND(ira_on=1,pv_credit_type="PTC"),1,0)',
         "Else PV takes the ITC (BESS always ITC)", FMT_INT, name="pv_ptc", pct=False)
    line("ctype", "Credit type", '=IF(ira_on=0,"None",IF(pv_ptc=1,IF(storage_enabled,"PTC + ITC (BESS)","PTC"),"ITC"))',
         "", FMT_GEN, name="credit_type", pct=False)
    line("tstr", "Transfer structure? (1/0)", '=IF(tax_structure="Transfer",1,0)', "Credits sold for cash",
         FMT_INT, name="ts_transfer", pct=False)
    line("teon", "Tax equity structure? (1/0)", '=IF(tax_structure="Tax equity partnership flip",1,0)',
         "See TaxEquity sheet", FMT_INT, name="te_on", pct=False)
    line("flip", "Flip year used", '=IF(te_flip_year="",IF(pv_ptc=1,11,6),te_flip_year)',
         "Blank input = 6 (ITC) / 11 (PTC)", FMT_INT, name="te_flip_eff", pct=False)
    line("itcr", "ITC rate", "=itc_pct+0.1*itc_energy_community+0.1*itc_domestic_content",
         "Base + 10 pts per adder", FMT_PCT, name="itc_rate", pct=False)
    line("ptcm", "PTC adder multiplier", "=1+0.1*itc_energy_community+0.1*itc_domestic_content",
         "1 + 10% per adder", FMT_NUM2, name="ptc_mult", pct=False)
    line("bessa", "BESS-allocated capex (incl. pro-rata soft costs)",
         f"=B{rows['bess']}*(1+dev_cost_pct+contingency_pct)", "ITC basis when PV takes the PTC",
         name="bess_alloc")
    line("itcb", "ITC-eligible basis", "=itc_eligible_pct*IF(pv_ptc=1,bess_alloc,capex_total-land_purchase)",
         "Eligible % x (capex - land, or BESS only if PV PTC)", name="itc_basis")
    line("itc", "ITC amount", "=ira_on*itc_rate*itc_basis", name="itc_amount")
    line("itcp", "ITC transfer proceeds at COD", "=ts_transfer*itc_amount*itc_transfer_price",
         "Transfer only; source of funds at COD", name="itc_proceeds")
    line("depb", "Depreciable basis", "=capex_total-land_purchase+idc+cons_fee-0.5*itc_amount",
         "Capex ex land + IDC + construction fee - 50% of ITC (no reduction for PTC)", name="dep_basis")
    r += 1

    _section(ws, r, "Sources & uses at COD", 4); r += 1
    _hdr(ws, r, ["Uses", _unit("$"), "% of total"]); r += 1
    u0 = r
    for lbl, f in [("Capex", "=capex_total"), ("IDC", "=idc"), ("Construction loan fee", "=cons_fee"),
                   ("Term debt fee", "=debt_fee")]:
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
    ws.cell(row=r, column=4, value="The construction loan (incl. IDC) is repaid at COD from these "
            "sources").font = F_NOTE
    for lbl, f, nm in [("Term debt", "=term_debt", None),
                       ("ITC transfer proceeds", "=itc_proceeds", None),
                       ("Tax equity investment", "=te_investment", None),
                       ("Sponsor equity (plug)", "=total_uses-term_debt-itc_proceeds-te_investment",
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

    for col, w in zip("ABCD", (44, 18, 12, 60)):
        ws.column_dimensions[col].width = w


def _construction_sheet(bk: _Book) -> None:
    ws = bk.sheet("Construction")
    _title(ws, "Construction draws, construction loan and IDC",
           "S-curve: cumulative % = (1 - COS(PI() x month / N)) / 2. Interest accrues monthly on "
           "the prior-month balance and is capitalized. Rows beyond the construction period are zero.")
    ws["A4"] = "Total IDC (capitalized interest)"
    ws["A4"].font = F_BOLD
    first, last = 9, 8 + N_MONTHS
    _put(ws, "C4", f"=SUM(H{first}:H{last})", FMT_USD, F_BOLD_CALC)
    ws["A5"] = "Construction loan balance at COD (repaid by term debt + ITC + equity)"
    ws["A5"].font = F_BOLD
    _put(ws, "C5", f"=I{last}", FMT_USD, F_BOLD_CALC)
    bk.name("cons_loan_cod", ws, "C5")
    ws["A6"] = "Check: total draws - capex (should be 0)"
    ws["A6"].font = F_NOTE
    _put(ws, "C6", f"=SUM(D{first}:D{last})-capex_total", FMT_USD)

    _hdr(ws, 7, ["Month", "Active", "Cumulative %", "Capex draw", "Equity draw",
                 "Loan draw", "Opening loan bal.", "Interest (IDC)", "Closing loan bal."])
    ws.row_dimensions[7].height = 30
    # start row (month 0)
    ws.cell(row=8, column=1, value=0).font = F_CALC
    _put(ws, "C8", 0, FMT_PCT, F_CALC)
    _put(ws, "I8", 0, FMT_USD, F_CALC)
    ws["J8"] = "Start (financial close)"
    ws["J8"].font = F_NOTE
    for r in range(first, last + 1):
        p = r - 1
        _put(ws, f"A{r}", f"=A{p}+1", FMT_INT)
        _put(ws, f"B{r}", f"=IF(A{r}<=construction_months,1,0)", FMT_INT)
        _put(ws, f"C{r}", f"=(1-COS(PI()*MIN(A{r},construction_months)/construction_months))/2", FMT_PCT)
        _put(ws, f"D{r}", f"=capex_total*(C{r}-C{p})", FMT_USD)
        _put(ws, f"E{r}", f"=D{r}-F{r}", FMT_USD)
        _put(ws, f"F{r}", f"=D{r}*construction_loan_pct", FMT_USD)
        _put(ws, f"G{r}", f"=I{p}", FMT_USD)
        _put(ws, f"H{r}", f"=G{r}*construction_loan_rate_pct/12*B{r}", FMT_USD)
        _put(ws, f"I{r}", f"=G{r}+F{r}+H{r}", FMT_USD)
    tr = last + 1
    ws.cell(row=tr, column=1, value="Total").font = F_BOLD
    for col in "DEFH":
        _put(ws, f"{col}{tr}", f"=SUM({col}{first}:{col}{last})", FMT_USD, F_BOLD_CALC)
        ws[f"{col}{tr}"].border = THIN_TOP
    ws.freeze_panes = "B8"
    ws.column_dimensions["A"].width = 10
    for col in "BCDEFGHI":
        ws.column_dimensions[col].width = 17
    ws.column_dimensions["J"].width = 24


def _year_header(ws, start_row: int = 3) -> dict:
    """Operating-year / calendar-year / flag rows shared by Debt and CashFlow."""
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
    ``{key}`` is the row number of a previously written row (``rows`` dict).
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


def _cashflow_sheet(bk: _Book, fi: dict) -> dict:
    ws = bk.sheet("CashFlow")
    _title(ws, "Annual cash flow (selected production case)",
           "Column C = COD (time 0). Years beyond the project life calculate to zero. "
           "Nominal $.")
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
          note="Blue input row: type a $/MWh for any year to override the escalated merchant "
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
    g.blank()

    g.section("Debt service (from Debt sheet)")
    g.row("int", "Interest", "$", "=Debt!{c}{{int_row}}", font=F_LINK)
    g.row("prin", "Principal", "$", "=Debt!{c}{{prin_row}}", font=F_LINK)
    g.row("ds", "Total debt service", "$", "={c}{int}+{c}{prin}", bold=True, total=True)
    g.row("dscr", "DSCR (selected case; lender CFADS basis)", "x", "=Debt!{c}{{dscr_row}}", FMT_X, font=F_LINK)
    g.blank()

    g.section("Tax and tax credits (project level)")
    g.row("macrs", "Depreciation rate", "%",
          '=IF(depreciation_method="5-yr MACRS",IF({c}$3=1,macrs_bonus_pct,0)+(1-macrs_bonus_pct)*'
          'IF({c}$3<=ROWS(macrs_table),INDEX(macrs_table,{c}$3),0),'
          'IF({c}$3<=MAX(1,depreciation_years),1/MAX(1,depreciation_years),0))*{c}$5', FMT_PCT2,
          note="5-yr MACRS (+bonus in year 1) or straight-line over depreciation_years")
    g.row("dep", "Tax depreciation", "$", "=dep_basis*{c}{macrs}")
    g.row("ti", "Taxable income (EBITDA - interest - depreciation)", "$", "={c}{ebitda}-{c}{int}-{c}{dep}")
    g.row("tax_pre", "Tax before credits (negative = benefit)", "$", "=tax_rate_pct*{c}{ti}")
    g.row("itc_face", "ITC generated (face value, year 1)", "$", "=IF({c}$3=1,itc_amount,0)")
    g.row("ptc", "PTC generated (PV energy)", "$",
          "=pv_ptc*{c}{energy}*ptc_rate_mwh*(1+ptc_escalator_pct)^({c}$3-1)*ptc_mult*IF({c}$3<=ptc_term_yrs,1,0)")
    g.row("ptc_proc", "PTC transfer proceeds (Transfer only)", "$", "=ts_transfer*{c}{ptc}*ptc_transfer_price")
    g.row("cred_used", "Credits used against tax (Self-use / Tax equity)", "$", "=(1-ts_transfer)*({c}{itc_face}+{c}{ptc})")
    g.row("te_tax", "Tax equity share of tax items", "%", "=TaxEquity!{c}{{te_tax_row}}", FMT_PCT, font=F_LINK)
    g.row("te_cash", "Tax equity share of cash", "%", "=TaxEquity!{c}{{te_cash_row}}", FMT_PCT, font=F_LINK)
    g.row("tax", "Sponsor net tax paid / (benefit)", "$", "=(1-{c}{te_tax})*({c}{tax_pre}-{c}{cred_used})",
          bold=True, total=True)
    g.blank()

    g.section("Sponsor equity cash flow")
    g.row("te_dist", "Tax equity cash distributions (share of CFADS)", "$", "={c}{te_cash}*{c}{ebitda}")
    g.row("cads", "Sponsor cash after TE distributions and debt service", "$",
          "={c}{ebitda}-{c}{te_dist}-{c}{ds}")
    g.row("eq", "Sponsor equity cash flow (cash + PTC proceeds - tax)", "$",
          "={c}{cads}+{c}{ptc_proc}-{c}{tax}", y0="=-sponsor_equity", bold=True)
    g.blank()

    g.section("Unlevered cash flow")
    g.row("ul_pre", "Unlevered pre-tax cash flow (no credits)", "$", "={c}{ebitda}", y0="=-capex_total", bold=True)
    g.row("ul_tax", "Unlevered tax on (EBITDA - depreciation)", "$", "=tax_rate_pct*({c}{ebitda}-{c}{dep})")
    g.row("ptc_val", "PTC value (proceeds if transferred, else face)", "$",
          "=IF(ts_transfer=1,{c}{ptc_proc},{c}{ptc})")
    g.row("cred_val", "Credit value (PTC value + ITC face if not transferred)", "$",
          "={c}{ptc_val}+(1-ts_transfer)*{c}{itc_face}")
    g.row("ul_post", "Unlevered after-tax cash flow", "$", "={c}{ebitda}-{c}{ul_tax}+{c}{cred_val}",
          y0="=-capex_total+itc_proceeds", bold=True)
    g.blank()

    g.section("Returns")
    rng = lambda key: f"{_col(0)}{R[key]}:{_col(N_YRS)}{R[key]}"  # noqa: E731
    yr = lambda key: YR_RANGE.format(r=R[key])                    # noqa: E731
    out = {}
    for key, label, f, fmt, nm in [
        ("r_eirr", "Sponsor equity IRR (after tax)", f'=IFERROR(IRR({rng("eq")}),"n/a")', FMT_PCT2, "equity_irr"),
        ("r_enpv", "Sponsor equity NPV @ discount rate", f"={_col(0)}{R['eq']}+NPV(discount_rate_pct,{yr('eq')})", FMT_USD, "equity_npv"),
        ("r_pirr", "Project IRR (unlevered, pre-tax, no credits)", f'=IFERROR(IRR({rng("ul_pre")}),"n/a")', FMT_PCT2, "project_irr_pre_tax"),
        ("r_pirr2", "Project IRR (unlevered, after tax, incl. credits)", f'=IFERROR(IRR({rng("ul_post")}),"n/a")', FMT_PCT2, "project_irr_after_tax"),
        ("r_lcoe", "LCOE (simple: capex - ITC value + PV opex - PV of PTC value) / PV energy",
         f"=IF(NPV(discount_rate_pct,{yr('energy')})=0,0,(capex_total-IF(ts_transfer=1,itc_proceeds,itc_amount)"
         f"+NPV(discount_rate_pct,{yr('opex')})-NPV(discount_rate_pct,{yr('ptc_val')}))"
         f"/NPV(discount_rate_pct,{yr('energy')}))", FMT_USD2, "lcoe_mwh"),
        ("r_ptc", "PTC generated, total nominal", f"=SUM({yr('ptc')})", FMT_USD, "ptc_total"),
        ("r_y1rev", "Year-1 revenue", f"={_col(1)}{R['rev']}", FMT_USD, "year1_revenue"),
        ("r_y1ebitda", "Year-1 EBITDA", f"={_col(1)}{R['ebitda']}", FMT_USD, "year1_ebitda"),
    ]:
        r = g.r
        ws.cell(row=r, column=1, value=label).font = F_BOLD
        _put(ws, f"{_col(0)}{r}", f, fmt, F_BOLD_CALC, FILL_KEY)
        bk.name(nm, ws, f"{_col(0)}{r}")
        out[key] = r
        g.r += 1

    ws.freeze_panes = f"{_col(1)}{R['op'] + 1}"
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 9
    for c in range(Y0_COL, LAST_YR_COL + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13
    R.update(out)
    return R


def _debt_sheet(bk: _Book, cf: dict) -> dict:
    ws = bk.sheet("Debt")
    _title(ws, "Term debt: sculpting, sizing and amortization",
           "Target DS_t = MAX(CFADS_t, 0) / target DSCR during tenor. Debt capacity = NPV(rate, "
           "target DS). Term debt = MIN of the four limits. Actual DS = binding sculpted "
           "schedule x (term debt / its capacity). With tax equity, lender CFADS = sponsor's cash share (back-leverage).")
    R = _year_header(ws)
    g = _Grid(ws, R, R["op"] + 1)
    g.row("dflag", "Debt tenor flag", "1 = in tenor", "=IF({c}$3<=MIN(debt_tenor_yrs,project_life_yrs),1,0)*{c}$5", FMT_INT)
    g.blank()
    g.section("CFADS under lender cases (energy varies; prices, BESS revenue, opex as CashFlow)")
    g.row("deg", "Degradation factor", "x", f"=CashFlow!{{c}}{cf['deg']}", FMT_PCT, font=F_LINK)
    g.row("e50", "P50 energy", "MWh", "=p50_mwh*{c}{deg}", FMT_NUM)
    g.row("e99", "P99 (1-yr) energy", "MWh", "=p99_mwh*{c}{deg}", FMT_NUM)
    g.row("unit", "PV energy + REC price", "$/MWh",
          f"=CashFlow!{{c}}{cf['pv_px']}+CashFlow!{{c}}{cf['rec_px']}", FMT_USD2, font=F_LINK)
    g.row("bess", "BESS revenue", "$", f"=CashFlow!{{c}}{cf['b_toll']}+CashFlow!{{c}}{cf['b_arb']}", font=F_LINK)
    g.row("opex", "Opex", "$", f"=CashFlow!{{c}}{cf['opex']}", font=F_LINK)
    g.row("c50", "Project CFADS - P50", "$", "={c}{e50}*{c}{unit}+{c}{bess}-{c}{opex}")
    g.row("c99", "Project CFADS - P99", "$", "={c}{e99}*{c}{unit}+{c}{bess}-{c}{opex}")
    g.row("share", "Lender CFADS share (1 - tax equity cash share)", "%",
          "=1-TaxEquity!{c}{{a_cash_row}}", FMT_PCT, font=F_LINK,
          note="With tax equity, debt is back-leverage behind TE: sized on the sponsor's share "
               "of CFADS. Without TE this is 100%.")
    g.row("s50", "Lender CFADS - P50", "$", "={c}{share}*{c}{c50}", bold=True)
    g.row("s99", "Lender CFADS - P99", "$", "={c}{share}*{c}{c99}", bold=True)
    g.row("ssel", "Lender CFADS - selected case", "$", f"={{c}}{{share}}*CashFlow!{{c}}{cf['ebitda']}")
    g.blank()
    g.section("Sculpted target debt service")
    g.row("t50", "Target DS @ P50 DSCR", "$", "={c}{dflag}*MAX({c}{s50},0)/dscr_target_p50")
    g.row("t99", "Target DS @ P99 DSCR", "$", "={c}{dflag}*MAX({c}{s99},0)/dscr_target_p99")
    g.blank()

    # ---- sizing block (values in column C) ----
    g.section("Debt sizing")
    yr = lambda key: YR_RANGE.format(r=R[key])  # noqa: E731
    C = _col(0)
    sz = {}
    for key, label, f, nm, note in [
        ("cap50", "Debt capacity - P50 sculpt (NPV of target DS)", f"=NPV(debt_rate_pct,{yr('t50')})", "debt_p50", ""),
        ("cap99", "Debt capacity - P99 sculpt (NPV of target DS)", f"=NPV(debt_rate_pct,{yr('t99')})", "debt_p99", ""),
        ("capg", "Max gearing x project cost before term-debt fee", "=max_gearing_pct*tpc_pre_fee", "gearing_cap", ""),
        ("capf", "Funding need (project cost before fee - ITC proceeds)", "=tpc_pre_fee-itc_proceeds", "funding_cap",
         "Keeps sponsor equity >= term-debt fee"),
        ("td", "TERM DEBT = MAX(0, MIN of the above)", "=MAX(0,MIN({r50},{r99},{rg},{rf}))", "term_debt", ""),
        ("bind", "Binding constraint", None, "debt_binding", ""),
        ("scale", "Sculpt scaling factor (term debt / binding sculpt capacity)",
         "=IF(MIN(debt_p50,debt_p99)>0,term_debt/MIN(debt_p50,debt_p99),0)", "ds_scale", ""),
    ]:
        r = g.r
        sz[key] = r
        ws.cell(row=r, column=1, value=label).font = F_BOLD if key == "td" else F_CALC
        if f is None:
            f = (f'=IF(term_debt<=0,"No debt",IF(term_debt={C}{sz["cap50"]},"P50 DSCR",'
                 f'IF(term_debt={C}{sz["cap99"]},"P99 DSCR",IF(term_debt={C}{sz["capg"]},'
                 f'"Max gearing","Funding need"))))')
            fmt = FMT_GEN
        else:
            if key == "td":
                f = f.format(r50=f"{C}{sz['cap50']}", r99=f"{C}{sz['cap99']}",
                             rg=f"{C}{sz['capg']}", rf=f"{C}{sz['capf']}")
            fmt = FMT_NUM2 if key == "scale" else FMT_USD
        _put(ws, f"{C}{r}", f, fmt, F_BOLD_CALC if key == "td" else F_CALC,
             FILL_KEY if key == "td" else None)
        if note:
            ws.cell(row=r, column=4, value=note).font = F_NOTE
        bk.name(nm, ws, f"{C}{r}")
        g.r += 1
    g.blank()

    g.section("Amortization (sculpted to the binding case)")
    g.row("sched", "Binding sculpt schedule", "$", "=IF(debt_p50<=debt_p99,{c}{t50},{c}{t99})")
    g.row("open", "Opening balance", "$", "={p}{{close_row}}", y0=None)
    g.row("dsv", "Debt service", "$", "={c}{sched}*ds_scale", bold=True)
    g.row("int", "Interest", "$", "={c}{open}*debt_rate_pct")
    g.row("prin", "Principal", "$", "={c}{dsv}-{c}{int}")
    g.row("close", "Closing balance", "$", "={c}{open}-{c}{prin}", y0="=term_debt", bold=True, total=True)
    # Fix up the opening-balance references now that the closing row is known
    for t in range(1, N_YRS + 1):
        c, p = _col(t), _col(t - 1)
        ws[f"{c}{R['open']}"].value = f"={p}{R['close']}"
    g.blank()
    g.row("dscr", "DSCR - selected case", "x", '=IF({c}{dsv}>0,{c}{ssel}/{c}{dsv},"")', FMT_X, bold=True)
    g.row("dscr50", "DSCR - P50", "x", '=IF({c}{dsv}>0,{c}{s50}/{c}{dsv},"")', FMT_X)
    g.row("dscr99", "DSCR - P99", "x", '=IF({c}{dsv}>0,{c}{s99}/{c}{dsv},"")', FMT_X)
    g.blank()
    for key, label, f, nm, fmt in [
        ("mind", "Minimum DSCR (selected case)", f'=IF(COUNT({yr("dscr")})=0,"n/a",MIN({yr("dscr")}))', "min_dscr", FMT_X),
        ("avgd", "Average DSCR (selected case)", f'=IF(COUNT({yr("dscr")})=0,"n/a",AVERAGE({yr("dscr")}))', "avg_dscr", FMT_X),
        ("chk", "Check: balance at end of tenor (should be 0)", f"=INDEX({yr('close')},MIN(debt_tenor_yrs,project_life_yrs))", None, FMT_USD),
    ]:
        r = g.r
        ws.cell(row=r, column=1, value=label).font = F_BOLD
        _put(ws, f"{C}{r}", f, fmt, F_BOLD_CALC, FILL_KEY if nm else None)
        if nm:
            bk.name(nm, ws, f"{C}{r}")
        g.r += 1

    ws.freeze_panes = f"{_col(1)}{R['op'] + 1}"
    ws.column_dimensions["A"].width = 56
    ws.column_dimensions["B"].width = 11
    ws.column_dimensions[C].width = 16
    for c in range(FIRST_YR_COL, LAST_YR_COL + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13
    return R


def _tax_equity_sheet(bk: _Book, cf: dict) -> dict:
    """Partnership-flip tax equity: allocations, benefit stream and NPV sizing."""
    ws = bk.sheet("TaxEquity")
    _title(ws, "Tax equity partnership flip (simplified screening)",
           "Active only when Tax-credit structure = 'Tax equity partnership flip'. TE investment "
           "= NPV(target IRR, TE benefit stream) so the TE IRR equals the target by construction "
           "unless capped (no goal seek, no circularity). TE cash is paid before back-leverage debt service.")
    R = _year_header(ws)
    g = _Grid(ws, R, R["op"] + 1)
    g.section("Allocations")
    g.row("pre", "Pre-flip flag", "1 = pre-flip", "=IF({c}$3<=te_flip_eff,1,0)*{c}$5", FMT_INT)
    g.row("a_tax", "TE share of taxable income / loss and credits", "%",
          "=te_on*IF({c}{pre}=1,te_pre_flip_alloc_pct,te_post_flip_pct)*{c}$5", FMT_PCT)
    g.row("a_cash", "TE share of cash after debt service", "%",
          "=te_on*IF({c}{pre}=1,te_pre_flip_cash_pct,te_post_flip_pct)*{c}$5", FMT_PCT)
    g.blank()
    g.section("Project-level tax items and cash (from CashFlow)")
    g.row("tax_pre", "Tax before credits (negative = benefit)", "$", f"=CashFlow!{{c}}{cf['tax_pre']}", font=F_LINK)
    g.row("cred", "Credits generated (ITC year 1 + PTC)", "$",
          f"=CashFlow!{{c}}{cf['itc_face']}+CashFlow!{{c}}{cf['ptc']}", font=F_LINK)
    g.row("cfads", "Project CFADS (TE cash is taken before debt service)", "$",
          f"=CashFlow!{{c}}{cf['ebitda']}", font=F_LINK)
    g.blank()
    g.section("Tax equity benefit stream")
    g.row("b_tax", "Allocated tax benefit / (cost) = -tax x share", "$", "=-{c}{a_tax}*{c}{tax_pre}")
    g.row("b_cred", "Allocated credits", "$", "={c}{a_tax}*{c}{cred}")
    g.row("b_cash", "Allocated cash distributions", "$", "={c}{a_cash}*{c}{cfads}")
    g.row("te_cf", "Tax equity cash flow", "$", "=SUM({c}{b_tax}:{c}{b_cash})",
          y0="=-te_investment", bold=True, total=True)
    g.blank()
    g.section("Sizing and returns")
    C = _col(0)
    yr = YR_RANGE.format(r=R["te_cf"])
    for key, label, f, fmt, nm in [
        ("npv", "NPV of TE stream at target IRR", f"=NPV(te_target_irr_pct,{yr})", FMT_USD, "te_npv_target"),
        ("cap_pct", "Cap: max % of total project cost", "=te_max_pct_of_cost*total_uses", FMT_USD, "te_cap_pct"),
        ("cap_need", "Cap: remaining funding need (uses - debt - ITC proceeds)",
         "=total_uses-term_debt-itc_proceeds", FMT_USD, "te_cap_need"),
        ("inv", "TAX EQUITY INVESTMENT AT COD = MAX(0, MIN of the above)",
         "=te_on*MAX(0,MIN(te_npv_target,te_cap_pct,te_cap_need))", FMT_USD, "te_investment"),
        ("bind", "Binding constraint", '=IF(te_on=0,"n/a",IF(te_investment<=0,"None",IF(te_investment=te_npv_target,'
         '"Target-IRR NPV",IF(te_investment=te_cap_pct,"Max % of project cost","Remaining funding need"))))',
         FMT_GEN, "te_binding"),
        ("irr", "Tax equity IRR (= target unless a cap binds)",
         f'=IF(te_on=1,IFERROR(IRR({C}{R["te_cf"]}:{_col(N_YRS)}{R["te_cf"]}),"n/a"),"n/a")', FMT_PCT2, "te_irr"),
        ("flip", "Flip year used", "=te_flip_eff", FMT_INT, None),
        ("pv_share", "TE investment as % of total uses", "=IF(total_uses=0,0,te_investment/total_uses)", FMT_PCT, None),
    ]:
        r = g.r
        ws.cell(row=r, column=1, value=label).font = F_BOLD
        _put(ws, f"{C}{r}", f, fmt, F_BOLD_CALC, FILL_KEY if nm else None)
        if nm:
            bk.name(nm, ws, f"{C}{r}")
        R[key] = r
        g.r += 1
    ws.freeze_panes = f"{_col(1)}{R['op'] + 1}"
    ws.column_dimensions["A"].width = 52
    ws.column_dimensions["B"].width = 11
    ws.column_dimensions[C].width = 16
    for c in range(FIRST_YR_COL, LAST_YR_COL + 1):
        ws.column_dimensions[get_column_letter(c)].width = 13
    return R


def _summary_sheet(bk: _Book, case: str) -> None:
    ws = bk.wb.create_sheet("Summary", 0)
    _title(ws, "=project_name", "Solar + storage project finance summary. All outputs are formulas; "
           "change blue cells here or on Inputs.")
    ws["A1"].font = F_TITLE
    ws["A4"] = "Production case (drives energy everywhere)"
    ws["A4"].font = F_BOLD
    _put(ws, "B4", case, FMT_GEN, Font(name=FONT, size=11, bold=True, color="0000FF"), FILL_YELLOW)
    ws["B4"].alignment = Alignment(horizontal="center")
    bk.name("case_sel", ws, "B4")
    bk.validate_list(ws, "B4", "case_sel")
    ws["C4"] = "<- select P50 / P75 / P90 / P99. Debt is always sized on P50 and P99."
    ws["C4"].font = F_NOTE

    def block(r0: int, col: int, title: str, items: list) -> int:
        cl, cv = get_column_letter(col), get_column_letter(col + 1)
        _section_cols(ws, r0, col, col + 1, title)
        r = r0 + 1
        for lbl, f, fmt in items:
            ws[f"{cl}{r}"] = lbl
            ws[f"{cl}{r}"].font = F_CALC
            _put(ws, f"{cv}{r}", f, fmt, F_LINK if not f.startswith("=IF") else F_CALC)
            ws[f"{cv}{r}"].alignment = Alignment(horizontal="right")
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
    block(26, 1, '="Uses ("&currency&")"', [
        ("Capex", "=capex_total", FMT_USD),
        ("Interest during construction", "=idc", FMT_USD),
        ("Construction loan fee", "=cons_fee", FMT_USD),
        ("Term debt fee", "=debt_fee", FMT_USD),
        ("Total uses", "=total_uses", FMT_USD),
    ])
    block(32, 1, '="Sources ("&currency&")"', [
        ("Term debt", "=term_debt", FMT_USD),
        ("ITC transfer proceeds", "=itc_proceeds", FMT_USD),
        ("Tax equity investment", "=te_investment", FMT_USD),
        ("Sponsor equity", "=sponsor_equity", FMT_USD),
        ("Total sources", "=term_debt+itc_proceeds+te_investment+sponsor_equity", FMT_USD),
        ("Gearing (term debt / total uses)", "=IF(total_uses=0,0,term_debt/total_uses)", FMT_PCT),
    ])

    block(6, 4, "Returns", [
        ("Sponsor equity IRR (after tax)", "=equity_irr", FMT_PCT2),
        ("Sponsor equity NPV @ discount rate", "=equity_npv", FMT_USD),
        ("Project IRR (pre-tax, unlevered)", "=project_irr_pre_tax", FMT_PCT2),
        ("Project IRR (after tax, unlevered, incl. credits)", "=project_irr_after_tax", FMT_PCT2),
        ("Tax equity IRR (= target when active)", "=te_irr", FMT_PCT2),
        ("LCOE, simple (per MWh)", "=lcoe_mwh", FMT_USD2),
    ])
    block(14, 4, "Debt", [
        ("Debt capacity - P50 sculpt", "=debt_p50", FMT_USD),
        ("Debt capacity - P99 sculpt", "=debt_p99", FMT_USD),
        ("Max gearing limit", "=gearing_cap", FMT_USD),
        ("Funding-need limit", "=funding_cap", FMT_USD),
        ("Term debt", "=term_debt", FMT_USD),
        ("Binding constraint", "=debt_binding", FMT_GEN),
        ("Min DSCR (selected case)", "=min_dscr", FMT_X),
        ("Avg DSCR (selected case)", "=avg_dscr", FMT_X),
        ("Construction loan balance at COD", "=cons_loan_cod", FMT_USD),
    ])
    block(25, 4, "Year 1, incentives and tax", [
        ("Year-1 revenue", "=year1_revenue", FMT_USD),
        ("Year-1 EBITDA", "=year1_ebitda", FMT_USD),
        ("Capex (per Wdc)", "=IF(mwdc=0,0,capex_total/(mwdc*1000000))", FMT_USD2),
        ("Incentive regime", "=incentive_regime", FMT_GEN),
        ("Credit type", "=credit_type", FMT_GEN),
        ("Tax-credit structure", "=tax_structure", FMT_GEN),
        ("ITC rate", "=itc_rate", FMT_PCT),
        ("ITC amount", "=itc_amount", FMT_USD),
        ("PTC generated, total nominal", "=ptc_total", FMT_USD),
        ("Tax equity investment", "=te_investment", FMT_USD),
        ("Tax equity sizing constraint", "=te_binding", FMT_GEN),
        ("Depreciation method", "=depreciation_method", FMT_GEN),
    ])
    block(40, 1, "Checks and warnings", [
        ("Sponsor equity % of total uses", "=IF(total_uses=0,0,sponsor_equity/total_uses)", FMT_PCT),
        ("Thin sponsor equity", '=IF(IF(total_uses=0,0,sponsor_equity/total_uses)<equity_warning_pct,'
         '"WARNING: below threshold - sponsor IRR not meaningful","OK")', FMT_GEN),
        ("Sponsor IRR (flag above 30%)", '=IF(ISNUMBER(equity_irr),IF(equity_irr>0.3,'
         '"WARNING: check capital structure","OK"),"WARNING: IRR undefined")', FMT_GEN),
        ("Tax equity sizing", '=IF(te_on=1,IF(te_binding="Target-IRR NPV","OK - at target IRR",'
         '"NOTE: limited by "&te_binding&"; TE IRR above target"),"n/a")', FMT_GEN),
        ("Min DSCR", '=IF(ISNUMBER(min_dscr),IF(min_dscr<1,"WARNING: below 1.00x","OK"),"n/a")', FMT_GEN),
    ])
    ws["D38"] = ("Placeholder inputs are flagged in yellow on the Inputs sheet. See Assumptions "
                 "for data sources and simplifications.")
    ws["D38"].font = F_NOTE
    ws.column_dimensions["A"].width = 34
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 4
    ws.column_dimensions["D"].width = 46
    ws.column_dimensions["E"].width = 26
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
    for note in [
        "Annual model; time 0 = COD. Sponsor equity is a single outflow at COD (construction-"
        "period equity draws are not discounted separately).",
        "Construction: S-curve draws; construction loan funds a fixed share of each draw pro rata; "
        "monthly interest on prior-month balance capitalized (IDC). No circular references.",
        "Construction loan fee is on the commitment (loan share x capex), not on the loan incl. IDC.",
        "Debt sized on P50 and P99 one-year CFADS with sculpted repayment over the tenor; max "
        "gearing is tested on project cost before the term-debt fee to avoid circularity; debt "
        "is also capped at the funding need so equity cannot go negative.",
        "Debt service is fixed by the sizing cases; the selected case only changes operating "
        "cash flows, DSCRs, tax and returns.",
        "PPA is bundled (energy + RECs); REC revenue applies only in merchant years.",
        "BESS revenue is not degraded (augmentation reserve opex assumed to maintain capacity).",
        "Debt sizing uses CFADS = EBITDA (times the sponsor's cash share when tax equity is used); "
        "tax credits and PTC transfer proceeds are not counted as CFADS.",
        "Taxes: losses usable (negative tax = benefit). Depreciable basis = capex ex land + IDC "
        "+ construction fee - 50% of the ITC (no basis reduction for the PTC). Term-debt fee not "
        "amortized for tax. 'None' incentive regime = no ITC/PTC (non-US); depreciation follows "
        "the selected method (5-yr MACRS with optional bonus, or straight-line).",
        "ITC = (base + 10 pts per adder) x eligible % x basis. When PV takes the PTC, ITC basis is "
        "the BESS-allocated capex only (BESS hard cost x (1 + dev% + contingency%)); shared "
        "interconnection cost stays with PV.",
        "PTC = PV energy (selected case) x year-1 rate x (1 + PTC escalator)^(t-1) x (1 + 10% per "
        "adder; additive, per statute) for the PTC term. Not limited by wage/apprenticeship tests.",
        "Transfer: ITC sold at COD at the ITC transfer price (a source of funds); PTC sold in the "
        "year generated at the PTC transfer price (cash to sponsor equity). Self-use: ITC (year 1) "
        "and PTC reduce sponsor tax.",
        "Tax equity partnership flip (simplified screening): TE receives its share of taxable "
        "income/loss x tax rate (benefit or cost), its share of credits (ITC in year 1, PTC "
        "annually) and its share of cash after debt service. Pre-flip = operating years <= flip "
        "year. TE investment at COD = NPV(target IRR, stream), capped as below. No capital-account / DRO / 704(b) tracking, no yield-based flip test, no "
        "deficit restoration, no buyout option. TE replaces ITC transfer proceeds as a source.",
        "With tax equity the term debt is modeled as back-leverage behind TE: TE takes its cash "
        "share of CFADS first, and debt is sized and serviced on the sponsor's remaining share "
        "(lender CFADS = (1 - TE cash share) x CFADS; DSCRs are on that basis). TE is not "
        "subordinated to lenders' remedies (no forbearance / cash-sweep mechanics).",
        "TE investment = MAX(0, MIN(NPV at target IRR, max % of total project cost, remaining "
        "funding need)). When a cap binds, TE IRR exceeds the target. Sponsor equity is the plug "
        "and cannot go negative; Summary flags thin sponsor equity (below the warning threshold), "
        "IRRs above 30% and DSCRs below 1.00x.",
        "No DSRA / MRA, no cash sweep, no terminal value, decommissioning, working capital or "
        "inflation of the REC price.",
        "Unlevered pre-tax project IRR excludes credits; after-tax project IRR includes the "
        "credit value (transfer proceeds if transferred, face value otherwise).",
        "LCOE (simple) = (capex - ITC value + NPV(opex) - NPV(PTC value)) / NPV(energy) at the "
        "discount rate; nominal, excludes financing and other income tax effects.",
        "Currency is a label only: money cells carry no currency symbol and no FX conversion is "
        "applied; dollar-denominated defaults must be replaced for non-US projects.",
        f"Workbook carries {N_YRS} operating years and {N_MONTHS} construction months.",
    ]:
        c = ws.cell(row=r, column=2, value=note)
        c.font = F_CALC
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(row=r, column=1, value="-").font = F_CALC
        r += 1
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 120


# --------------------------------------------------------------------------------------
# Public API
# --------------------------------------------------------------------------------------
def build_workbook(project: dict, path: str, case: str = "P50") -> str:
    """Write the live-formula project-finance workbook to ``path`` and return the path.

    The file has no cached values until opened in Excel (or recalculated by LibreOffice);
    Excel computes everything on open.
    """
    case = case.upper()
    if case not in CASES:
        raise ValueError(f"case must be one of {CASES}")
    fi = finance_inputs(project)
    fi["tax_structure"] = tax_structure(project)   # resolves the legacy itc_monetization key
    if not 1 <= int(fi["project_life_yrs"]) <= N_YRS:
        raise ValueError(f"project_life_yrs must be 1..{N_YRS} for the workbook")
    if not 1 <= int(fi["construction_months"]) <= N_MONTHS:
        raise ValueError(f"construction_months must be 1..{N_MONTHS} for the workbook")

    bk = _Book()
    _inputs_sheet(bk, project, fi)
    _capex_sheet(bk)
    _construction_sheet(bk)
    cf = _cashflow_sheet(bk, fi)
    debt = _debt_sheet(bk, cf)
    # resolve CashFlow -> Debt links now that Debt rows are known
    ws_cf = bk.wb["CashFlow"]
    for t in range(1, N_YRS + 1):
        c = _col(t)
        ws_cf[f"{c}{cf['int']}"].value = f"=Debt!{c}{debt['int']}"
        ws_cf[f"{c}{cf['prin']}"].value = f"=Debt!{c}{debt['prin']}"
    te = _tax_equity_sheet(bk, cf)
    ws_debt = bk.wb["Debt"]
    for t in range(1, N_YRS + 1):
        c = _col(t)
        ws_debt[f"{c}{debt['share']}"].value = f"=1-TaxEquity!{c}{te['a_cash']}"
        ws_cf[f"{c}{cf['dscr']}"].value = f"=Debt!{c}{debt['dscr']}"
        ws_cf[f"{c}{cf['te_tax']}"].value = f"=TaxEquity!{c}{te['a_tax']}"
        ws_cf[f"{c}{cf['te_cash']}"].value = f"=TaxEquity!{c}{te['a_cash']}"
    _summary_sheet(bk, case)
    _assumptions_sheet(bk, project)

    order = ["Summary", "Inputs", "Capex", "Construction", "Debt", "CashFlow", "TaxEquity",
             "Assumptions"]
    bk.wb._sheets = [bk.wb[n] for n in order]
    bk.wb.active = 0
    for ws in bk.wb.worksheets:
        ws.sheet_view.showGridLines = False
    bk.wb.calculation.fullCalcOnLoad = True

    os.makedirs(os.path.dirname(os.path.abspath(path)) or ".", exist_ok=True)
    bk.wb.save(path)
    return path
