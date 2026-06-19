"""
build_excel.py
--------------
Builds the production-grade financial model Excel workbook (v3.0).
Creates all sheets with formatting, formulas, charts, scenario selector,
sensitivity table, protection settings, and Python refresh metadata.

Run once to generate the workbook, then use refresh.py for updates.
"""

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import (
    Font, PatternFill, Alignment, Border, Side, numbers
)
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.series import DataPoint
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import ColorScaleRule
import openpyxl.drawing.image


# ============================================================
# COLOUR PALETTE (finance industry standards)
# ============================================================
DARK_BLUE   = "1F3864"   # Header background
MID_BLUE    = "2E5090"   # Sub-header / accent
LIGHT_BLUE  = "D6E4F0"   # Alternating row tint
PALE_GREY   = "F2F2F2"   # Section background
GOLD        = "C9A227"   # Accent / highlight
WHITE       = "FFFFFF"
BLACK       = "000000"

# Finance colour-coding convention
INPUT_BLUE    = "0000FF"   # Hard-coded inputs
FORMULA_BLACK = "000000"   # Formula cells
LINK_GREEN    = "007000"   # Cross-sheet links
WARN_RED      = "FF0000"   # Errors / external links

# Number formats
FMT_CURRENCY   = '#,##0;(#,##0);"-"'
FMT_CURRENCY_M = '#,##0_);(#,##0);"-"'   # $mm
FMT_PCT        = '0.0%;(0.0%);"-"'
FMT_MULTIPLE   = '0.0x'
FMT_INTEGER    = '#,##0'
FMT_YEAR       = '0'


# ============================================================
# STYLE HELPERS
# ============================================================

def _font(bold=False, size=10, color=BLACK, italic=False):
    return Font(name="Arial", bold=bold, size=size, color=color, italic=italic)


def _fill(hex_color):
    return PatternFill("solid", fgColor=hex_color)


def _border(style="thin"):
    s = Side(style=style)
    return Border(left=s, right=s, top=s, bottom=s)


def _bottom_border():
    s = Side(style="thin")
    return Border(bottom=s)


def _align(horizontal="left", vertical="center", wrap=False):
    return Alignment(horizontal=horizontal, vertical=vertical, wrap_text=wrap)


def _header_cell(ws, row, col, value, bg=DARK_BLUE, fg=WHITE,
                 bold=True, size=10, align="center"):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = _font(bold=bold, size=size, color=fg)
    cell.fill = _fill(bg)
    cell.alignment = _align(horizontal=align, vertical="center")
    cell.border = _border()
    return cell


def _input_cell(ws, row, col, value, num_format=None, comment=None):
    """Blue input cell (user-editable hardcoded value)."""
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = _font(color=INPUT_BLUE, bold=False)
    cell.alignment = _align(horizontal="right")
    if num_format:
        cell.number_format = num_format
    return cell


def _formula_cell(ws, row, col, formula, num_format=None):
    """Black formula cell."""
    cell = ws.cell(row=row, column=col, value=formula)
    cell.font = _font(color=FORMULA_BLACK)
    cell.alignment = _align(horizontal="right")
    if num_format:
        cell.number_format = num_format
    return cell


def _link_cell(ws, row, col, formula, num_format=None):
    """Green cross-sheet link cell."""
    cell = ws.cell(row=row, column=col, value=formula)
    cell.font = _font(color=LINK_GREEN)
    cell.alignment = _align(horizontal="right")
    if num_format:
        cell.number_format = num_format
    return cell


def _label(ws, row, col, value, bold=False, align="left",
           bg=None, fg=BLACK, size=10):
    cell = ws.cell(row=row, column=col, value=value)
    cell.font = _font(bold=bold, color=fg, size=size)
    cell.alignment = _align(horizontal=align)
    if bg:
        cell.fill = _fill(bg)
    return cell


def _section_row(ws, row, cols, label, col_start=1):
    """Grey section divider row."""
    ws.row_dimensions[row].height = 16
    for c in range(col_start, cols + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = _fill(PALE_GREY)
    ws.cell(row=row, column=col_start).value = label
    ws.cell(row=row, column=col_start).font = _font(bold=True, size=9,
                                                     color=MID_BLUE)


def _alt_row(ws, row, cols, is_alt=False, col_start=1):
    """Applies alternating row background for readability."""
    if is_alt:
        for c in range(col_start, cols + 1):
            ws.cell(row=row, column=c).fill = _fill(LIGHT_BLUE)


# ============================================================
# SHEET BUILDERS
# ============================================================

def build_inputs_sheet(wb: Workbook) -> None:
    """
    Inputs sheet: user-editable assumptions with scenario selector.
    All Python automation reads from this sheet.
    """
    ws = wb.create_sheet("Inputs")
    ws.sheet_properties.tabColor = "2E5090"

    # --- Title ---
    ws.merge_cells("A1:D1")
    title = ws["A1"]
    title.value = "⚙  MODEL INPUTS & ASSUMPTIONS"
    title.font = _font(bold=True, size=14, color=WHITE)
    title.fill = _fill(DARK_BLUE)
    title.alignment = _align(horizontal="center")
    ws.row_dimensions[1].height = 28

    # --- Column widths ---
    ws.column_dimensions["A"].width = 28
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20
    ws.column_dimensions["D"].width = 35

    # --- Sub-header ---
    _section_row(ws, 2, 4, "Company & Market Data")

    headers = ["Parameter", "Value", "Units", "Notes"]
    for i, h in enumerate(headers, 1):
        _header_cell(ws, 3, i, h, bg=MID_BLUE)

    # --- Company inputs ---
    rows = [
        ("Ticker Symbol",       "AAPL",  "Text",  "Alpha Vantage & Finnhub ticker"),
        ("Forecast Years",      5,       "Years", "Number of projection years (1–10)"),
        ("Active Scenario",     "Base",  "Text",  "Bear / Base / Bull"),
    ]
    for i, (label, val, unit, note) in enumerate(rows, 4):
        _label(ws, i, 1, label)
        _input_cell(ws, i, 2, val)
        _label(ws, i, 3, unit)
        _label(ws, i, 4, note, fg="595959", size=9)

    # --- Scenario selector dropdown ---
    dv = DataValidation(type="list", formula1='"Bear,Base,Bull"', allow_blank=False)
    ws.add_data_validation(dv)
    dv.add(ws["B6"])

    _section_row(ws, 8, 4, "Revenue & Profitability Assumptions")
    for i, h in enumerate(headers, 1):
        _header_cell(ws, 9, i, h, bg=MID_BLUE)

    rev_rows = [
        ("Revenue Growth Rate (Base)",  0.08,  "%",    "YoY revenue CAGR"),
        ("Revenue Growth Rate (Bear)",  0.04,  "%",    "Downside scenario"),
        ("Revenue Growth Rate (Bull)",  0.12,  "%",    "Upside scenario"),
        ("EBITDA Margin (Base)",        0.25,  "%",    "EBITDA / Revenue"),
        ("EBITDA Margin (Bear)",        0.20,  "%",    ""),
        ("EBITDA Margin (Bull)",        0.30,  "%",    ""),
        ("EBIT Margin (Base)",          0.20,  "%",    "EBIT / Revenue"),
        ("Tax Rate",                    0.21,  "%",    "Effective corporate tax rate"),
    ]
    for i, (lbl, val, unit, note) in enumerate(rev_rows, 10):
        _label(ws, i, 1, lbl)
        _input_cell(ws, i, 2, val, num_format=FMT_PCT)
        _label(ws, i, 3, unit)
        _label(ws, i, 4, note, fg="595959", size=9)

    _section_row(ws, 19, 4, "DCF & Valuation Assumptions")
    for i, h in enumerate(headers, 1):
        _header_cell(ws, 20, i, h, bg=MID_BLUE)

    dcf_rows = [
        ("Discount Rate (WACC)",        0.10,     "%",    "Weighted Average Cost of Capital"),
        ("Terminal Growth Rate",        0.025,    "%",    "Long-run FCF growth (< WACC)"),
        ("Cost of Equity",              0.12,     "%",    "CAPM / required return"),
        ("Cost of Debt (Pre-Tax)",      0.05,     "%",    "Average borrowing rate"),
        ("Net Debt",                    1000,     "$mm",  "Total Debt - Cash ($mm)"),
        ("Shares Outstanding",          15500,    "mm",   "Diluted shares (mm)"),
        ("Current Share Price",         185.00,   "$",    "For premium / discount calc"),
    ]
    for i, (lbl, val, unit, note) in enumerate(dcf_rows, 21):
        _label(ws, i, 1, lbl)
        fmt = FMT_PCT if unit == "%" else (FMT_CURRENCY if unit in ["$mm", "$"] else None)
        _input_cell(ws, i, 2, val, num_format=fmt)
        _label(ws, i, 3, unit)
        _label(ws, i, 4, note, fg="595959", size=9)

    _section_row(ws, 29, 4, "Cash Flow Assumptions")
    for i, h in enumerate(headers, 1):
        _header_cell(ws, 30, i, h, bg=MID_BLUE)

    cf_rows = [
        ("Capex % of Revenue",          0.05,  "%",    "Capital expenditure intensity"),
        ("D&A % of Revenue",            0.04,  "%",    "Depreciation & amortisation"),
        ("Working Capital % of Revenue",0.015, "%",    "Net working capital investment"),
    ]
    for i, (lbl, val, unit, note) in enumerate(cf_rows, 31):
        _label(ws, i, 1, lbl)
        _input_cell(ws, i, 2, val, num_format=FMT_PCT)
        _label(ws, i, 3, unit)
        _label(ws, i, 4, note, fg="595959", size=9)

    # Footer note
    ws["A36"] = "⚠  Blue cells are user inputs. Do not edit formula cells on other sheets."
    ws["A36"].font = _font(bold=True, color=GOLD, size=9)

    print("  ✓ Inputs sheet built.")


def build_historical_sheet(wb: Workbook) -> None:
    """
    Historical_Data sheet: formatted table ready for Python data injection.
    Sample AAPL-like data pre-populated so formulas on Forecast/Valuation work.
    Will be overwritten by refresh.py on each Python run.
    """
    ws = wb.create_sheet("Historical_Data")
    ws.sheet_properties.tabColor = "1F6B4E"

    ws.merge_cells("A1:N1")
    title = ws["A1"]
    title.value = "📊  HISTORICAL FINANCIAL DATA  |  Values in $mm  |  Updated by Python"
    title.font = _font(bold=True, size=12, color=WHITE)
    title.fill = _fill(DARK_BLUE)
    title.alignment = _align(horizontal="center")
    ws.row_dimensions[1].height = 24

    cols = [
        ("Year",                       "A", 10),
        ("Revenue ($mm)",              "B", 16),
        ("EBITDA ($mm)",               "C", 16),
        ("EBIT ($mm)",                 "D", 16),
        ("Net Income ($mm)",           "E", 16),
        ("Tax Expense ($mm)",          "F", 16),
        ("D&A ($mm)",                  "G", 14),
        ("Op. Cash Flow ($mm)",        "H", 18),
        ("Capex ($mm)",                "I", 14),
        ("Chg. Op. Assets ($mm)",      "J", 18),
        ("Chg. Op. Liabilities ($mm)", "K", 20),
        ("Working Capital Chg ($mm)",  "L", 20),
        ("FCF ($mm)",                  "M", 14),
        ("EBIT Margin",                "N", 12),
    ]

    for i, (label, col, width) in enumerate(cols, 1):
        _header_cell(ws, 2, i, label, bg=MID_BLUE)
        ws.column_dimensions[col].width = width

    # Sample AAPL-like historical data (will be replaced by Python refresh)
    # Columns: year, revenue, ebitda, ebit, net_income, tax_expense, da,
    # operating_cashflow, capex, change_operating_assets,
    # change_operating_liabilities, working_capital_change, fcf, ebit_margin
    sample_data = [
        (2019, 260174, 76954, 63930, 55256, 10481, 12547, 69391, 10495, 4000, 2000, 2000, 58896, 0.246),
        (2020, 274515, 77344, 66288, 57411, 9680,  11056, 80674, 7309,  4200, 2100, 2100, 73365, 0.242),
        (2021, 365817, 120233,108949, 94680,14527, 11284,104038, 11085, 4500, 2200, 2300, 92953, 0.298),
        (2022, 394328, 130541,119437, 99803,19300, 11104,122151, 10708, 4800, 2400, 2400,111443, 0.303),
        (2023, 383285, 123210,114301, 96995,29749, 11519,113000, 10959, 5000, 2500, 2500,102041, 0.298),
    ]

    for r_idx, row_data in enumerate(sample_data, 3):
        for c_idx, val in enumerate(row_data, 1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = _font(color=INPUT_BLUE if c_idx == 1 else FORMULA_BLACK)
            cell.alignment = _align(horizontal="right" if c_idx > 1 else "center")
            if c_idx == 1:
                cell.number_format = FMT_YEAR
            elif c_idx == 14:  # EBIT Margin column
                cell.number_format = FMT_PCT
            else:
                cell.number_format = FMT_CURRENCY
            # No manual fill here — the Excel Table's showRowStripes
            # handles alternating banding for any number of rows,
            # including the 20-year real data that replaces this sample.
            # Manual fills on only the 5 sample rows caused inconsistent
            # banding after excel_writer.py wrote the real data.

    # Convert to Excel Table — spans all 14 columns (A:N) to match the
    # actual transform_data() output schema.
    table = Table(
        displayName="HistoricalData",
        ref=f"A2:N{2 + len(sample_data)}"
    )
    style = TableStyleInfo(
        name="TableStyleMedium2", showFirstColumn=False,
        showLastColumn=False, showRowStripes=True, showColumnStripes=False
    )
    table.tableStyleInfo = style
    ws.add_table(table)

    # Source note — positioned dynamically below the sample data so it
    # doesn't collide with real data once Python writes more rows than
    # the 5-row sample (Alpha Vantage's free tier can return up to ~20
    # years of annual history, not just the ~5 originally assumed).
    note_row = 2 + len(sample_data) + 2
    ws[f"A{note_row}"] = (
        "Source: Alpha Vantage API | Refreshed by Python automation | "
        "Values in $mm | Table auto-resizes on each Python refresh"
    )
    ws[f"A{note_row}"].font = _font(size=8, color="595959", italic=True)

    print("  ✓ Historical_Data sheet built.")


def build_forecast_sheet(wb: Workbook) -> None:
    """
    Forecast sheet: 5-year projection formulas referencing Inputs sheet.
    Supports Bear / Base / Bull scenario toggle.

    Inputs sheet row layout this function depends on (see
    build_inputs_sheet for the canonical definition):
        B6  = Active Scenario ("Bear"/"Base"/"Bull")
        B10 = Revenue Growth (Base)   B11 = (Bear)   B12 = (Bull)
        B13 = EBITDA Margin (Base)    B14 = (Bear)   B15 = (Bull)
        B16 = EBIT Margin (Base)
        B17 = Tax Rate
        B31 = Capex % of Revenue
        B32 = D&A % of Revenue
        B33 = Working Capital % of Revenue
    """
    ws = wb.create_sheet("Forecast")
    ws.sheet_properties.tabColor = "7030A0"

    ws.merge_cells("A1:H1")
    title = ws["A1"]
    title.value = "📈  FINANCIAL FORECAST  |  Values in $mm  |  Scenario driven"
    title.font = _font(bold=True, size=12, color=WHITE)
    title.fill = _fill(DARK_BLUE)
    title.alignment = _align(horizontal="center")
    ws.row_dimensions[1].height = 24

    # Active scenario display
    ws["A2"] = "Active Scenario:"
    ws["A2"].font = _font(bold=True)
    ws["B2"] = "=Inputs!B6"
    ws["B2"].font = _font(bold=True, color=LINK_GREEN)

    # Column headers: Year 1-5
    years_row = 3
    col_labels = ["Metric", "FY+1", "FY+2", "FY+3", "FY+4", "FY+5", "CAGR", "Units"]
    for c, lbl in enumerate(col_labels, 1):
        _header_cell(ws, years_row, c, lbl, bg=MID_BLUE)

    ws.column_dimensions["A"].width = 32
    for col_letter in ["B", "C", "D", "E", "F"]:
        ws.column_dimensions[col_letter].width = 16
    ws.column_dimensions["G"].width = 10
    ws.column_dimensions["H"].width = 8

    def scenario_choose(bear_cell, base_cell, bull_cell):
        """
        Builds a CHOOSE(MATCH(...)) formula fragment (no leading '=')
        that picks the Bear/Base/Bull value based on Inputs!$B$6.
        Returned WITHOUT a leading '=' since this is always used as a
        sub-expression inside a larger formula — concatenating two
        '='-prefixed strings is what caused the original #VALUE!
        errors (e.g. "=(F6/=IFERROR(...))").
        """
        return (
            f'CHOOSE(MATCH(Inputs!$B$6,{{"Bear","Base","Bull"}},0),'
            f'Inputs!{bear_cell},Inputs!{base_cell},Inputs!{bull_cell})'
        )

    # Historical base revenue (last year of Historical_Data col B).
    # Stored WITHOUT a leading '=' for the same reason as above — it's
    # always embedded inside another formula, never used standalone.
    BASE_REV_EXPR = (
        "IFERROR(INDEX(Historical_Data!$B:$B,"
        "COUNTA(Historical_Data!$B:$B)),0)"
    )

    # ---- Revenue section ----
    _section_row(ws, 4, 8, "Revenue")

    ws.cell(row=5, column=1).value = "Revenue Growth Rate"
    ws.cell(row=5, column=1).font = _font()

    # Populate B5:F5 with the active scenario growth rate so the row
    # is not blank — previously the label was written but no values
    # were added, leaving the row empty in the output workbook.
    growth_expr = scenario_choose("$B$11", "$B$10", "$B$12")
    for yr in range(1, 6):
        _formula_cell(ws, 5, yr + 1,
                      f'={growth_expr}', num_format=FMT_PCT)

    ws.cell(row=6, column=1).value = "Revenue ($mm)"
    ws.cell(row=6, column=1).font = _font(bold=True)

    growth_expr = scenario_choose("$B$11", "$B$10", "$B$12")  # Bear, Base, Bull

    for yr in range(1, 6):
        col = yr + 1
        if yr == 1:
            formula = f'={BASE_REV_EXPR}*(1+{growth_expr})'
        else:
            prev_col = get_column_letter(col - 1)
            formula = f'={prev_col}6*(1+{growth_expr})'
        _formula_cell(ws, 6, col, formula, num_format=FMT_CURRENCY)

    # CAGR over the 5-year forecast vs. the historical base year
    _formula_cell(
        ws, 6, 7,
        f'=IFERROR((F6/{BASE_REV_EXPR})^(1/5)-1,"-")',
        num_format=FMT_PCT,
    )
    ws.cell(row=6, column=8).value = "$mm"

    # ---- Profitability ----
    _section_row(ws, 7, 8, "Profitability")

    ebitda_margin_expr = scenario_choose("$B$14", "$B$13", "$B$15")  # Bear, Base, Bull
    ebit_margin_expr = scenario_choose("$B$16", "$B$16", "$B$16")    # same across scenarios

    # EBITDA row
    ws.cell(row=8, column=1).value = "EBITDA ($mm)"
    ws.cell(row=8, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        rev_cell = f"{get_column_letter(col)}6"
        formula = f'={rev_cell}*{ebitda_margin_expr}'
        _formula_cell(ws, 8, col, formula, num_format=FMT_CURRENCY)
    ws.cell(row=8, column=8).value = "$mm"

    # EBIT row
    ws.cell(row=9, column=1).value = "EBIT ($mm)"
    ws.cell(row=9, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        rev_cell = f"{get_column_letter(col)}6"
        formula = f'={rev_cell}*{ebit_margin_expr}'
        _formula_cell(ws, 9, col, formula, num_format=FMT_CURRENCY)
    ws.cell(row=9, column=8).value = "$mm"

    # NOPAT = EBIT * (1 - Tax Rate). Tax Rate lives at Inputs!$B$17.
    ws.cell(row=10, column=1).value = "NOPAT ($mm)"
    ws.cell(row=10, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        ebit_cell = f"{get_column_letter(col)}9"
        formula = f'={ebit_cell}*(1-Inputs!$B$17)'
        _formula_cell(ws, 10, col, formula, num_format=FMT_CURRENCY)
    ws.cell(row=10, column=8).value = "$mm"

    # Net Income ≈ NOPAT (simplified; adjust for interest if needed)
    ws.cell(row=11, column=1).value = "Net Income ($mm)"
    ws.cell(row=11, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        formula = f'={get_column_letter(col)}10'
        _formula_cell(ws, 11, col, formula, num_format=FMT_CURRENCY)
    ws.cell(row=11, column=8).value = "$mm"

    # ---- Cash Flow ----
    _section_row(ws, 12, 8, "Cash Flow")

    # D&A — Inputs!$B$32
    ws.cell(row=13, column=1).value = "D&A ($mm)"
    ws.cell(row=13, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        formula = f'={get_column_letter(col)}6*Inputs!$B$32'
        _formula_cell(ws, 13, col, formula, num_format=FMT_CURRENCY)
    ws.cell(row=13, column=8).value = "$mm"

    # Capex — Inputs!$B$31
    ws.cell(row=14, column=1).value = "Capex ($mm)"
    ws.cell(row=14, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        formula = f'={get_column_letter(col)}6*Inputs!$B$31'
        _formula_cell(ws, 14, col, formula, num_format=FMT_CURRENCY)
    ws.cell(row=14, column=8).value = "$mm"

    # Working Capital — Inputs!$B$33
    ws.cell(row=15, column=1).value = "Working Capital Chg ($mm)"
    ws.cell(row=15, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        formula = f'={get_column_letter(col)}6*Inputs!$B$33'
        _formula_cell(ws, 15, col, formula, num_format=FMT_CURRENCY)
    ws.cell(row=15, column=8).value = "$mm"

    # FCF = NOPAT + D&A - Capex - Working Capital Change
    ws.cell(row=16, column=1).value = "Free Cash Flow ($mm)"
    ws.cell(row=16, column=1).font = _font(bold=True)
    for yr in range(1, 6):
        col = yr + 1
        cl = get_column_letter(col)
        formula = f'={cl}10+{cl}13-{cl}14-{cl}15'
        _formula_cell(ws, 16, col, formula, num_format=FMT_CURRENCY)
        ws.cell(row=16, column=col).font = _font(bold=True, color=FORMULA_BLACK)
    ws.cell(row=16, column=8).value = "$mm"

    # ---- FCF margin ----
    ws.cell(row=17, column=1).value = "FCF Margin"
    ws.cell(row=17, column=1).font = _font(italic=True)
    for yr in range(1, 6):
        col = yr + 1
        cl = get_column_letter(col)
        _formula_cell(ws, 17, col,
            f'=IFERROR({cl}16/{cl}6,"-")', num_format=FMT_PCT)

    print("  ✓ Forecast sheet built.")


def build_valuation_sheet(wb: Workbook) -> None:
    """
    Valuation sheet: DCF model with WACC build-up, PV of FCFs,
    terminal value, enterprise value, equity value, and per-share value.
    """
    ws = wb.create_sheet("Valuation")
    ws.sheet_properties.tabColor = "C9A227"

    ws.merge_cells("A1:F1")
    ws["A1"].value = "💰  DCF VALUATION  |  Values in $mm  |  Base Case"
    ws["A1"].font = _font(bold=True, size=12, color=WHITE)
    ws["A1"].fill = _fill(DARK_BLUE)
    ws["A1"].alignment = _align(horizontal="center")
    ws.row_dimensions[1].height = 24

    ws.column_dimensions["A"].width = 35
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 16
    ws.column_dimensions["F"].width = 16

    # ---- WACC Build-Up ----
    # Inputs sheet refs used here:
    #   B17 = Tax Rate, B23 = Cost of Equity, B24 = Cost of Debt (pre-tax)
    #   B25 = Net Debt, B26 = Shares Outstanding
    _section_row(ws, 2, 6, "WACC Build-Up")
    for c, h in enumerate(["Component", "Value", "Weight", "Weighted Cost", "", ""], 1):
        _header_cell(ws, 3, c, h, bg=MID_BLUE)

    wacc_items = [
        ("Cost of Equity",     "=Inputs!$B$23", "=Inputs!$B$26/(Inputs!$B$26+Inputs!$B$25)",
         "=B4*C4"),
        ("Cost of Debt (AT)",  "=Inputs!$B$24*(1-Inputs!$B$17)",
         "=Inputs!$B$25/(Inputs!$B$26+Inputs!$B$25)", "=B5*C5"),
        ("WACC",               "=D4+D5",      "",   ""),
    ]
    for i, (label, val, wt, wc) in enumerate(wacc_items, 4):
        ws.cell(row=i, column=1).value = label
        ws.cell(row=i, column=1).font = _font(bold=(label == "WACC"))
        _formula_cell(ws, i, 2, val, num_format=FMT_PCT)
        if wt:
            _formula_cell(ws, i, 3, wt, num_format=FMT_PCT)
        if wc:
            _formula_cell(ws, i, 4, wc, num_format=FMT_PCT)

    # ---- DCF Schedule ----
    _section_row(ws, 8, 6, "DCF Schedule")
    dcf_headers = ["", "Year 1", "Year 2", "Year 3", "Year 4", "Year 5"]
    for c, h in enumerate(dcf_headers, 1):
        _header_cell(ws, 9, c, h, bg=MID_BLUE)

    # FCF from Forecast sheet (Forecast row 16, columns B-F = years 1-5)
    ws.cell(row=10, column=1).value = "Free Cash Flow ($mm)"
    ws.cell(row=10, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        forecast_col = get_column_letter(col)  # Forecast B-F align with Valuation B-F
        formula = f'=Forecast!{forecast_col}16'
        _link_cell(ws, 10, col, formula, num_format=FMT_CURRENCY)

    # Discount factor = 1/(1+WACC)^year, WACC lives at $B$6 on this sheet
    ws.cell(row=11, column=1).value = "Discount Factor"
    ws.cell(row=11, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        _formula_cell(ws, 11, col,
            f'=1/(1+$B$6)^{yr}', num_format='0.0000')

    # PV of FCF
    ws.cell(row=12, column=1).value = "PV of FCF ($mm)"
    ws.cell(row=12, column=1).font = _font()
    for yr in range(1, 6):
        col = yr + 1
        cl = get_column_letter(col)
        _formula_cell(ws, 12, col,
            f'={cl}10*{cl}11', num_format=FMT_CURRENCY)

    # ---- Summary Bridge ----
    # Inputs refs: B22 = Terminal Growth Rate, B25 = Net Debt,
    #              B26 = Shares Outstanding, B27 = Current Share Price
    _section_row(ws, 14, 6, "Valuation Bridge")

    bridge = [
        ("Sum of PV FCFs ($mm)",         15, "=SUM(B12:F12)"),
        ("Terminal Value ($mm)",         16,
            '=F10*(1+Inputs!$B$22)/(B6-Inputs!$B$22)'),
        ("PV of Terminal Value ($mm)",   17, '=B16/(1+B6)^5'),
        ("Enterprise Value ($mm)",       18, "=B15+B17"),
        ("(-) Net Debt ($mm)",           19, "=Inputs!$B$25"),
        ("Equity Value ($mm)",           20, "=B18-B19"),
        ("Shares Outstanding (mm)",      21, "=Inputs!$B$26"),
        ("Intrinsic Value Per Share ($)",22, "=B20/B21"),
        ("Current Share Price ($)",      23, "=Inputs!$B$27"),
        ("Premium / (Discount) to MV",   24, "=(B22/B23)-1"),
    ]

    for label, row, formula in bridge:
        ws.cell(row=row, column=1).value = label
        bold = row in [18, 20, 22]
        ws.cell(row=row, column=1).font = _font(bold=bold)
        fmt = FMT_CURRENCY if "$mm" in label or "Value" in label else (
              FMT_PCT if "Premium" in label else
              "#,##0.00" if "Share" in label or "Price" in label else
              FMT_INTEGER)
        _formula_cell(ws, row, 2, formula, num_format=fmt)
        if bold:
            ws.cell(row=row, column=2).font = _font(bold=True, color=FORMULA_BLACK)
            ws.cell(row=row, column=2).fill = _fill(LIGHT_BLUE)

    # Named ranges for Python write-back (xlwings)
    named_ranges = {
        "PV_FCF_Sum":            "Valuation!$B$15",
        "Terminal_Value":        "Valuation!$B$16",
        "PV_Terminal_Value":     "Valuation!$B$17",
        "Enterprise_Value":      "Valuation!$B$18",
        "Equity_Value":          "Valuation!$B$20",
        "Intrinsic_Value_Share": "Valuation!$B$22",
    }
    for name, ref in named_ranges.items():
        wb.defined_names[name] = openpyxl.workbook.defined_name.DefinedName(
            name, attr_text=ref
        )

    print("  ✓ Valuation sheet built.")


def build_assumptions_sheet(wb: Workbook) -> None:
    """
    Assumptions sheet: documents all model assumptions and data sources.
    """
    ws = wb.create_sheet("Assumptions")
    ws.sheet_properties.tabColor = "595959"

    ws.merge_cells("A1:E1")
    ws["A1"].value = "📋  MODEL ASSUMPTIONS & DOCUMENTATION"
    ws["A1"].font = _font(bold=True, size=12, color=WHITE)
    ws["A1"].fill = _fill(DARK_BLUE)
    ws["A1"].alignment = _align(horizontal="center")
    ws.row_dimensions[1].height = 24

    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 16
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 16
    ws.column_dimensions["E"].width = 40

    for c, h in enumerate(["Assumption", "Bear", "Base", "Bull", "Source / Rationale"], 1):
        _header_cell(ws, 3, c, h, bg=MID_BLUE)

    assumptions_data = [
        ("Revenue Growth Rate",   "4.0%",  "8.0%",  "12.0%", "Company guidance + analyst consensus"),
        ("EBITDA Margin",         "20.0%", "25.0%", "30.0%", "5-yr historical avg; gross margin expansion thesis"),
        ("EBIT Margin",           "15.0%", "20.0%", "25.0%", "EBITDA less D&A assumption"),
        ("Tax Rate",              "21.0%", "21.0%", "21.0%", "US federal statutory rate"),
        ("Capex % Revenue",       "6.0%",  "5.0%",  "4.0%",  "Historical capex intensity + mgmt guidance"),
        ("D&A % Revenue",         "4.0%",  "4.0%",  "4.0%",  "Based on PP&E / useful life estimates"),
        ("Working Capital % Rev", "2.0%",  "1.5%",  "1.0%",  "Days sales / payables analysis"),
        ("WACC",                  "11.0%", "10.0%", "9.0%",  "CAPM + capital structure; see Valuation sheet"),
        ("Terminal Growth Rate",  "2.0%",  "2.5%",  "3.0%",  "Long-run nominal GDP growth estimate"),
        ("Net Debt ($mm)",        "Manual","Manual","Manual", "Source: Balance Sheet / Finnhub API"),
        ("Shares Outstanding",    "Manual","Manual","Manual", "Source: Finnhub company profile API"),
    ]

    for i, row in enumerate(assumptions_data, 4):
        is_alt = (i % 2 == 0)
        for c, val in enumerate(row, 1):
            cell = ws.cell(row=i, column=c, value=val)
            cell.font = _font()
            cell.alignment = _align(
                horizontal="right" if c in [2, 3, 4] else "left",
                wrap=(c == 5)
            )
            if is_alt:
                cell.fill = _fill(LIGHT_BLUE)

    # Colour legend
    _section_row(ws, 17, 5, "Colour Coding Convention")
    legend = [
        ("Blue text",   "Hardcoded inputs — user-editable"),
        ("Black text",  "Formula calculations — do not edit"),
        ("Green text",  "Cross-sheet links — do not edit"),
        ("Red text",    "External file links"),
    ]
    colors = [INPUT_BLUE, FORMULA_BLACK, LINK_GREEN, WARN_RED]
    for i, ((color_name, desc), color) in enumerate(zip(legend, colors), 18):
        ws.cell(row=i, column=1).value = color_name
        ws.cell(row=i, column=1).font = _font(bold=True, color=color)
        ws.cell(row=i, column=2).value = desc
        ws.cell(row=i, column=2).font = _font()
        ws.merge_cells(f"B{i}:E{i}")

    print("  ✓ Assumptions sheet built.")


def build_dashboard_sheet(wb: Workbook) -> None:
    """
    Dashboard sheet: KPI summary, revenue/EBITDA/FCF charts,
    valuation waterfall summary, and sensitivity table.
    """
    ws = wb.create_sheet("Dashboard")
    ws.sheet_properties.tabColor = "C00000"

    # Title banner
    ws.merge_cells("A1:L1")
    ws["A1"].value = "📊  EXECUTIVE DASHBOARD  |  Automated Financial Modelling Platform"
    ws["A1"].font = _font(bold=True, size=14, color=WHITE)
    ws["A1"].fill = _fill(DARK_BLUE)
    ws["A1"].alignment = _align(horizontal="center")
    ws.row_dimensions[1].height = 32

    ws.column_dimensions["A"].width = 28
    for col in "BCDEFGHIJKL":
        ws.column_dimensions[col].width = 14

    # ---- KPI Cards row ----
    _section_row(ws, 2, 12, "Key Value Indicators")

    kpis = [
        ("Enterprise Value",      "=Valuation!B18",  "$mm"),
        ("Equity Value",          "=Valuation!B20",  "$mm"),
        ("Intrinsic Value/Share", "=Valuation!B22",  "$"),
        ("Current Price",         "=Inputs!B27",     "$"),
        ("Premium / Discount",    "=Valuation!B24",  "%"),
        ("WACC",                  "=Valuation!B6",   "%"),
    ]

    kpi_cols = [1, 3, 5, 7, 9, 11]
    for (label, formula, unit), col in zip(kpis, kpi_cols):
        # KPI label
        label_cell = ws.cell(row=3, column=col, value=label)
        label_cell.font = _font(bold=True, size=9, color=WHITE)
        label_cell.fill = _fill(MID_BLUE)
        label_cell.alignment = _align(horizontal="center")
        ws.merge_cells(
            start_row=3, start_column=col, end_row=3, end_column=col + 1
        )

        # KPI value
        fmt = FMT_PCT if unit == "%" else ("#,##0.00" if unit == "$" else FMT_CURRENCY)
        value_cell = ws.cell(row=4, column=col, value=formula)
        value_cell.font = _font(bold=True, size=16, color=DARK_BLUE)
        value_cell.alignment = _align(horizontal="center")
        value_cell.number_format = fmt
        ws.merge_cells(
            start_row=4, start_column=col, end_row=4, end_column=col + 1
        )
        ws.row_dimensions[4].height = 32

        # Unit label
        unit_cell = ws.cell(row=5, column=col, value=unit)
        unit_cell.font = _font(size=8, color="595959")
        unit_cell.alignment = _align(horizontal="center")
        ws.merge_cells(
            start_row=5, start_column=col, end_row=5, end_column=col + 1
        )

    # ---- DCF Waterfall Summary ----
    _section_row(ws, 7, 12, "Valuation Bridge Summary ($mm)")
    bridge_data = [
        ("PV of Forecast FCFs",   "=Valuation!B15"),
        ("PV of Terminal Value",  "=Valuation!B17"),
        ("Enterprise Value",      "=Valuation!B18"),
        ("Less: Net Debt",        "=Valuation!B19"),
        ("Equity Value",          "=Valuation!B20"),
    ]
    for c, (label, formula) in enumerate(bridge_data, 1):
        ws.cell(row=8, column=c).value = label
        ws.cell(row=8, column=c).font = _font(bold=True, size=9, color=MID_BLUE)
        ws.cell(row=8, column=c).alignment = _align(horizontal="center")
        val_cell = ws.cell(row=9, column=c, value=formula)
        val_cell.number_format = FMT_CURRENCY
        val_cell.font = _font(bold=True, size=11)
        val_cell.alignment = _align(horizontal="center")
        ws.row_dimensions[9].height = 24

    # ---- Sensitivity Table ----
    # Section starts at row 37 — deliberately spaced well below the
    # charts (anchored at row 11, ~8cm tall, ending around row 26-27)
    # to leave a clear visual gap and avoid the chart-vs-table overlap
    # that occurred when this section started at row 32.
    SENS_HEADER_ROW = 37
    SENS_TG_ROW = 38
    SENS_DATA_START_ROW = 39

    _section_row(ws, SENS_HEADER_ROW, 12, "Sensitivity Analysis: Intrinsic Value Per Share ($)")

    ws.cell(row=SENS_TG_ROW, column=1).value = "WACC \\ Terminal Growth"
    ws.cell(row=SENS_TG_ROW, column=1).font = _font(bold=True, size=9)

    tg_rates  = [0.015, 0.020, 0.025, 0.030, 0.035]
    wacc_rates = [0.08,  0.09,  0.10,  0.11,  0.12]

    # Column headers (TG rates)
    for c, tg in enumerate(tg_rates, 2):
        cell = ws.cell(row=SENS_TG_ROW, column=c, value=tg)
        cell.number_format = FMT_PCT
        cell.font = _font(bold=True, size=9, color=WHITE)
        cell.fill = _fill(MID_BLUE)
        cell.alignment = _align(horizontal="center")

    # Row headers + sensitivity formulas
    for r, wacc in enumerate(wacc_rates, SENS_DATA_START_ROW):
        ws.cell(row=r, column=1).value = wacc
        ws.cell(row=r, column=1).number_format = FMT_PCT
        ws.cell(row=r, column=1).font = _font(bold=True, size=9, color=WHITE)
        ws.cell(row=r, column=1).fill = _fill(MID_BLUE)

        for c, tg in enumerate(tg_rates, 2):
            # Sensitivity formula: recalculate per-share value for each WACC/TG combo
            # Uses Forecast FCF rows from Forecast sheet
            # Simplified: EV = SUM(FCFn / (1+wacc)^n) + FCF5*(1+tg)/(wacc-tg)/(1+wacc)^5
            #             Equity = EV - NetDebt
            #             Value  = Equity / Shares
            fcf_refs = "+".join(
                [f"Forecast!{get_column_letter(yr+1)}16/(1+{wacc})^{yr}"
                 for yr in range(1, 6)]
            )
            tv_ref = f"Forecast!F16*(1+{tg})/({wacc}-{tg})/(1+{wacc})^5"
            formula = (
                f'=IFERROR(({fcf_refs}+{tv_ref}-Inputs!$B$25)/Inputs!$B$26,"-")'
            )
            cell = ws.cell(row=r, column=c, value=formula)
            cell.number_format = "#,##0.00"
            cell.alignment = _align(horizontal="center")
            is_base = (abs(wacc - 0.10) < 0.001 and abs(tg - 0.025) < 0.001)
            if is_base:
                cell.font = _font(bold=True, color=GOLD)
                cell.fill = _fill(DARK_BLUE)

    # Conditional formatting: green scale on sensitivity table
    sens_last_row = SENS_DATA_START_ROW + len(wacc_rates) - 1
    ws.conditional_formatting.add(
        f"B{SENS_DATA_START_ROW}:F{sens_last_row}",
        ColorScaleRule(
            start_type="min", start_color="F8696B",
            mid_type="percentile", mid_value=50, mid_color="FFEB84",
            end_type="max", end_color="63BE7B",
        )
    )

    print("  ✓ Dashboard sheet built (charts added separately).")


def build_metadata_sheet(wb: Workbook) -> None:
    """
    Hidden Python_Metadata sheet for refresh audit trail.
    Populated by excel_writer.py on each Python run.
    """
    ws = wb.create_sheet("Python_Metadata")
    ws.sheet_state = "hidden"

    headers = ["Field", "Value"]
    for c, h in enumerate(headers, 1):
        _header_cell(ws, 1, c, h, bg=DARK_BLUE)

    rows = [
        ("Last Refresh",      "Not yet refreshed"),
        ("Ticker",            "AAPL"),
        ("Active Scenario",   "Base"),
        ("Model Version",     "v3.0"),
        ("Build Date",        "2025"),
        ("Python Script",     "refresh.py"),
        ("xlwings VBA Macro", "RefreshModel()"),
    ]
    for i, (field, val) in enumerate(rows, 2):
        ws.cell(row=i, column=1).value = field
        ws.cell(row=i, column=1).font = _font(bold=True)
        ws.cell(row=i, column=2).value = val
        ws.cell(row=i, column=2).font = _font()

    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 30

    print("  ✓ Python_Metadata sheet built (hidden).")


def add_charts(wb: Workbook) -> None:
    """
    Adds three charts to the Dashboard:
      1. Revenue Forecast (Bar)   — anchor A11
      2. EBITDA Forecast (Bar)    — anchor D11
      3. Free Cash Flow (Line)    — anchor H11

    Width is calculated from actual column widths so that three
    charts placed side-by-side at columns A, D, H never overlap.

    Key fix: add_data() must use from_rows=True when the Reference
    spans a single row — without it, openpyxl creates one series per
    column (5 separate single-point series) instead of one series
    with 5 data points, which breaks bar clustering and prevents the
    line chart from rendering any line at all.
    """
    ws_dashboard = wb["Dashboard"]
    ws_forecast  = wb["Forecast"]

    # ── Calculate safe chart width from actual column widths ───────
    # Each column's width in openpyxl units → pixels → EMU.
    # Three charts anchored at A, D, H must each fit within the gap
    # to the next anchor without overlapping. Use the smallest gap
    # minus a 0.5 cm safety margin as the chart width.
    MDW = 7  # max digit width in pixels for default font (Calibri 11)

    def col_start_emu(col_letter: str) -> float:
        cols = list("ABCDEFGHIJKL")
        emu = 0.0
        for c in cols:
            if c == col_letter:
                return emu
            w = ws_dashboard.column_dimensions[c].width or (28 if c == "A" else 13)
            px = int(((256 * w + int(128 / MDW)) / 256) * MDW)
            emu += px * 9525
        return emu

    EMU_PER_CM = 360000
    anchors = ["A", "D", "H"]
    starts_cm = [col_start_emu(a) / EMU_PER_CM for a in anchors]
    gaps_cm   = [starts_cm[i + 1] - starts_cm[i] for i in range(len(starts_cm) - 1)]
    CHART_W   = round(min(gaps_cm) - 0.5, 1)   # guaranteed clear of next anchor
    CHART_H   = 8.0

    # Category labels: header row 3 ("FY+1" … "FY+5"), cols B-F
    cats = Reference(ws_forecast, min_col=2, max_col=6, min_row=3, max_row=3)

    def _bar(title: str, data_row: int, anchor: str) -> None:
        ch = BarChart()
        ch.type      = "col"
        ch.title     = title
        ch.style     = 10
        ch.grouping  = "clustered"
        ch.y_axis.title = "$mm"
        ch.x_axis.title = "Forecast Year"
        ch.width  = CHART_W
        ch.height = CHART_H
        # min_col=1 captures the row label (e.g. "Revenue ($mm)") as
        # the series title; titles_from_data=True picks it up;
        # from_rows=True treats the whole row as ONE series of 5
        # data points instead of 5 separate one-point series.
        data = Reference(ws_forecast, min_col=1, max_col=6,
                         min_row=data_row, max_row=data_row)
        ch.add_data(data, titles_from_data=True, from_rows=True)
        ch.set_categories(cats)
        ws_dashboard.add_chart(ch, anchor)

    def _line(title: str, data_row: int, anchor: str) -> None:
        ch = LineChart()
        ch.title     = title
        ch.style     = 10
        ch.y_axis.title = "$mm"
        ch.x_axis.title = "Forecast Year"
        ch.width  = CHART_W
        ch.height = CHART_H
        data = Reference(ws_forecast, min_col=1, max_col=6,
                         min_row=data_row, max_row=data_row)
        ch.add_data(data, titles_from_data=True, from_rows=True)
        ch.set_categories(cats)
        ws_dashboard.add_chart(ch, anchor)

    _bar( "Revenue Forecast ($mm)",      6,  "A11")
    _bar( "EBITDA Forecast ($mm)",       8,  "D11")
    _line("Free Cash Flow Forecast ($mm)", 16, "H11")

    print(f"  ✓ Charts added to Dashboard "
          f"(width={CHART_W}cm at A11/D11/H11, gaps: "
          f"{gaps_cm[0]:.1f}cm / {gaps_cm[1]:.1f}cm).")


def add_vba_refresh_instructions(wb: Workbook) -> None:
    """
    Adds a 'RefreshModel' instructions sheet for the VBA button.
    (Actual button must be added in Excel; VBA code provided here.)
    """
    ws = wb.create_sheet("VBA_Setup")
    ws.sheet_state = "hidden"

    ws["A1"] = "VBA MACRO FOR REFRESH BUTTON"
    ws["A1"].font = _font(bold=True, size=12)

    vba_code = """
Sub RefreshModel()
    '
    ' RefreshModel — calls Python refresh pipeline via xlwings
    ' Assign this macro to a Button shape on the Dashboard sheet
    '
    Dim result As String
    
    Application.StatusBar = "Refreshing financial model..."
    Application.ScreenUpdating = False
    
    On Error GoTo ErrorHandler
    
    ' Execute Python refresh script
    RunPython ("import sys; sys.path.insert(0, 'scripts'); " & _
               "import refresh; refresh.xlwings_refresh()")
    
    Application.ScreenUpdating = True
    Application.StatusBar = False
    
    MsgBox "Model refreshed successfully! " & Format(Now, "hh:mm:ss"), _
           vbInformation, "Refresh Complete"
    Exit Sub
    
ErrorHandler:
    Application.ScreenUpdating = True
    Application.StatusBar = False
    MsgBox "Refresh failed: " & Err.Description, vbCritical, "Error"
End Sub
"""
    ws["A2"] = "Paste the following VBA code into a Module (Alt+F11 → Insert → Module):"
    ws["A3"] = vba_code
    ws["A3"].alignment = _align(wrap=True)
    ws.row_dimensions[3].height = 200
    ws.column_dimensions["A"].width = 80

    print("  ✓ VBA setup instructions sheet built (hidden).")


def build_workbook(output_path: str) -> None:
    """
    Master function: builds the complete v3.0 financial model workbook.

    Args:
        output_path: Where to save the .xlsx file.
    """
    print("\n" + "=" * 60)
    print("  Building Financial Model v3.0")
    print("=" * 60)

    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Build each sheet in logical order
    build_inputs_sheet(wb)
    build_historical_sheet(wb)
    build_forecast_sheet(wb)
    build_valuation_sheet(wb)
    build_assumptions_sheet(wb)
    build_dashboard_sheet(wb)
    build_metadata_sheet(wb)
    add_vba_refresh_instructions(wb)
    add_charts(wb)

    # Set Dashboard as the default active sheet
    wb.active = wb["Dashboard"]

    wb.save(output_path)
    print(f"\n✅ Workbook saved: {output_path}")
    print("=" * 60)


if __name__ == "__main__":
    build_workbook("excel/financial_model.xlsx")
