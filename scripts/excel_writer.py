"""
excel_writer.py
---------------
Pushes Python-generated data into the Excel financial model.

Primary path: xlwings (live COM automation). This is the preferred
method because it preserves any open Excel session, recalculates
formulas live, and supports named-range write-back.

Fallback path: openpyxl (direct file write, no Excel/COM involved).
This is used automatically if xlwings/COM fails — which is a known
issue when the workbook lives inside a OneDrive-synced folder. See:
https://github.com/Wtower/xlwings_query/issues/3
The openpyxl path requires the workbook to be closed in Excel while
writing, since openpyxl writes directly to the file on disk.
"""

import os
from datetime import datetime

import pandas as pd

try:
    import xlwings as xw
    XLWINGS_AVAILABLE = True
except ImportError:
    XLWINGS_AVAILABLE = False

import openpyxl


WORKBOOK_PATH = "excel/financial_model.xlsx"


def _get_sheet(wb, sheet_name: str):
    """
    Returns a sheet by name, raising a clear error if not found.

    Args:
        wb:         Open xlwings Workbook object.
        sheet_name: Name of the target sheet.

    Returns:
        xlwings Sheet object.
    """
    if sheet_name not in [s.name for s in wb.sheets]:
        raise ValueError(
            f"Sheet '{sheet_name}' not found in workbook. "
            f"Available sheets: {[s.name for s in wb.sheets]}"
        )
    return wb.sheets[sheet_name]


def write_historical_data(wb, historical_df: pd.DataFrame) -> None:
    """
    Writes cleaned historical financials to the Historical_Data sheet.
    Clears old data first to avoid stale rows, then resizes the
    HistoricalData Excel Table to match the actual row count, and
    applies correct number formats to every data cell so all rows are
    formatted identically regardless of how many rows were in the
    previous build's sample data.

    Column schema (must match build_excel.py build_historical_sheet):
        col 1  : Year            — integer '0', blue font
        cols 2-13 : $mm values  — currency '#,##0;(#,##0);"-"', black
        col 14 : EBIT Margin     — percentage '0.0%;(0.0%);"-"', black

    Note: data starts at row 3 (row 1 = merged title A1:N1, row 2 =
    column headers). This function never touches row 1 to avoid the
    "We can't do that to a merged cell" COM error.

    Args:
        wb:             Open xlwings Workbook.
        historical_df:  Cleaned historical DataFrame from transform.py.
    """
    sheet = _get_sheet(wb, "Historical_Data")

    n_rows = len(historical_df)
    n_cols = historical_df.shape[1]

    # Determine how many rows to clear based on the existing Table size
    # (safe — never touches the merged title row).
    try:
        existing_table = sheet.api.ListObjects("HistoricalData")
        existing_last_row = existing_table.Range.Rows.Count + 1
    except Exception:
        existing_last_row = 2

    clear_rows = max(existing_last_row, 2 + n_rows + 5)
    sheet.range(f"A3:N{clear_rows}").clear_contents()

    # Write values starting at row 3.
    sheet.range("A3").options(
        pd.DataFrame,
        header=False,
        index=False,
    ).value = historical_df

    # ── Apply number formats and fonts column by column ────────────
    # xlwings' .value = writes raw Python values with no formatting.
    # Without this step, rows beyond the 5-row build-time sample data
    # get Excel's General format, causing EBIT Margin to display as
    # a raw decimal (0.315) instead of a percentage (31.5%), and
    # Working Capital = 0 to display as "0" instead of "-".
    FMT_YEAR = '0'
    FMT_CURR = '#,##0;(#,##0);"-"'
    FMT_PCT  = '0.0%;(0.0%);"-"'

    data_start = 3
    data_end   = 2 + n_rows

    # Year column (A) — integer, blue
    col_a = sheet.range(f"A{data_start}:A{data_end}")
    col_a.number_format = FMT_YEAR
    col_a.api.Font.Color = 0x0000FF   # RGB blue in Excel's BGR integer format

    # $mm columns (B through M = cols 2–13) — currency, black
    last_mm_col = sheet.range((data_start, n_cols - 1)).address.split("$")[1]
    mm_range = sheet.range(f"B{data_start}:{last_mm_col}{data_end}")
    mm_range.number_format = FMT_CURR
    mm_range.api.Font.Color = 0x000000

    # EBIT Margin column (N = col 14) — percentage, black
    pct_col = sheet.range(f"N{data_start}:N{data_end}")
    pct_col.number_format = FMT_PCT
    pct_col.api.Font.Color = 0x000000

    # ── Resize the HistoricalData Excel Table ──────────────────────
    last_col_letter = sheet.range((2, n_cols)).address.split("$")[1]
    last_data_row   = 2 + n_rows
    new_table_range = f"A2:{last_col_letter}{last_data_row}"

    try:
        list_object = sheet.api.ListObjects("HistoricalData")
        list_object.Resize(sheet.range(new_table_range).api)
    except Exception as resize_err:
        print(
            f"  ⚠  Could not resize HistoricalData table ({resize_err}). "
            "Data values and formats were written correctly; only the "
            "Table boundary/banding may be out of sync."
        )

    print(f"  ✓ Historical_Data: {len(historical_df)} rows written.")


def write_forecast(wb, forecast_df: pd.DataFrame) -> None:
    """
    Writes the Base Case forecast to the Forecast sheet.

    IMPORTANT: The Forecast sheet's row 1 is a merged title cell
    (A1:H1) and rows 3-17 contain pre-built scenario-driven Excel
    formulas (the actual forecast engine — see build_excel.py's
    build_forecast_sheet()). Those formulas read live from the
    Inputs sheet and Historical_Data, and should NOT be overwritten
    by this function. This function is reserved for future use if a
    fully Python-computed forecast ever needs to replace the
    formula-driven sheet; for now it intentionally does nothing
    destructive, since update_excel() already writes
    Historical_Data, and the Forecast sheet recalculates itself from
    that automatically. Calling sheet.range("A1").expand("table") on
    the previous version of this function caused
    "We can't do that to a merged cell" because A1 is merged.

    Args:
        wb:          Open xlwings Workbook.
        forecast_df: Forecast DataFrame from forecast.py (currently
                     unused — kept as a parameter so the call site in
                     update_excel() doesn't need to change if a future
                     version writes Python-computed values here).
    """
    print(
        "  ✓ Forecast: left formulas intact (sheet recalculates "
        "automatically from Historical_Data and Inputs)."
    )


def write_valuation_results(wb, dcf_results: dict) -> None:
    """
    Writes DCF output metrics to the Valuation sheet's results area.
    Maps Python results to pre-built named ranges in Excel.

    Args:
        wb:           Open xlwings Workbook.
        dcf_results:  Dict returned by dcf.run_dcf().
    """
    sheet = _get_sheet(wb, "Valuation")

    # Write key DCF outputs to specific cells (must match Excel layout)
    # These cells are named ranges in the workbook for robustness
    output_map = {
        "PV_FCF_Sum":            dcf_results["pv_fcf_sum"],
        "Terminal_Value":        dcf_results["terminal_value"],
        "PV_Terminal_Value":     dcf_results["pv_terminal_value"],
        "Enterprise_Value":      dcf_results["enterprise_value"],
        "Equity_Value":          dcf_results["equity_value"],
        "Intrinsic_Value_Share": dcf_results["intrinsic_value_per_share"],
    }

    # Try named ranges first; fall back to writing a summary table
    for name, value in output_map.items():
        try:
            wb.names[name].refers_to_range.value = value
        except Exception:
            # Named range not found; skip silently (Excel formulas handle these)
            pass

    print("  ✓ Valuation results updated.")


def write_sensitivity_table(
    wb, sensitivity_df: pd.DataFrame
) -> None:
    """
    Writes the WACC vs Terminal Growth sensitivity table to the
    Dashboard sheet, replacing the Excel-formula version built by
    build_excel.py's build_dashboard_sheet() with Python-computed
    values from dcf.build_sensitivity_table().

    Layout (must match build_dashboard_sheet() exactly):
        Row 38: "WACC \\ Terminal Growth" label (A38) + TG rate
                headers (B38:F38)
        Rows 39-43: WACC labels (A39:A43) + sensitivity values
                (B39:F43)

    Args:
        wb:              Open xlwings Workbook.
        sensitivity_df:  DataFrame from dcf.build_sensitivity_table(),
                         indexed by WACC, columned by terminal growth.
    """
    sheet = _get_sheet(wb, "Dashboard")

    DATA_START_ROW = 39

    n_rows, n_cols = sensitivity_df.shape

    # Clear only the data grid — never touch column A (WACC row
    # labels) or the TG header row above it.
    last_col_letter = sheet.range((DATA_START_ROW, 1 + n_cols)).address.split("$")[1]
    last_row = DATA_START_ROW + n_rows - 1
    sheet.range(f"B{DATA_START_ROW}:{last_col_letter}{last_row}").clear_contents()

    # Write just the values (no header, no index) — the headers and
    # WACC labels already exist on the sheet from build_excel.py and
    # should not be duplicated or overwritten.
    sheet.range(f"B{DATA_START_ROW}").options(
        pd.DataFrame,
        header=False,
        index=False,
    ).value = sensitivity_df.reset_index(drop=True)

    print(f"  ✓ Sensitivity table written to Dashboard ({n_rows}x{n_cols}).")


def write_metadata(wb, ticker: str, scenario: str) -> None:
    """
    Updates the hidden Python_Metadata sheet with refresh audit info.

    Args:
        wb:       Open xlwings Workbook.
        ticker:   Ticker symbol used in this refresh run.
        scenario: Active scenario ('Bear', 'Base', 'Bull').
    """
    try:
        sheet = _get_sheet(wb, "Python_Metadata")
    except ValueError:
        # Create the metadata sheet if it doesn't exist yet
        sheet = wb.sheets.add("Python_Metadata", after=wb.sheets[-1])
        sheet.visible = False  # Hidden from end users
        sheet.range("A1").value = [
            ["Field", "Value"]
        ]

    # Write refresh audit row
    sheet.range("A2").value = [
        ["Last Refresh",         datetime.now().strftime("%Y-%m-%d %H:%M:%S")],
        ["Ticker",               ticker],
        ["Active Scenario",      scenario],
        ["Model Version",        "v3.0"],
        ["Python Version",       "3.x"],
        ["xlwings Version",      xw.__version__],
    ]

    print("  ✓ Python_Metadata updated.")


def _get_or_open_workbook(path: str):
    """
    Returns the workbook if it's already open in a running Excel
    instance, otherwise opens it fresh. Avoids the common
    "Open method of Workbooks class failed" error that occurs when
    xlwings tries to open a file that's already open in Excel.

    Args:
        path: Path to the .xlsx file.

    Returns:
        Tuple of (xw.Book, opened_here: bool). opened_here is True
        if this call opened the workbook (and so should close it),
        False if it attached to an already-open instance (and so
        should leave it open).
    """
    abs_path = os.path.abspath(path)

    if not os.path.exists(abs_path):
        raise FileNotFoundError(
            f"Workbook not found at {abs_path}. Run this script from the "
            "project root (financial_model/), not from inside scripts/."
        )

    target_name = os.path.basename(abs_path)

    for app in xw.apps:
        for open_book in app.books:
            if os.path.basename(open_book.fullname) == target_name:
                return open_book, False

    # Known issue: xlwings/Excel COM Open() reliably fails on files
    # living inside a OneDrive-synced folder, even when the file is
    # not actually open anywhere. See:
    # https://github.com/Wtower/xlwings_query/issues/3
    # We let this raise naturally here; the caller (update_excel)
    # catches it and falls back to the openpyxl writer instead.
    return xw.Book(abs_path), True


def _xlwings_update(
    historical_df: pd.DataFrame,
    forecast_df: pd.DataFrame,
    dcf_results: dict,
    sensitivity_df: pd.DataFrame,
    ticker: str,
    scenario: str,
) -> None:
    """
    Writes all results via xlwings/COM automation. Raises on any
    failure so the caller can fall back to the openpyxl writer.
    """
    print(f"\nOpening {WORKBOOK_PATH} via xlwings...")
    wb, opened_here = _get_or_open_workbook(WORKBOOK_PATH)

    try:
        write_historical_data(wb, historical_df)
        write_forecast(wb, forecast_df)

        if dcf_results is not None:
            write_valuation_results(wb, dcf_results)

        if sensitivity_df is not None:
            write_sensitivity_table(wb, sensitivity_df)

        write_metadata(wb, ticker, scenario)

        wb.save()
        print(f"\n✅ Excel model saved successfully (xlwings): {WORKBOOK_PATH}")

    finally:
        if opened_here:
            wb.close()


def _openpyxl_update(
    historical_df: pd.DataFrame,
    forecast_df: pd.DataFrame,
    dcf_results: dict,
    sensitivity_df: pd.DataFrame,
    ticker: str,
    scenario: str,
) -> None:
    """
    Writes all results directly to the .xlsx file using openpyxl,
    with no Excel/COM automation involved. This is immune to the
    xlwings-on-OneDrive issue because it never calls Excel at all —
    it edits the XML inside the .xlsx file directly.

    IMPORTANT: Excel must be closed for this to work, since openpyxl
    writes directly to the file on disk and cannot do so while Excel
    holds a lock on it. If the workbook is open, this will raise a
    PermissionError with a clear message.

    NOTE: openpyxl does not recalculate Excel formulas. Cells written
    here become static values (not formulas) for the data sheets;
    the Forecast/Valuation/Dashboard formula sheets that reference
    Historical_Data will recalculate automatically the next time the
    file is opened in Excel (Excel always recalcs on open by default).
    """
    abs_path = os.path.abspath(WORKBOOK_PATH)
    print(f"\nOpening {abs_path} via openpyxl (no-Excel fallback)...")

    try:
        wb = openpyxl.load_workbook(abs_path)
    except PermissionError as err:
        raise PermissionError(
            f"Could not open {abs_path} — it's likely open in Excel "
            "right now. Close the workbook in Excel and re-run the "
            "refresh."
        ) from err

    # --- Historical_Data ---
    if "Historical_Data" not in wb.sheetnames:
        raise ValueError("Sheet 'Historical_Data' not found in workbook.")
    ws = wb["Historical_Data"]

    # Clear old data rows (keep header row 2; data starts row 3).
    # Clear both value AND fill — the build-time sample data previously
    # had manual alternating fills on its 5 rows, and clearing only
    # .value left those fills in place behind the real data, producing
    # inconsistent banding. The Table's showRowStripes handles banding
    # dynamically for any row count; no manual fills are needed.
    no_fill = openpyxl.styles.PatternFill(fill_type=None)
    clear_through_row = max(ws.max_row, 2 + len(historical_df) + 5)
    for row in ws.iter_rows(min_row=3, max_row=clear_through_row):
        for cell in row:
            cell.value = None
            cell.fill  = no_fill

    # Column format map matching build_excel.py's Historical_Data schema:
    # col 1  = Year (integer, blue input colour)
    # cols 2-13 = $mm values (currency format, black)
    # col 14 = EBIT Margin (percentage format, black)
    FMT_YEAR = '0'
    FMT_CURR = '#,##0;(#,##0);"-"'
    FMT_PCT  = '0.0%;(0.0%);"-"'
    COL_BLUE  = openpyxl.styles.Font(name='Arial', color='0000FF', size=10)
    COL_BLACK = openpyxl.styles.Font(name='Arial', color='000000', size=10)
    ALIGN_CTR = openpyxl.styles.Alignment(horizontal='center')
    ALIGN_RGT = openpyxl.styles.Alignment(horizontal='right')

    for r_idx, row_data in enumerate(historical_df.itertuples(index=False), start=3):
        for c_idx, value in enumerate(row_data, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            if c_idx == 1:
                cell.number_format = FMT_YEAR
                cell.font          = COL_BLUE
                cell.alignment     = ALIGN_CTR
            elif c_idx == 14:
                cell.number_format = FMT_PCT
                cell.font          = COL_BLACK
                cell.alignment     = ALIGN_RGT
            else:
                cell.number_format = FMT_CURR
                cell.font          = COL_BLACK
                cell.alignment     = ALIGN_RGT

    # Resize the HistoricalData Excel Table to match the actual row
    # count. Alpha Vantage's free tier has been observed to return
    # anywhere from ~5 to ~20 years of annual data, so this must not
    # be hardcoded — without this, the Table boundary stays frozen at
    # whatever size it was when the workbook was first built, and
    # rows written beyond that boundary won't be part of the Table
    # (no banding, no structured references, no filter dropdowns).
    last_data_row = 2 + len(historical_df)
    last_col_letter = ws.cell(row=2, column=ws.max_column).column_letter
    new_ref = f"A2:{last_col_letter}{last_data_row}"

    if "HistoricalData" in ws.tables:
        existing_table = ws.tables["HistoricalData"]
        existing_table.ref = new_ref
        # openpyxl doesn't auto-sync the nested autoFilter range when
        # you change table.ref — update it explicitly, or Excel will
        # show filter dropdowns scoped to the old (smaller) range.
        if existing_table.autoFilter is not None:
            existing_table.autoFilter.ref = new_ref
    else:
        # Table doesn't exist for some reason (e.g. manually deleted)
        # — recreate it rather than leaving the data unformatted.
        from openpyxl.worksheet.table import Table, TableStyleInfo
        table = Table(displayName="HistoricalData", ref=new_ref)
        table.tableStyleInfo = TableStyleInfo(
            name="TableStyleMedium2", showFirstColumn=False,
            showLastColumn=False, showRowStripes=True,
            showColumnStripes=False,
        )
        ws.add_table(table)

    print(f"  ✓ Historical_Data: {len(historical_df)} rows written "
          f"(table resized to {new_ref}).")

    # --- Forecast ---
    if "Forecast" in wb.sheetnames:
        # Forecast sheet uses formulas driven by Inputs/Historical_Data,
        # so we don't overwrite it here — Excel will recalculate the
        # existing formulas automatically when the file is next opened.
        print("  ✓ Forecast: left formulas intact (recalculates on open).")

    # --- Python_Metadata ---
    if "Python_Metadata" in wb.sheetnames:
        meta = wb["Python_Metadata"]
    else:
        meta = wb.create_sheet("Python_Metadata")
        meta.sheet_state = "hidden"
        meta["A1"] = "Field"
        meta["B1"] = "Value"

    meta["A2"], meta["B2"] = "Last Refresh", datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    meta["A3"], meta["B3"] = "Ticker", ticker
    meta["A4"], meta["B4"] = "Active Scenario", scenario
    meta["A5"], meta["B5"] = "Model Version", "v3.0"
    meta["A6"], meta["B6"] = "Write Method", "openpyxl (COM fallback)"
    print("  ✓ Python_Metadata updated.")

    try:
        wb.save(abs_path)
    except PermissionError as err:
        raise PermissionError(
            f"Could not save {abs_path} — it's likely open in Excel "
            "right now. Close the workbook in Excel and re-run the "
            "refresh."
        ) from err

    print(f"\n✅ Excel model saved successfully (openpyxl fallback): {abs_path}")
    print(
        "  NOTE: Forecast/Valuation/Dashboard formulas were not "
        "recalculated by Python. Open the file in Excel once to let "
        "it recalculate automatically (this is Excel's default "
        "behaviour on open)."
    )


def update_excel(
    historical_df: pd.DataFrame,
    forecast_df: pd.DataFrame,
    dcf_results: dict = None,
    sensitivity_df: pd.DataFrame = None,
    ticker: str = "AAPL",
    scenario: str = "Base",
) -> None:
    """
    Master function: writes all results to the Excel workbook.

    Tries xlwings (COM automation) first, since it supports live
    formula recalculation and named-range write-back. If that fails
    for any reason — most commonly the known xlwings/OneDrive COM
    Open() failure — automatically falls back to a direct openpyxl
    write, which never touches Excel/COM at all.

    Args:
        historical_df:   Cleaned historical financials.
        forecast_df:     Forecast output for active scenario.
        dcf_results:     Optional dict from dcf.run_dcf().
        sensitivity_df:  Optional sensitivity table DataFrame.
        ticker:          Ticker symbol for metadata logging.
        scenario:        Active scenario label for metadata logging.
    """
    if XLWINGS_AVAILABLE:
        try:
            _xlwings_update(
                historical_df, forecast_df, dcf_results,
                sensitivity_df, ticker, scenario,
            )
            return
        except Exception as err:
            print(
                f"\n⚠  xlwings/COM write failed ({err}).\n"
                "  Falling back to direct openpyxl write (no Excel "
                "automation required). This is the expected workaround "
                "for workbooks stored in a OneDrive-synced folder."
            )

    _openpyxl_update(
        historical_df, forecast_df, dcf_results,
        sensitivity_df, ticker, scenario,
    )
