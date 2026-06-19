"""
refresh.py
----------
Master orchestration script for the Automated Financial Modelling Platform.
Runs the full ETL → Forecast → DCF → Excel pipeline in one command.

Can be triggered:
  - Manually: python scripts/refresh.py
  - From Excel VBA Refresh Button (via xlwings RunPython)
  - By Windows Task Scheduler for automated daily refreshes

Usage:
    python scripts/refresh.py [--ticker AAPL] [--scenario Base]
"""

import argparse
import sys
import os

# Add scripts directory to path so imports resolve from anywhere
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from extract_financials import extract_financials
from transform import transform_data
from forecast import generate_forecast, SCENARIOS
from dcf import run_dcf, build_sensitivity_table
from excel_writer import update_excel


def _read_inputs_via_openpyxl(workbook_path: str) -> dict:
    """
    Reads the Inputs sheet directly from the .xlsx file using openpyxl,
    with no Excel/COM automation involved. Used as a fallback when
    xlwings/COM fails (e.g. the known OneDrive COM Open() issue).

    Note: openpyxl reads the last *saved* values, not live formula
    results. Since all Inputs sheet cells are hardcoded values (not
    formulas), this returns the same data a human would see in Excel.

    Args:
        workbook_path: Path to the Excel financial model.

    Returns:
        Dict of assumption key-value pairs.
    """
    import openpyxl

    abs_path = os.path.abspath(workbook_path)
    wb = openpyxl.load_workbook(abs_path, data_only=True)
    inputs = wb["Inputs"]

    def cell(ref, default):
        val = inputs[ref].value
        return val if val is not None else default

    assumptions = {
        "ticker":             cell("B4", "AAPL"),
        "forecast_years":     int(cell("B5", 5)),
        "scenario":           cell("B6", "Base"),
        "revenue_growth":     cell("B10", 0.08),
        "ebitda_margin":      cell("B13", 0.25),
        "ebit_margin":        cell("B16", 0.20),
        "tax_rate":           cell("B17", 0.21),
        "wacc":               cell("B21", 0.10),
        "terminal_growth":    cell("B22", 0.025),
        "net_debt":           cell("B25", 1000),
        "shares_outstanding": cell("B26", 15500),
    }
    wb.close()
    return assumptions


def read_inputs_from_excel(workbook_path: str) -> dict:
    """
    Reads user-editable assumptions from the Excel Inputs sheet.

    Tries xlwings (COM automation) first. If that fails — most
    commonly due to the known xlwings/OneDrive COM Open() issue, see
    https://github.com/Wtower/xlwings_query/issues/3 — falls back to
    reading the file directly with openpyxl, which involves no Excel
    automation and reads whatever values were last saved to disk.

    Handles the common case where the workbook is already open in
    Excel (e.g. the user has it open to view results) by attaching
    to the existing open instance instead of trying to open a second
    copy, which Excel/xlwings will reject.

    Args:
        workbook_path: Path to the Excel financial model.

    Returns:
        Dict of assumption key-value pairs.
    """
    try:
        import xlwings as xw

        # If the workbook is already open in Excel, attach to that
        # instance rather than calling xw.Book() again, which fails
        # with "Open method of Workbooks class failed" when Excel
        # already has a lock on the file.
        wb = None
        for app in xw.apps:
            for open_book in app.books:
                if os.path.basename(open_book.fullname) == os.path.basename(
                    workbook_path
                ):
                    wb = open_book
                    break
            if wb:
                break

        # Resolve to an absolute path — Excel's COM Open() call can
        # behave inconsistently with relative paths.
        abs_path = os.path.abspath(workbook_path)

        opened_here = False
        if wb is None:
            wb = xw.Book(abs_path)
            opened_here = True

        inputs = wb.sheets["Inputs"]

        # Named cells on Inputs sheet → Python assumption keys
        # Adjust cell references to match your Excel Inputs layout
        assumptions = {
            "ticker":             inputs.range("B4").value or "AAPL",
            "forecast_years":     int(inputs.range("B5").value or 5),
            "scenario":           inputs.range("B6").value or "Base",
            "revenue_growth":     inputs.range("B10").value or 0.08,
            "ebitda_margin":      inputs.range("B13").value or 0.25,
            "ebit_margin":        inputs.range("B16").value or 0.20,
            "tax_rate":           inputs.range("B17").value or 0.21,
            "wacc":               inputs.range("B21").value or 0.10,
            "terminal_growth":    inputs.range("B22").value or 0.025,
            "net_debt":           inputs.range("B25").value or 0,
            "shares_outstanding": inputs.range("B26").value or 1,
        }

        # Only close the workbook if we opened it ourselves; if the
        # user already had it open, leave it open for them.
        if opened_here:
            wb.close()

        print("✓ Inputs read from Excel Inputs sheet (xlwings).")
        return assumptions

    except Exception as e:
        print(f"⚠  xlwings could not read Excel inputs ({e}).")
        print("  Falling back to direct openpyxl read (no Excel automation)...")

        try:
            assumptions = _read_inputs_via_openpyxl(workbook_path)
            print("✓ Inputs read from Excel Inputs sheet (openpyxl fallback).")
            return assumptions
        except Exception as e2:
            print(
                f"⚠  openpyxl fallback also failed ({e2}). Using hardcoded "
                "defaults instead."
            )
            print(
                "  NOTE: these are placeholder defaults matching the "
                "Inputs sheet's out-of-the-box values for AAPL. If your "
                "actual Net Debt or Shares Outstanding differ, the "
                "valuation below will be wrong."
            )
            return {
                "ticker": "AAPL",
                "forecast_years": 5,
                "scenario": "Base",
                "revenue_growth": 0.08,
                "ebitda_margin": 0.25,
                "ebit_margin": 0.20,
                "tax_rate": 0.21,
                "wacc": 0.10,
                "terminal_growth": 0.025,
                "net_debt": 1000,            # $mm — must match Inputs!B25 default
                "shares_outstanding": 15500,  # mm — must match Inputs!B26 default
            }


def run(ticker: str = None, scenario: str = None) -> None:
    """
    Full pipeline: Extract → Transform → Forecast → DCF → Write to Excel.

    Args:
        ticker:   Override ticker (reads from Excel Inputs if None).
        scenario: Override scenario (reads from Excel Inputs if None).
    """
    print("=" * 60)
    print("  Automated Financial Modelling Platform")
    print("  Starting refresh pipeline...")
    print("=" * 60)

    # ----------------------------------------------------------------
    # Step 0: Read inputs from Excel (or use defaults)
    # ----------------------------------------------------------------
    workbook_path = "excel/financial_model.xlsx"
    inputs = read_inputs_from_excel(workbook_path)

    # Command-line arguments override Excel inputs
    active_ticker = ticker or inputs["ticker"]
    active_scenario = scenario or inputs["scenario"]

    print(f"\nTicker:   {active_ticker}")
    print(f"Scenario: {active_scenario}")

    # Build per-scenario assumptions dict from inputs
    forecast_assumptions = {
        "revenue_growth":   inputs["revenue_growth"],
        "ebitda_margin":    inputs["ebitda_margin"],
        "ebit_margin":      inputs["ebit_margin"],
        "tax_rate":         inputs["tax_rate"],
        "capex_pct_revenue": 0.05,  # Default; add to Inputs sheet if desired
        "da_pct_revenue":   0.04,
        "wc_pct_revenue":   0.015,
    }

    # ----------------------------------------------------------------
    # Step 1: Extract financial statements from Alpha Vantage
    # ----------------------------------------------------------------
    print("\n[1/5] Extracting financial data from Alpha Vantage...")
    raw_statements = extract_financials(active_ticker)

    # ----------------------------------------------------------------
    # Step 2: Clean and standardise data
    # ----------------------------------------------------------------
    print("\n[2/5] Transforming data...")
    historical_df = transform_data(raw_statements)

    # ----------------------------------------------------------------
    # Step 3: Generate forecast (active scenario)
    # ----------------------------------------------------------------
    print(f"\n[3/5] Generating {active_scenario} case forecast...")
    forecast_df = generate_forecast(
        historical_df,
        scenario=active_scenario,
        forecast_years=inputs["forecast_years"],
        assumptions=forecast_assumptions,
    )

    # ----------------------------------------------------------------
    # Step 4: Run DCF valuation
    # ----------------------------------------------------------------
    print("\n[4/5] Running DCF valuation...")
    dcf_results = run_dcf(
        forecast_df=forecast_df,
        wacc=inputs["wacc"],
        terminal_growth=inputs["terminal_growth"],
        net_debt=inputs["net_debt"],
        shares_outstanding=inputs["shares_outstanding"],
    )

    print(f"  Enterprise Value:          ${dcf_results['enterprise_value']:,.0f}mm")
    print(f"  Equity Value:              ${dcf_results['equity_value']:,.0f}mm")
    print(f"  Intrinsic Value Per Share: "
          f"${dcf_results['intrinsic_value_per_share']:.2f}")

    # ----------------------------------------------------------------
    # Step 4b: Build sensitivity table
    # ----------------------------------------------------------------
    sensitivity_df = build_sensitivity_table(
        forecast_df,
        net_debt=inputs["net_debt"],
        shares_outstanding=inputs["shares_outstanding"],
    )

    # ----------------------------------------------------------------
    # Step 5: Write all results to Excel
    # ----------------------------------------------------------------
    print("\n[5/5] Writing results to Excel model...")
    update_excel(
        historical_df=historical_df,
        forecast_df=forecast_df,
        dcf_results=dcf_results,
        sensitivity_df=sensitivity_df,
        ticker=active_ticker,
        scenario=active_scenario,
    )

    print("\n" + "=" * 60)
    print("  ✅ Refresh complete.")
    print("=" * 60)


# ----------------------------------------------------------------
# Entry points
# ----------------------------------------------------------------

def xlwings_refresh():
    """
    Entry point called by the Excel VBA Refresh Button:
        RunPython("import refresh; refresh.xlwings_refresh()")
    No arguments needed — reads everything from the Inputs sheet.
    """
    run()


if __name__ == "__main__":
    # Allow CLI overrides: python refresh.py --ticker MSFT --scenario Bull
    parser = argparse.ArgumentParser(
        description="Refresh the Automated Financial Model"
    )
    parser.add_argument(
        "--ticker",
        type=str,
        default=None,
        help="Stock ticker symbol (e.g. AAPL, MSFT)",
    )
    parser.add_argument(
        "--scenario",
        type=str,
        choices=list(SCENARIOS.keys()),
        default=None,
        help="Scenario to run: Bear, Base, or Bull",
    )
    args = parser.parse_args()
    run(ticker=args.ticker, scenario=args.scenario)
