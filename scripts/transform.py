"""
transform.py
------------
Cleans and standardises raw Alpha Vantage financial statement data
into a consistent format ready for forecasting and DCF analysis.
"""

import pandas as pd


def _to_numeric(series: pd.Series) -> pd.Series:
    """
    Converts a Series to numeric, replacing 'None' strings with NaN.
    Alpha Vantage returns 'None' as a string for missing values.
    """
    return pd.to_numeric(series.replace("None", pd.NA), errors="coerce")


def transform_income(income_df: pd.DataFrame) -> pd.DataFrame:
    """
    Extracts and renames key income statement fields.

    Args:
        income_df: Raw income statement DataFrame from Alpha Vantage.

    Returns:
        Cleaned DataFrame with standardised column names.
    """
    required_cols = [
        "fiscalDateEnding",
        "totalRevenue",
        "ebitda",
        "ebit",
        "netIncome",
        "incomeTaxExpense",
        "depreciationAndAmortization",
    ]

    missing = [c for c in required_cols if c not in income_df.columns]
    if missing:
        raise KeyError(
            f"INCOME_STATEMENT response is missing expected columns: "
            f"{missing}. Columns actually returned: {list(income_df.columns)}"
        )

    df = income_df[required_cols].copy()

    df.columns = [
        "year",
        "revenue",
        "ebitda",
        "ebit",
        "net_income",
        "tax_expense",
        "da",  # Depreciation & Amortisation
    ]

    # Convert year to just the year integer (YYYY-MM-DD -> YYYY)
    df["year"] = pd.to_datetime(df["year"]).dt.year

    # Convert all financial columns to numeric
    for col in ["revenue", "ebitda", "ebit", "net_income", "tax_expense", "da"]:
        df[col] = _to_numeric(df[col])

    # Scale from units to $mm (Alpha Vantage returns absolute values)
    numeric_cols = ["revenue", "ebitda", "ebit", "net_income", "tax_expense", "da"]
    df[numeric_cols] = df[numeric_cols] / 1_000_000

    # Sort ascending so latest year is last (needed for forecast base)
    df = df.sort_values("year").reset_index(drop=True)

    return df


def transform_cashflow(cashflow_df: pd.DataFrame) -> pd.DataFrame:
    """
    Extracts key cash flow items used in FCF calculation.

    Note: Alpha Vantage's CASH_FLOW endpoint does NOT return a single
    'changeInWorkingCapital' field. Working capital movement is split
    across 'changeInOperatingAssets' and 'changeInOperatingLiabilities'.
    Net working capital change = increase in operating assets minus
    increase in operating liabilities (an increase in liabilities is
    a source of cash, so it offsets the asset-side use of cash).

    Args:
        cashflow_df: Raw cash flow DataFrame from Alpha Vantage.

    Returns:
        Cleaned DataFrame with capex and working capital change.
    """
    # Columns we need, in order. Some tickers/periods occasionally omit
    # a field (returned as the literal string "None" or missing
    # entirely) — build the frame defensively rather than assuming
    # every column is always present.
    required_cols = [
        "fiscalDateEnding",
        "operatingCashflow",
        "capitalExpenditures",
        "changeInOperatingAssets",
        "changeInOperatingLiabilities",
    ]

    missing = [c for c in required_cols if c not in cashflow_df.columns]
    if missing:
        raise KeyError(
            f"CASH_FLOW response is missing expected columns: {missing}. "
            f"Columns actually returned: {list(cashflow_df.columns)}"
        )

    df = cashflow_df[required_cols].copy()

    df.columns = [
        "year",
        "operating_cashflow",
        "capex",
        "change_operating_assets",
        "change_operating_liabilities",
    ]

    df["year"] = pd.to_datetime(df["year"]).dt.year

    numeric_cols = [
        "operating_cashflow",
        "capex",
        "change_operating_assets",
        "change_operating_liabilities",
    ]
    for col in numeric_cols:
        df[col] = _to_numeric(df[col])

    # Scale to $mm
    df[numeric_cols] = df[numeric_cols] / 1_000_000

    # Capex is typically reported as a negative in cash flow statements;
    # convert to positive for FCF formula: FCF = OperatingCF - Capex
    df["capex"] = df["capex"].abs()

    # Net working capital change: an increase in operating assets (e.g.
    # receivables, inventory) uses cash; an increase in operating
    # liabilities (e.g. payables) is a source of cash. Missing values
    # default to 0 so a single absent field doesn't break the FCF calc.
    df["working_capital_change"] = (
        df["change_operating_assets"].fillna(0)
        - df["change_operating_liabilities"].fillna(0)
    )

    df = df.sort_values("year").reset_index(drop=True)
    return df


def transform_data(raw_statements: dict) -> pd.DataFrame:
    """
    Master transform function: merges income and cash flow data into
    a single historical financials DataFrame.

    Guards against row multiplication: if either statement contains
    duplicate fiscal years (which has been observed with cached or
    re-fetched Alpha Vantage data, and would otherwise cause pandas'
    merge to perform a many-to-many join and silently multiply rows),
    duplicates are dropped before merging and a warning is printed.

    Args:
        raw_statements: Dict with keys 'income', 'balance', 'cashflow'
                        as returned by extract_financials().

    Returns:
        Merged historical DataFrame ready for forecasting.
    """
    income_clean = transform_income(raw_statements["income"])
    cashflow_clean = transform_cashflow(raw_statements["cashflow"])

    # Guard: deduplicate on year before merging. A duplicate fiscal
    # year on either side turns merge() into a many-to-many join,
    # silently multiplying the resulting row count (e.g. 5 years with
    # one duplicated on each side → 6x6 = up to 20+ rows instead of 5).
    for name, df in [("income", income_clean), ("cashflow", cashflow_clean)]:
        dup_years = df["year"][df["year"].duplicated()].unique()
        if len(dup_years) > 0:
            print(
                f"⚠  {name} statement has duplicate fiscal years "
                f"{list(dup_years)} — keeping the first occurrence of "
                "each and dropping the rest. This usually indicates "
                "stale/corrupted cached data; consider re-running with "
                "extract_financials(ticker, force_refresh=True)."
            )

    income_clean = income_clean.drop_duplicates(subset="year", keep="first")
    cashflow_clean = cashflow_clean.drop_duplicates(subset="year", keep="first")

    # Merge on year; use inner join to keep only years with full data
    merged = pd.merge(income_clean, cashflow_clean, on="year", how="inner")

    # Hard safety check: row count must not exceed the smaller input.
    # If this ever trips, something deeper than a simple duplicate
    # year is going wrong and the data should not be trusted blindly.
    max_expected_rows = min(len(income_clean), len(cashflow_clean))
    if len(merged) > max_expected_rows:
        raise ValueError(
            f"Merge produced {len(merged)} rows, more than the "
            f"{max_expected_rows} expected from {len(income_clean)} "
            f"income years and {len(cashflow_clean)} cashflow years. "
            "This indicates a many-to-many join, which should not be "
            "possible after deduplication — investigate the raw "
            "fiscalDateEnding values in data/income_statement.csv and "
            "data/cash_flow.csv before trusting any downstream numbers."
        )

    # Calculate historical Free Cash Flow:
    # FCF = Operating Cash Flow - Capital Expenditures
    merged["fcf"] = merged["operating_cashflow"] - merged["capex"]

    # Derive EBIT margin for validation
    merged["ebit_margin"] = merged["ebit"] / merged["revenue"]

    # Save cleaned file
    merged.to_csv("data/financials_clean.csv", index=False)
    print(f"Cleaned financials saved to data/financials_clean.csv ({len(merged)} years)")

    return merged


# Allow standalone testing
if __name__ == "__main__":
    # Load raw CSVs if running standalone
    raw = {
        "income": pd.read_csv("data/income_statement.csv"),
        "balance": pd.read_csv("data/balance_sheet.csv"),
        "cashflow": pd.read_csv("data/cash_flow.csv"),
    }
    df = transform_data(raw)
    print(df[["year", "revenue", "ebitda", "ebit", "fcf"]].to_string())
