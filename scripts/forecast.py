"""
forecast.py
-----------
Builds a 5-year financial forecast using assumptions from the Excel
Inputs sheet. Supports Bear, Base, and Bull scenarios.
"""

import pandas as pd


# ---------------------------------------------------------------------------
# Default scenario assumptions (overridden by Excel Inputs sheet at runtime)
# ---------------------------------------------------------------------------
SCENARIOS = {
    "Bear": {
        "revenue_growth": 0.04,    # 4% annual revenue growth
        "ebitda_margin": 0.20,     # 20% EBITDA margin
        "ebit_margin": 0.15,       # 15% EBIT margin
        "tax_rate": 0.21,          # 21% corporate tax rate
        "capex_pct_revenue": 0.06, # Capex as % of revenue
        "da_pct_revenue": 0.04,    # D&A as % of revenue
        "wc_pct_revenue": 0.02,    # Working capital change as % of revenue
    },
    "Base": {
        "revenue_growth": 0.08,
        "ebitda_margin": 0.25,
        "ebit_margin": 0.20,
        "tax_rate": 0.21,
        "capex_pct_revenue": 0.05,
        "da_pct_revenue": 0.04,
        "wc_pct_revenue": 0.015,
    },
    "Bull": {
        "revenue_growth": 0.12,
        "ebitda_margin": 0.30,
        "ebit_margin": 0.25,
        "tax_rate": 0.21,
        "capex_pct_revenue": 0.04,
        "da_pct_revenue": 0.04,
        "wc_pct_revenue": 0.01,
    },
}


def generate_forecast(
    historical_df: pd.DataFrame,
    scenario: str = "Base",
    forecast_years: int = 5,
    assumptions: dict = None,
) -> pd.DataFrame:
    """
    Generates a multi-year income statement and FCF forecast.

    Args:
        historical_df:  Cleaned historical DataFrame from transform.py.
        scenario:       'Bear', 'Base', or 'Bull'. Ignored if assumptions
                        dict is provided directly.
        forecast_years: Number of years to forecast (default 5).
        assumptions:    Optional dict of assumptions; overrides scenario
                        defaults (used when pulling from Excel Inputs sheet).

    Returns:
        DataFrame with one row per forecast year containing:
        year, revenue, ebitda, ebit, nopat, da, capex,
        working_capital_change, fcf, scenario.
    """

    # Use provided assumptions or fall back to scenario defaults
    if assumptions is None:
        if scenario not in SCENARIOS:
            raise ValueError(f"Unknown scenario '{scenario}'. "
                             f"Choose from: {list(SCENARIOS.keys())}")
        assumptions = SCENARIOS[scenario]

    # Base revenue: last historical year
    base_revenue = historical_df.iloc[-1]["revenue"]
    base_year = int(historical_df.iloc[-1]["year"])

    # Unpack assumptions for readability
    growth = assumptions["revenue_growth"]
    ebitda_margin = assumptions["ebitda_margin"]
    ebit_margin = assumptions["ebit_margin"]
    tax_rate = assumptions["tax_rate"]
    capex_pct = assumptions["capex_pct_revenue"]
    da_pct = assumptions["da_pct_revenue"]
    wc_pct = assumptions["wc_pct_revenue"]

    forecast_rows = []
    revenue = base_revenue

    for i in range(1, forecast_years + 1):
        # Compound revenue growth year-on-year
        revenue = revenue * (1 + growth)

        # Derive P&L items from revenue
        ebitda = revenue * ebitda_margin
        ebit = revenue * ebit_margin

        # NOPAT = Net Operating Profit After Tax (excludes financing effects)
        nopat = ebit * (1 - tax_rate)

        # Cash flow items
        da = revenue * da_pct              # Depreciation & Amortisation
        capex = revenue * capex_pct        # Capital expenditure
        wc_change = revenue * wc_pct       # Working capital investment

        # Free Cash Flow = NOPAT + D&A - Capex - Working Capital Changes
        fcf = nopat + da - capex - wc_change

        forecast_rows.append({
            "year": base_year + i,
            "forecast_year": i,            # 1 through N (used for discounting)
            "revenue": revenue,
            "ebitda": ebitda,
            "ebit": ebit,
            "nopat": nopat,
            "da": da,
            "capex": capex,
            "working_capital_change": wc_change,
            "fcf": fcf,
            "scenario": scenario if assumptions is None else "Custom",
        })

    forecast_df = pd.DataFrame(forecast_rows)

    # Persist for debugging and audit trail
    output_file = f"data/forecast_{scenario.lower()}.csv"
    forecast_df.to_csv(output_file, index=False)
    print(f"Forecast saved to {output_file}")

    return forecast_df


def generate_all_scenarios(
    historical_df: pd.DataFrame,
    forecast_years: int = 5,
) -> dict:
    """
    Generates Bear, Base, and Bull forecasts in one call.

    Returns:
        Dict with keys 'Bear', 'Base', 'Bull' each mapping to a DataFrame.
    """
    return {
        scenario: generate_forecast(historical_df, scenario, forecast_years)
        for scenario in SCENARIOS
    }


# Standalone test
if __name__ == "__main__":
    hist = pd.read_csv("data/financials_clean.csv")
    for scenario_name, df in generate_all_scenarios(hist).items():
        print(f"\n--- {scenario_name} ---")
        print(df[["year", "revenue", "ebitda", "fcf"]].to_string())
