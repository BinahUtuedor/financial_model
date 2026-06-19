"""
dcf.py
------
Discounted Cash Flow (DCF) valuation engine.
Calculates WACC, discounts forecast FCFs, computes terminal value,
and derives enterprise value, equity value, and per-share intrinsic value.
"""

import pandas as pd
import numpy as np


def calculate_wacc(
    equity_value: float,
    debt_value: float,
    cost_of_equity: float,
    cost_of_debt: float,
    tax_rate: float,
) -> float:
    """
    Computes the Weighted Average Cost of Capital (WACC).

    Formula:
        WACC = (E/V * Ke) + (D/V * Kd * (1 - T))

    Args:
        equity_value:   Market capitalisation ($mm).
        debt_value:     Total debt ($mm).
        cost_of_equity: Required return on equity (e.g. 0.10 for 10%).
        cost_of_debt:   Pre-tax cost of debt (e.g. 0.05 for 5%).
        tax_rate:       Corporate tax rate (e.g. 0.21 for 21%).

    Returns:
        WACC as a decimal.
    """
    total_value = equity_value + debt_value

    # Weights
    equity_weight = equity_value / total_value
    debt_weight = debt_value / total_value

    # Debt tax shield reduces effective cost of debt
    wacc = (equity_weight * cost_of_equity) + (
        debt_weight * cost_of_debt * (1 - tax_rate)
    )
    return wacc


def run_dcf(
    forecast_df: pd.DataFrame,
    wacc: float,
    terminal_growth: float,
    net_debt: float,
    shares_outstanding: float,
) -> dict:
    """
    Executes a full DCF valuation on a forecast DataFrame.

    Steps:
        1. Discount each year's FCF to present value.
        2. Calculate the Gordon Growth Model terminal value.
        3. Sum PV of FCFs + PV of terminal value = Enterprise Value.
        4. Subtract net debt to get Equity Value.
        5. Divide by shares outstanding for intrinsic value per share.

    Args:
        forecast_df:        Output of forecast.generate_forecast().
        wacc:               Discount rate (decimal).
        terminal_growth:    Long-run FCF growth rate (decimal).
        net_debt:           Net Debt = Total Debt - Cash ($mm).
        shares_outstanding: Diluted shares outstanding (mm).

    Returns:
        Dict containing:
            - forecast_df: augmented with discount factors and PV columns
            - pv_fcf_sum: total PV of forecast FCFs
            - terminal_value: undiscounted terminal value
            - pv_terminal_value: discounted terminal value
            - enterprise_value: EV ($mm)
            - equity_value: EV - Net Debt ($mm)
            - intrinsic_value_per_share: equity value / shares ($)
    """
    if shares_outstanding <= 1:
        raise ValueError(
            f"shares_outstanding={shares_outstanding} looks like a "
            "placeholder, not a real share count (expected something in "
            "the thousands-of-millions range for large caps, e.g. 15500 "
            "for ~15.5bn shares). This usually means the Inputs sheet "
            "could not be read and a fallback default was used. Check "
            "the Excel connection before trusting this valuation."
        )

    df = forecast_df.copy()

    # ----------------------------------------------------------------
    # Step 1: Discount each forecast year's FCF to present value
    # ----------------------------------------------------------------
    # forecast_year column is 1-indexed (Year 1 = 1 period from now)
    df["discount_factor"] = (1 / (1 + wacc)) ** df["forecast_year"]
    df["pv_fcf"] = df["fcf"] * df["discount_factor"]

    pv_fcf_sum = df["pv_fcf"].sum()

    # ----------------------------------------------------------------
    # Step 2: Terminal Value using Gordon Growth Model
    # Terminal Value = FCF_n * (1 + g) / (WACC - g)
    # ----------------------------------------------------------------
    last_fcf = df.iloc[-1]["fcf"]
    last_year = df.iloc[-1]["forecast_year"]

    if wacc <= terminal_growth:
        raise ValueError(
            f"WACC ({wacc:.1%}) must be greater than terminal growth "
            f"({terminal_growth:.1%}) to avoid infinite terminal value."
        )

    terminal_value = last_fcf * (1 + terminal_growth) / (wacc - terminal_growth)

    # Discount terminal value back to present day
    pv_terminal_value = terminal_value / (1 + wacc) ** last_year

    # ----------------------------------------------------------------
    # Step 3: Enterprise Value = PV of FCFs + PV of Terminal Value
    # ----------------------------------------------------------------
    enterprise_value = pv_fcf_sum + pv_terminal_value

    # ----------------------------------------------------------------
    # Step 4: Equity Value = Enterprise Value - Net Debt
    # ----------------------------------------------------------------
    equity_value = enterprise_value - net_debt

    # ----------------------------------------------------------------
    # Step 5: Intrinsic Value Per Share
    # ----------------------------------------------------------------
    intrinsic_value_per_share = (
        equity_value / shares_outstanding if shares_outstanding > 0 else 0
    )

    return {
        "forecast_df": df,
        "pv_fcf_sum": pv_fcf_sum,
        "terminal_value": terminal_value,
        "pv_terminal_value": pv_terminal_value,
        "enterprise_value": enterprise_value,
        "equity_value": equity_value,
        "intrinsic_value_per_share": intrinsic_value_per_share,
    }


def build_sensitivity_table(
    forecast_df: pd.DataFrame,
    net_debt: float,
    shares_outstanding: float,
    wacc_range: list = None,
    tg_range: list = None,
) -> pd.DataFrame:
    """
    Generates a WACC vs Terminal Growth sensitivity table for
    the intrinsic value per share.

    Args:
        forecast_df:        Forecast DataFrame.
        net_debt:           Net Debt ($mm).
        shares_outstanding: Diluted shares (mm).
        wacc_range:         List of WACC values to test.
        tg_range:           List of terminal growth rates to test.

    Returns:
        DataFrame with WACC as index, terminal growth rates as columns.
    """
    if wacc_range is None:
        wacc_range = [0.08, 0.09, 0.10, 0.11, 0.12]
    if tg_range is None:
        tg_range = [0.015, 0.020, 0.025, 0.030, 0.035]

    results = {}
    for wacc in wacc_range:
        row = {}
        for tg in tg_range:
            try:
                dcf_result = run_dcf(
                    forecast_df, wacc, tg, net_debt, shares_outstanding
                )
                row[f"{tg:.1%}"] = round(
                    dcf_result["intrinsic_value_per_share"], 2
                )
            except ValueError:
                # WACC <= terminal growth is undefined
                row[f"{tg:.1%}"] = np.nan
        results[f"{wacc:.1%}"] = row

    # Orient: rows = WACC, columns = terminal growth rate
    sensitivity_df = pd.DataFrame(results).T
    sensitivity_df.index.name = "WACC \\ Terminal Growth"

    return sensitivity_df


# Standalone test using cached forecast
if __name__ == "__main__":
    forecast = pd.read_csv("data/forecast_base.csv")

    result = run_dcf(
        forecast_df=forecast,
        wacc=0.10,
        terminal_growth=0.025,
        net_debt=1000,       # $1bn net debt placeholder
        shares_outstanding=15_500,  # ~15.5bn shares (AAPL scale)
    )

    print(f"Enterprise Value:          ${result['enterprise_value']:,.0f}mm")
    print(f"Equity Value:              ${result['equity_value']:,.0f}mm")
    print(f"Intrinsic Value Per Share: ${result['intrinsic_value_per_share']:.2f}")

    print("\n--- Sensitivity Table (Intrinsic Value Per Share) ---")
    sensitivity = build_sensitivity_table(forecast, 1000, 15_500)
    print(sensitivity.to_string())
