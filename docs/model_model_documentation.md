# Model Documentation
## Automated Financial Modelling Platform

**Document Type:** Technical Model Documentation  
**Version:** 3.0  
**Scope:** Python automation layer, Excel workbook architecture, DCF methodology, and data pipeline  

---

## Table of Contents

1. [Model Overview](#1-model-overview)
2. [Architecture](#2-architecture)
3. [Data Pipeline](#3-data-pipeline)
4. [Excel Workbook Reference](#4-excel-workbook-reference)
5. [Forecast Methodology](#5-forecast-methodology)
6. [DCF Valuation Methodology](#6-dcf-valuation-methodology)
7. [Scenario & Sensitivity Analysis](#7-scenario--sensitivity-analysis)
8. [Python Script Reference](#8-python-script-reference)
9. [Formula Reference](#9-formula-reference)
10. [Assumptions & Limitations](#10-assumptions--limitations)
11. [Change Log](#11-change-log)

---

## 1. Model Overview

### Purpose

This platform automates end-to-end financial modelling for equity valuation and corporate FP&A. It connects live financial data APIs to a production-grade Excel workbook via a Python automation layer, enabling analysts to refresh a complete discounted cash flow (DCF) model with a single command or button click.

### Intended Users

- Equity research analysts running intrinsic value screens
- Corporate FP&A teams producing rolling 5-year forecasts
- Valuation advisory professionals building client deliverables
- Investment banking associates automating repetitive model updates

### Methodology Summary

The model uses a **unlevered DCF** approach:

```
Historical Financials  →  5-Year Forecast  →  Terminal Value  →  Enterprise Value
                                                                          │
                                                                    Less: Net Debt
                                                                          │
                                                                    Equity Value
                                                                          │
                                                                  ÷ Shares Outstanding
                                                                          │
                                                               Intrinsic Value Per Share
```

---

## 2. Architecture

```
┌─────────────────────────────────────────────────────────────┐
│                    EXTERNAL DATA SOURCES                     │
│  Alpha Vantage (Financials)  │  Finnhub  │  FRED (Rates)   │
└──────────────────┬──────────────────────────────────────────┘
                   │  HTTP / JSON
                   ▼
┌─────────────────────────────────────────────────────────────┐
│                   PYTHON ETL LAYER                           │
│  extract_financials.py  →  transform.py  →  data/ CSVs     │
└──────────────────┬──────────────────────────────────────────┘
                   │  pandas DataFrames
                   ▼
┌─────────────────────────────────────────────────────────────┐
│               FINANCIAL MODELLING ENGINE                     │
│          forecast.py  →  dcf.py  →  sensitivity             │
└──────────────────┬──────────────────────────────────────────┘
                   │  xlwings
                   ▼
┌─────────────────────────────────────────────────────────────┐
│                  EXCEL FRONT-END (v3.0)                      │
│  Dashboard │ Inputs │ Historical_Data │ Forecast │ Valuation │
└──────────────────┬──────────────────────────────────────────┘
                   │  Export (Phase 3)
                   ▼
┌─────────────────────────────────────────────────────────────┐
│              OUTPUTS (Phase 3)                               │
│         PDF Board Packs  │  Management Reports              │
└─────────────────────────────────────────────────────────────┘
```

### Technology Stack

| Layer | Technology | Rationale |
|---|---|---|
| Data extraction | `requests` + Alpha Vantage API | Free tier; structured JSON financials |
| Data processing | `pandas` | Industry standard for tabular finance data |
| Excel creation | `openpyxl` | Full control over formatting and formulas |
| Excel automation | `xlwings` | Bidirectional Python ↔ Excel bridge |
| Configuration | `python-dotenv` | Secure API key management |
| Scheduling | Windows Task Scheduler | Native; no additional dependency |

---

## 3. Data Pipeline

### 3.1 Extraction — `extract_financials.py`

**Source:** Alpha Vantage REST API  
**Endpoint functions used:**

| Function | Data Returned | Output File |
|---|---|---|
| `INCOME_STATEMENT` | Revenue, EBITDA, EBIT, Net Income, Tax | `data/income_statement.csv` |
| `BALANCE_SHEET` | Assets, Liabilities, Equity | `data/balance_sheet.csv` |
| `CASH_FLOW` | Operating CF, Capex, Working Capital | `data/cash_flow.csv` |

All three statements are fetched for a configurable ticker (default: `AAPL`) and saved as raw CSVs before transformation. This creates an audit trail and allows offline re-processing without consuming API quota.

**Rate limits:** Alpha Vantage free tier allows 25 requests per day and 5 per minute. The refresh pipeline makes 3 requests per run, well within the daily limit.

**Error handling:** The function raises a descriptive `ValueError` if the API returns an unexpected payload (e.g. invalid ticker, quota exceeded).

### 3.2 Transformation — `transform.py`

Raw Alpha Vantage data is cleaned into a consistent format:

| Transformation | Detail |
|---|---|
| Column renaming | CamelCase API names → snake_case model names |
| Date parsing | `fiscalDateEnding` (YYYY-MM-DD) → integer year |
| Type coercion | All financial fields cast to `float`; `"None"` strings replaced with `NaN` |
| Unit scaling | Absolute values divided by 1,000,000 → reported in **$mm** |
| Capex sign convention | Converted to positive (cash flow statements report as negative outflow) |
| FCF calculation | `FCF = Operating Cash Flow − Capital Expenditures` |
| Sort order | Ascending by year (oldest first); required for forecast base-year lookup |

**Output:** `data/financials_clean.csv` — the single source of truth for all downstream modelling.

### 3.3 Data Quality Checks

The following conditions trigger warnings or errors in the pipeline:

| Condition | Behaviour |
|---|---|
| Missing financial line items | `NaN` propagated; downstream formulas handle gracefully |
| Fewer than 3 years of history | Warning logged; forecast still runs but CAGR metrics less reliable |
| WACC ≤ Terminal Growth Rate | `ValueError` raised; terminal value would be infinite or negative |
| API quota exceeded | `requests` raises `HTTPError`; error message directs user to check `.env` |

---

## 4. Excel Workbook Reference

### 4.1 Sheet Summary

| Sheet | Tab Colour | Protected | Populated By |
|---|---|---|---|
| Dashboard | Red | Yes | Excel formulas + Python (sensitivity) |
| Inputs | Blue | No — fully editable | User |
| Historical_Data | Green | Yes | Python (`excel_writer.py`) |
| Forecast | Purple | Yes | Excel formulas (reference Inputs) |
| Valuation | Gold | Yes | Excel formulas (reference Forecast) |
| Assumptions | Grey | Yes | Static documentation |
| Python_Metadata | — | Hidden | Python (`excel_writer.py`) |
| VBA_Setup | — | Hidden | Static (VBA macro code) |

### 4.2 Inputs Sheet — Cell Reference Map

This table is the master reference for all cross-sheet formula links. If you add or move rows on the Inputs sheet, update all dependent formulas and the `refresh.py` cell reference map accordingly.

| Row | Column A Label | Column B Value | Referenced By |
|---|---|---|---|
| 4 | Ticker Symbol | `AAPL` | `refresh.py` |
| 5 | Forecast Years | `5` | `refresh.py` |
| 6 | Active Scenario | `Base` | Forecast, Dashboard |
| 10 | Revenue Growth (Base) | `8.0%` | Forecast rows 6, 8, 9 |
| 11 | Revenue Growth (Bear) | `4.0%` | Forecast rows 6, 8, 9 |
| 12 | Revenue Growth (Bull) | `12.0%` | Forecast rows 6, 8, 9 |
| 13 | EBITDA Margin (Base) | `25.0%` | Forecast row 8 |
| 14 | EBITDA Margin (Bear) | `20.0%` | Forecast row 8 |
| 15 | EBITDA Margin (Bull) | `30.0%` | Forecast row 8 |
| 16 | EBIT Margin (Base) | `20.0%` | Forecast row 9 |
| 17 | Tax Rate | `21.0%` | Forecast row 10, Valuation row 5 |
| 21 | Discount Rate (WACC) | `10.0%` | Valuation row 6 |
| 22 | Terminal Growth Rate | `2.5%` | Valuation row 16 |
| 23 | Cost of Equity | `12.0%` | Valuation row 4 |
| 24 | Cost of Debt (Pre-Tax) | `5.0%` | Valuation row 5 |
| 25 | Net Debt | `1,000` | Valuation row 19, Dashboard sensitivity |
| 26 | Shares Outstanding | `15,500` | Valuation rows 21–22, Dashboard |
| 27 | Current Share Price | `185.00` | Valuation row 23 |
| 31 | Capex % of Revenue | `5.0%` | Forecast row 14 |
| 32 | D&A % of Revenue | `4.0%` | Forecast row 13 |
| 33 | Working Capital % Rev | `1.5%` | Forecast row 15 |

### 4.3 Named Ranges

The following named ranges are defined in the workbook and used by `excel_writer.py` for Python write-back:

| Named Range | Cell | Description |
|---|---|---|
| `PV_FCF_Sum` | `Valuation!$B$15` | Present value of forecast free cash flows |
| `Terminal_Value` | `Valuation!$B$16` | Undiscounted terminal value |
| `PV_Terminal_Value` | `Valuation!$B$17` | Discounted terminal value |
| `Enterprise_Value` | `Valuation!$B$18` | Total enterprise value |
| `Equity_Value` | `Valuation!$B$20` | Equity value after net debt deduction |
| `Intrinsic_Value_Share` | `Valuation!$B$22` | Per-share intrinsic value |

### 4.4 Excel Table

The `Historical_Data` sheet uses a structured Excel Table (`HistoricalData`, style `TableStyleMedium2`). This provides:

- Automatic banded row formatting that extends when Python adds new rows
- Column filter dropdowns for ad-hoc analysis
- Structured references available for use in other formulas (`=HistoricalData[Revenue ($mm)]`)

When Python overwrites this sheet, it writes to cell `A1` and the table definition is preserved by `build_excel.py`. Re-running `build_excel.py` recreates the table from scratch.

---

## 5. Forecast Methodology

### 5.1 Revenue Projection

Revenue is projected using a constant annual growth rate selected by scenario:

```
Revenue(t) = Revenue(t-1) × (1 + Growth Rate)
```

The base year revenue is taken from the **last row** of the `Historical_Data` sheet using a dynamic lookup:

```excel
=INDEX(Historical_Data!$B:$B, COUNTA(Historical_Data!$B:$B))
```

This means adding a new historical year automatically updates the forecast base without any manual intervention.

### 5.2 Profitability

EBITDA and EBIT are derived as a percentage of revenue, with scenario-specific margins applied via `CHOOSE(MATCH(...))`:

```excel
=Revenue × CHOOSE(MATCH(Inputs!$B$6, {"Bear","Base","Bull"}, 0),
                  Bear_Margin, Base_Margin, Bull_Margin)
```

### 5.3 NOPAT

Net Operating Profit After Tax (NOPAT) is the after-tax return on operations, excluding financing effects. This is the appropriate earnings metric for a DCF, as it isolates operating performance from capital structure:

```
NOPAT = EBIT × (1 − Tax Rate)
```

### 5.4 Free Cash Flow

Free Cash Flow represents the cash available to all capital providers (debt and equity) after reinvestment needs:

```
FCF = NOPAT
    + Depreciation & Amortisation
    − Capital Expenditure
    − Increase in Net Working Capital
```

D&A, Capex, and working capital changes are each modelled as a percentage of revenue, set on the Inputs sheet. This approach is standard practice for long-range forecasting where granular line-item forecasting adds precision risk rather than accuracy.

---

## 6. DCF Valuation Methodology

### 6.1 WACC

The Weighted Average Cost of Capital is calculated using the capital structure implied by the net debt and equity values on the Inputs sheet:

```
WACC = (E/V × Ke) + (D/V × Kd × (1 − T))

Where:
  E  = Equity value (market cap proxy: Shares × Current Price)
  D  = Net Debt
  V  = E + D (total capital)
  Ke = Cost of Equity (from Inputs; set using CAPM separately)
  Kd = Pre-tax Cost of Debt (from Inputs)
  T  = Tax Rate
```

**Note on Cost of Equity:** The CAPM formula (`Ke = Rf + β × ERP`) is not computed within this model. The cost of equity should be calculated externally using current risk-free rates from FRED, a beta from Finnhub or Bloomberg, and an appropriate equity risk premium, then entered manually on the Inputs sheet.

### 6.2 Discount Factors

Each year's FCF is discounted using mid-year or end-of-year convention. This model uses **end-of-year** discounting as a simplifying assumption appropriate for annual forecast models:

```
Discount Factor(t) = 1 / (1 + WACC)^t
PV of FCF(t)       = FCF(t) × Discount Factor(t)
```

### 6.3 Terminal Value

Terminal value is calculated using the **Gordon Growth Model** (perpetuity growth method), applied to the Year 5 FCF:

```
Terminal Value = FCF(5) × (1 + g) / (WACC − g)

Where:
  g = Terminal Growth Rate (long-run nominal GDP growth proxy)
```

The terminal value is then discounted back to the present using the Year 5 discount factor:

```
PV of Terminal Value = Terminal Value / (1 + WACC)^5
```

**Terminal value sensitivity:** In most models, terminal value represents 60–80% of total enterprise value. This high sensitivity to terminal growth rate and WACC assumptions is why a sensitivity table is a required output rather than an optional one.

### 6.4 Enterprise to Equity Bridge

```
Enterprise Value        = PV of FCFs + PV of Terminal Value
Less: Net Debt          = Total Financial Debt − Cash & Equivalents
Equity Value            = Enterprise Value − Net Debt
Shares Outstanding      = Diluted weighted average shares (mm)
Intrinsic Value / Share = Equity Value ÷ Shares Outstanding
```

---

## 7. Scenario & Sensitivity Analysis

### 7.1 Scenario Framework

Three scenarios are maintained simultaneously, driven by a single dropdown on the Inputs sheet (`B6`). All Forecast sheet formulas reference this cell via `CHOOSE(MATCH(...))`, so switching scenario instantly recalculates the entire model.

| Assumption | Bear | Base | Bull |
|---|---|---|---|
| Revenue Growth | 4.0% | 8.0% | 12.0% |
| EBITDA Margin | 20.0% | 25.0% | 30.0% |
| EBIT Margin | 15.0% | 20.0% | 25.0% |
| Tax Rate | 21.0% | 21.0% | 21.0% |
| Capex % Revenue | 6.0% | 5.0% | 4.0% |
| D&A % Revenue | 4.0% | 4.0% | 4.0% |
| Working Capital % Rev | 2.0% | 1.5% | 1.0% |

Scenario assumptions can be customised on the Inputs sheet. The scenario labels (Bear/Base/Bull) are fixed in the `CHOOSE(MATCH(...))` formula arrays and must not be renamed without updating all dependent formulas.

### 7.2 Sensitivity Table

The Dashboard sensitivity table calculates the intrinsic value per share across a 5×5 grid:

- **Rows:** WACC ranging from 8.0% to 12.0% (0.5% increments, fully recalculated inline)
- **Columns:** Terminal growth rate ranging from 1.5% to 3.5% (0.5% increments)

Each cell is an independent formula referencing Forecast FCF cells directly (not the Valuation sheet WACC or terminal growth assumptions), so the table updates dynamically as forecast assumptions change.

The **base case cell** (WACC = 10%, TG = 2.5%) is highlighted in gold on a dark background for immediate identification. A three-colour conditional format (red → yellow → green) spans the full table.

The Python `dcf.build_sensitivity_table()` function produces an equivalent DataFrame that can be written to Excel by `excel_writer.write_sensitivity_table()` for scenarios where Python-generated values are preferred over Excel formulas.

---

## 8. Python Script Reference

### `build_excel.py`

**Purpose:** One-time workbook builder. Creates the complete `financial_model.xlsx` from scratch with all sheets, formatting, formulas, charts, named ranges, and scenario logic.

**Run:** `python scripts/build_excel.py`  
**Frequency:** Once, or to rebuild the workbook after structural changes.  
**Output:** `excel/financial_model.xlsx`

**Key functions:**

| Function | Description |
|---|---|
| `build_inputs_sheet()` | Creates Inputs with dropdown validation and all assumption rows |
| `build_historical_sheet()` | Creates Historical_Data with sample data and Excel Table |
| `build_forecast_sheet()` | Creates scenario-driven P&L and FCF projection formulas |
| `build_valuation_sheet()` | Creates WACC build-up, DCF schedule, and equity bridge |
| `build_dashboard_sheet()` | Creates KPI cards, waterfall summary, and sensitivity table |
| `add_charts()` | Adds Revenue, EBITDA, and FCF charts to Dashboard |
| `build_workbook()` | Master function; calls all builders and saves the file |

---

### `extract_financials.py`

**Purpose:** Fetches income statement, balance sheet, and cash flow statement from Alpha Vantage.

**Run:** `python scripts/extract_financials.py`  
**Inputs:** `ALPHA_VANTAGE_API_KEY` from `.env`; ticker hardcoded or passed as argument.  
**Outputs:** `data/income_statement.csv`, `data/balance_sheet.csv`, `data/cash_flow.csv`

**Key functions:**

| Function | Signature | Description |
|---|---|---|
| `fetch_statement()` | `(ticker, function) → DataFrame` | Calls one Alpha Vantage endpoint |
| `extract_financials()` | `(ticker) → dict` | Calls all three endpoints; saves CSVs |

---

### `transform.py`

**Purpose:** Cleans and standardises raw API data into a consistent $mm format.

**Run:** `python scripts/transform.py`  
**Inputs:** Raw CSV files in `data/`  
**Outputs:** `data/financials_clean.csv`

**Key functions:**

| Function | Signature | Description |
|---|---|---|
| `transform_income()` | `(DataFrame) → DataFrame` | Cleans income statement |
| `transform_cashflow()` | `(DataFrame) → DataFrame` | Cleans cash flow statement; converts capex to positive |
| `transform_data()` | `(dict) → DataFrame` | Merges all statements; calculates FCF; saves clean CSV |

---

### `forecast.py`

**Purpose:** Generates a 5-year financial forecast under Bear, Base, or Bull assumptions.

**Run:** `python scripts/forecast.py`  
**Inputs:** `data/financials_clean.csv`; scenario assumptions from `SCENARIOS` dict or custom dict.  
**Outputs:** `data/forecast_{scenario}.csv`

**Key functions:**

| Function | Signature | Description |
|---|---|---|
| `generate_forecast()` | `(historical_df, scenario, forecast_years, assumptions) → DataFrame` | Single scenario forecast |
| `generate_all_scenarios()` | `(historical_df, forecast_years) → dict` | Runs Bear, Base, and Bull simultaneously |

**SCENARIOS dict structure:**
```python
SCENARIOS = {
    "Base": {
        "revenue_growth":    0.08,
        "ebitda_margin":     0.25,
        "ebit_margin":       0.20,
        "tax_rate":          0.21,
        "capex_pct_revenue": 0.05,
        "da_pct_revenue":    0.04,
        "wc_pct_revenue":    0.015,
    },
    # Bear and Bull follow same structure
}
```

---

### `dcf.py`

**Purpose:** Discounted cash flow valuation engine.

**Run:** `python scripts/dcf.py`  
**Inputs:** `data/forecast_base.csv`

**Key functions:**

| Function | Signature | Description |
|---|---|---|
| `calculate_wacc()` | `(equity_value, debt_value, cost_of_equity, cost_of_debt, tax_rate) → float` | WACC calculation |
| `run_dcf()` | `(forecast_df, wacc, terminal_growth, net_debt, shares_outstanding) → dict` | Full DCF; returns EV, equity value, per-share value |
| `build_sensitivity_table()` | `(forecast_df, net_debt, shares_outstanding, wacc_range, tg_range) → DataFrame` | 5×5 sensitivity grid |

**`run_dcf()` return dict keys:**

| Key | Type | Description |
|---|---|---|
| `forecast_df` | DataFrame | Input forecast augmented with discount factors and PV columns |
| `pv_fcf_sum` | float | Sum of discounted FCFs ($mm) |
| `terminal_value` | float | Undiscounted terminal value ($mm) |
| `pv_terminal_value` | float | Discounted terminal value ($mm) |
| `enterprise_value` | float | Total EV ($mm) |
| `equity_value` | float | EV less net debt ($mm) |
| `intrinsic_value_per_share` | float | Equity value per diluted share ($) |

---

### `excel_writer.py`

**Purpose:** Writes Python-generated data into the Excel workbook using xlwings.

**Key functions:**

| Function | Description |
|---|---|
| `write_historical_data()` | Clears and rewrites Historical_Data sheet |
| `write_forecast()` | Clears and rewrites Forecast sheet with active scenario data |
| `write_valuation_results()` | Writes DCF outputs to named ranges on Valuation sheet |
| `write_sensitivity_table()` | Writes sensitivity DataFrame to Dashboard anchor cell |
| `write_metadata()` | Updates hidden Python_Metadata sheet with refresh timestamp |
| `update_excel()` | Master function; orchestrates all writes, saves, and closes workbook |

**Dependencies:** Requires Microsoft Excel installed on the local machine (macOS or Windows). `xlwings` does not support headless Linux environments without additional configuration.

---

### `refresh.py`

**Purpose:** Master pipeline orchestrator. Runs the full Extract → Transform → Forecast → DCF → Excel chain in sequence.

**CLI usage:**
```bash
python scripts/refresh.py                        # reads ticker and scenario from Excel Inputs
python scripts/refresh.py --ticker MSFT          # override ticker
python scripts/refresh.py --scenario Bull        # override scenario
python scripts/refresh.py --ticker GOOG --scenario Bear
```

**VBA entry point:**
```python
def xlwings_refresh():
    """Called by Excel VBA: RunPython("import refresh; refresh.xlwings_refresh()")"""
    run()
```

**Pipeline steps:**

```
[1/5] read_inputs_from_excel()    ← reads Inputs sheet via xlwings
[2/5] extract_financials()         ← Alpha Vantage API calls
[3/5] transform_data()             ← clean and standardise
[4/5] generate_forecast()          ← scenario projection
[4/5] run_dcf()                    ← valuation
[4/5] build_sensitivity_table()    ← 5×5 grid
[5/5] update_excel()               ← write all results to Excel
```

---

## 9. Formula Reference

### Scenario Selector Pattern

Used throughout the Forecast sheet to pick the correct scenario assumption:

```excel
=CHOOSE(MATCH(Inputs!$B$6, {"Bear","Base","Bull"}, 0),
        Bear_Value, Base_Value, Bull_Value)
```

### Dynamic Base Revenue (avoids hardcoding the last historical year)

```excel
=INDEX(Historical_Data!$B:$B, COUNTA(Historical_Data!$B:$B))
```

### Year-on-Year Revenue Growth

```excel
=Prior_Year_Revenue * (1 + CHOOSE(MATCH(...), Bear_g, Base_g, Bull_g))
```

### NOPAT

```excel
=EBIT * (1 - Inputs!$B$17)
```

### Free Cash Flow

```excel
=NOPAT + D&A - Capex - Working_Capital_Change
```

### Discount Factor

```excel
=1 / (1 + WACC)^Year_Number
```

### Terminal Value

```excel
=Last_Year_FCF * (1 + Inputs!$B$22) / (Valuation!$B$6 - Inputs!$B$22)
```

### Sensitivity Table Cell (standalone, no dependency on WACC/TG inputs)

```excel
=IFERROR(
  (FCF_Y1/(1+wacc)^1 + FCF_Y2/(1+wacc)^2 + ... + FCF_Y5/(1+wacc)^5
   + FCF_Y5*(1+tg)/(wacc-tg)/(1+wacc)^5
   - Inputs!$B$25)
  / Inputs!$B$26,
  "-"
)
```

---

## 10. Assumptions & Limitations

### Modelling Assumptions

| Assumption | Justification |
|---|---|
| End-of-year cash flow discounting | Standard for annual models; mid-year convention would increase EV by approximately half a year's WACC |
| Constant revenue growth rate | Simplifying assumption; more granular models use segment-level drivers |
| Revenue-based cost and capex drivers | Industry standard for 5-year projections; avoids false precision in long-range forecasting |
| Unlevered FCF (NOPAT-based) | Removes capital structure effects; appropriate for EV-based DCF |
| Single terminal growth rate | Gordon Growth Model assumes perpetuity; terminal year normalisation not applied |
| Tax rate held constant | Statutory rate used; effective rate may differ due to deferred taxes, credits, and jurisdictional mix |

### Known Limitations

- The model covers a single entity and does not support sum-of-the-parts (SOTP) valuation.
- Currency is assumed to be USD throughout. Multi-currency translation is not implemented.
- The model does not account for dilution from stock-based compensation beyond the shares outstanding input.
- WACC is static across the forecast period. In practice, capital structure and market conditions may shift materially over a 5-year horizon.
- Alpha Vantage free tier data may have a 1–2 quarter lag for the most recent fiscal year.

---

## 11. Change Log

| Version | Date | Author | Changes |
|---|---|---|---|
| v1.0 | 2024 | — | Initial Excel model: Inputs, Historical_Data, Forecast, Valuation, Dashboard |
| v2.0 | 2024 | — | Python automation layer: extract, transform, forecast, dcf, excel_writer, refresh |
| v3.0 | 2025 | — | Historical_Data converted to Excel Table; Bear/Base/Bull scenario selector added; sensitivity table with conditional formatting; EBITDA, FCF, and valuation waterfall charts; hidden Python_Metadata and VBA_Setup sheets; named ranges for write-back; full comments on all Python scripts |

---

*This document should be updated whenever model methodology, cell references, or script interfaces change.*
