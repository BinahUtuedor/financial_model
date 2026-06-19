# Automated Financial Modelling Platform

**An end-to-end Python + Excel DCF valuation and forecasting platform for investment professionals.**

---

## Overview

This platform automates the complete financial modelling workflow — from live data extraction through forecasting, discounted cash flow valuation, and Excel model refresh — while preserving Excel as the primary decision-making interface.

The architecture mirrors approaches used by investment banks, FP&A teams, equity research analysts, and valuation advisory firms. Python handles all data processing and computation; Excel provides the familiar, auditable front-end for scenario analysis, sensitivity tables, and executive reporting.

---

## Features

- **Live financial data** pulled from Alpha Vantage (financials), Finnhub (market data), and FRED (macro rates)
- **Three-scenario forecasting** — Bear, Base, and Bull — driven by a dropdown selector on the Excel Inputs sheet
- **Full DCF valuation** with WACC build-up, Gordon Growth terminal value, enterprise-to-equity bridge, and per-share intrinsic value
- **Sensitivity analysis** — 5×5 WACC vs terminal growth rate table with conditional colour formatting
- **One-click Excel refresh** via a VBA macro button that triggers the full Python pipeline
- **Automated scheduling** compatible with Windows Task Scheduler for daily pre-market refreshes
- **Audit trail** via a hidden `Python_Metadata` sheet updated on every refresh

---

## Project Structure

```
financial_model/
│
├── data/                         # Raw and cleaned financial data (CSV)
│   ├── income_statement.csv
│   ├── balance_sheet.csv
│   ├── cash_flow.csv
│   ├── financials_clean.csv
│   └── forecast_base.csv
│
├── docs/
│   └── model_documentation.md   # Full technical documentation
│
├── excel/
│   └── financial_model.xlsx     # Production Excel workbook
│
├── outputs/
│   ├── reports/                  # Generated management reports
│   └── pdf/                      # Exported PDF board packs
│
├── scripts/
│   ├── build_excel.py            # One-time workbook builder
│   ├── extract_financials.py     # Alpha Vantage API extraction
│   ├── transform.py              # Data cleaning and standardisation
│   ├── forecast.py               # Bear / Base / Bull forecast engine
│   ├── dcf.py                    # DCF valuation and sensitivity analysis
│   ├── excel_writer.py           # xlwings Excel write-back layer
│   └── refresh.py                # Master orchestration pipeline
│
├── .env                          # API keys (never commit to version control)
├── requirements.txt
└── README.md
```

---

## Quick Start

### 1. Clone and set up environment

```bash
git clone <your-repo-url>
cd financial_model
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate
pip install -r requirements.txt
```

### 2. Add your API keys

Create a `.env` file in the project root:

```env
ALPHA_VANTAGE_API_KEY=your_key_here
FINNHUB_API_KEY=your_key_here
FRED_API_KEY=your_key_here
```

See [Obtaining API Keys](#obtaining-api-keys) below for registration links.

### 3. Build the Excel workbook (run once)

```bash
python scripts/build_excel.py
```

This generates `excel/financial_model.xlsx` with all sheets, formulas, charts, and scenario logic pre-built.

### 4. Run a full refresh

```bash
python scripts/refresh.py
```

Or with overrides:

```bash
python scripts/refresh.py --ticker MSFT --scenario Bull
```

### 5. Refresh from Excel (optional)

Open `excel/financial_model.xlsx`, press `Alt+F11`, insert a new Module, and paste the VBA macro from the hidden `VBA_Setup` sheet. Assign the macro to a button on the Dashboard. Users can then refresh the entire model with a single click without opening a terminal.

---

## Excel Workbook

The workbook contains the following sheets:

| Sheet | Purpose |
|---|---|
| **Dashboard** | Executive KPI summary, charts, valuation bridge, sensitivity table |
| **Inputs** | All user-editable assumptions; scenario selector dropdown |
| **Historical_Data** | Raw financials populated by Python; formatted as an Excel Table |
| **Forecast** | 5-year P&L and FCF projection; scenario-driven formulas |
| **Valuation** | WACC build-up, DCF schedule, enterprise-to-equity bridge |
| **Assumptions** | Documentation of all model assumptions and data sources |
| **Python_Metadata** | Hidden audit sheet; updated on every Python refresh |
| **VBA_Setup** | Hidden sheet containing the refresh macro code |

### Colour Coding Convention

| Colour | Meaning |
|---|---|
| Blue text | Hard-coded inputs — user-editable |
| Black text | Formula calculations — do not edit |
| Green text | Cross-sheet links — do not edit |
| Red text | External file links |

---

## Obtaining API Keys

### Alpha Vantage — Financial Statements
1. Visit [alphavantage.co](https://www.alphavantage.co)
2. Click **Get Your Free API Key Today**
3. Complete registration and copy your key

### Finnhub — Market Data & Shares Outstanding
1. Visit [finnhub.io](https://finnhub.io)
2. Click **Get Free API Key** and create an account
3. Navigate to Dashboard → API Keys

### FRED — Risk-Free Rates & Macro Data
1. Visit [fred.stlouisfed.org](https://fred.stlouisfed.org)
2. Create a free account
3. Navigate to My Account → API Keys

---

## Running Individual Scripts

Each script can be run standalone for testing:

```bash
# Extract raw financials only
python scripts/extract_financials.py

# Transform and clean data
python scripts/transform.py

# Generate forecast (reads from data/financials_clean.csv)
python scripts/forecast.py

# Run DCF valuation (reads from data/forecast_base.csv)
python scripts/dcf.py

# Write results to Excel
python scripts/excel_writer.py
```

> **Important:** Always run scripts from the `financial_model/` project root, not from inside the `scripts/` directory. Relative paths such as `data/` and `excel/` resolve from the working directory.

---

## Automated Scheduling

To run the model automatically each weekday morning before markets open, set up a Windows Task Scheduler job:

1. Open **Task Scheduler** → **Create Basic Task**
2. Set trigger: **Daily**, 06:00 AM, repeat Mon–Fri
3. Set action: **Start a Program**
   - Program: `C:\path\to\venv\Scripts\python.exe`
   - Arguments: `scripts/refresh.py`
   - Start in: `C:\path\to\financial_model\`

---

## Roadmap

| Phase | Status | Description |
|---|---|---|
| Phase 1 | ✅ Complete | Excel model, Alpha Vantage extraction, DCF valuation |
| Phase 2 | ✅ Complete | Forecasting engine, scenarios, sensitivity analysis |
| Phase 3 | 🔲 Planned | Finnhub + FRED integration, PDF board pack export |
| Phase 4 | 🔲 Planned | SQLite/PostgreSQL data layer, Monte Carlo simulation |
| Phase 5 | 🔲 Planned | ML-assisted forecasting, internal web application |

---

## Dependencies

| Package | Purpose |
|---|---|
| `pandas` | Data manipulation and CSV handling |
| `requests` | API calls to Alpha Vantage, Finnhub, FRED |
| `openpyxl` | Excel workbook creation and formatting |
| `xlwings` | Live Python ↔ Excel bridge for refresh automation |
| `python-dotenv` | `.env` file management for API keys |
| `numpy` | Numerical computing and Monte Carlo (Phase 4) |
| `scipy` | Statistical distributions (Phase 4) |

---

## Security Notes

- Never commit your `.env` file to version control. It is listed in `.gitignore` by default.
- API keys should be rotated periodically and stored in a secrets manager for production deployments.
- Formula cells in the Excel workbook are protected. Only cells on the Inputs sheet are editable by default.

---

## Licence

For internal use only. Not licensed for redistribution.