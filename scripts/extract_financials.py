"""
extract_financials.py
---------------------
Pulls financial statements from Alpha Vantage API and saves raw CSVs.
Covers Income Statement, Balance Sheet, and Cash Flow Statement.

Includes:
- A 1-second delay between requests (Alpha Vantage free tier asks for
  no more than 1 request/second).
- Local CSV caching so repeated runs on the same day don't re-spend
  your 25-requests/day free tier quota. Use force_refresh=True to
  bypass the cache.
"""

import os
import time
from datetime import datetime, date

import requests
import pandas as pd
from dotenv import load_dotenv

# Load environment variables from .env file
load_dotenv()

# Retrieve API key from environment
API_KEY = os.getenv("ALPHA_VANTAGE_API_KEY")
BASE_URL = "https://www.alphavantage.co/query"

# Alpha Vantage free tier: max 1 request/second, 25 requests/day
REQUEST_DELAY_SECONDS = 1.1

# Cache files are considered fresh for this many hours.
# Annual financial statements rarely change intraday, so a long
# cache window is safe and saves your daily quota during testing.
CACHE_TTL_HOURS = 20

CACHE_FILES = {
    "income":   "data/income_statement.csv",
    "balance":  "data/balance_sheet.csv",
    "cashflow": "data/cash_flow.csv",
}


def _cache_is_fresh(path: str) -> bool:
    """
    Checks whether a cached CSV exists and was modified within the
    CACHE_TTL_HOURS window.

    Args:
        path: Path to the cached CSV file.

    Returns:
        True if the cache file exists and is still fresh.
    """
    if not os.path.exists(path):
        return False

    modified_time = datetime.fromtimestamp(os.path.getmtime(path))
    age_hours = (datetime.now() - modified_time).total_seconds() / 3600
    return age_hours < CACHE_TTL_HOURS


def fetch_statement(ticker: str, function: str) -> pd.DataFrame:
    """
    Fetches a single financial statement from Alpha Vantage.

    Args:
        ticker: Stock ticker symbol (e.g. 'AAPL')
        function: Alpha Vantage function name
                  ('INCOME_STATEMENT', 'BALANCE_SHEET', 'CASH_FLOW')

    Returns:
        DataFrame of annual reports, newest first.
    """
    if not API_KEY:
        raise ValueError(
            "ALPHA_VANTAGE_API_KEY not found. Check that your .env file "
            "exists in the project root (not inside scripts/) and contains "
            "ALPHA_VANTAGE_API_KEY=your_key_here"
        )

    url = (
        f"{BASE_URL}"
        f"?function={function}"
        f"&symbol={ticker}"
        f"&apikey={API_KEY}"
    )

    response = requests.get(url, timeout=30)
    response.raise_for_status()
    data = response.json()

    # Alpha Vantage returns annualReports as a list of dicts.
    # If the key is missing, the API usually returned a rate-limit
    # notice or an error message instead of real data — surface it
    # in full so the actual cause is visible (not just the key list).
    if "annualReports" not in data:
        raise ValueError(
            f"Unexpected API response for {function}. "
            f"Response content: {data}"
        )

    return pd.DataFrame(data["annualReports"])


def extract_financials(ticker: str = "AAPL", force_refresh: bool = False) -> dict:
    """
    Extracts all three core financial statements for a given ticker.

    Uses cached CSVs if they exist and are still fresh, to avoid
    burning through the Alpha Vantage free tier's 25-requests/day
    limit during development and repeated testing.

    Args:
        ticker:        Stock ticker symbol.
        force_refresh: If True, ignores the cache and re-fetches from
                       the API regardless of cache age.

    Returns:
        Dictionary with keys 'income', 'balance', 'cashflow'
        each containing a raw DataFrame.
    """
    print(f"Extracting financial statements for {ticker}...")

    # Check cache first unless force_refresh is set
    if not force_refresh and all(
        _cache_is_fresh(path) for path in CACHE_FILES.values()
    ):
        print(
            f"  Using cached data (< {CACHE_TTL_HOURS}h old). "
            "Pass force_refresh=True to bypass."
        )
        return {
            "income":   pd.read_csv(CACHE_FILES["income"]),
            "balance":  pd.read_csv(CACHE_FILES["balance"]),
            "cashflow": pd.read_csv(CACHE_FILES["cashflow"]),
        }

    statements = {}

    # Fetch each statement with a delay between calls to respect
    # Alpha Vantage's 1 request/second guidance
    statements["income"] = fetch_statement(ticker, "INCOME_STATEMENT")
    time.sleep(REQUEST_DELAY_SECONDS)

    statements["balance"] = fetch_statement(ticker, "BALANCE_SHEET")
    time.sleep(REQUEST_DELAY_SECONDS)

    statements["cashflow"] = fetch_statement(ticker, "CASH_FLOW")

    # Save raw data to CSV for auditing and caching
    statements["income"].to_csv(CACHE_FILES["income"], index=False)
    statements["balance"].to_csv(CACHE_FILES["balance"], index=False)
    statements["cashflow"].to_csv(CACHE_FILES["cashflow"], index=False)

    print("Raw statements saved to data/")
    return statements


# Allow standalone execution for testing
if __name__ == "__main__":
    extract_financials("AAPL")
