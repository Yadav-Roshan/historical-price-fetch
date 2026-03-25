"""
Price fetcher module - fetches historical closing prices using yfinance.

Data Sources:
  - Primary: BSE (via yfinance, suffix .BO)
  - Fallback: NSE (via yfinance, suffix .NS)

Company name validation ensures we fetch data for the correct stock.
"""

import logging
from datetime import date, timedelta
from dataclasses import dataclass
from typing import Optional

import yfinance as yf

logger = logging.getLogger(__name__)


@dataclass
class PriceResult:
    """Result of a price fetch attempt."""
    price: Optional[float]
    source: Optional[str]  # "BSE" or "NSE"
    actual_date: Optional[date]
    yahoo_symbol: Optional[str] = None
    error: Optional[str] = None


def _fuzzy_match(name1: str, name2: str) -> bool:
    """
    Check if two company names loosely match.
    Strips common suffixes and compares first significant words.
    """
    import re

    def clean(s: str) -> str:
        s = s.upper()
        # Remove common suffixes and noise
        for word in ["LIMITED", "LTD", "LTD.", "PVT", "PRIVATE", "CORPORATION",
                      "CORP", "INDIA", "CO.", "CO", "INC", "INDUSTRIES",
                      "INTERNATIONAL", "ENTERPRISE", "ENTERPRISES", "COMPANY"]:
            s = s.replace(word, "")
        s = re.sub(r"[^A-Z0-9 ]", " ", s)
        return " ".join(s.split()).strip()

    c1 = clean(name1)
    c2 = clean(name2)

    if not c1 or not c2:
        return False

    # Check if first significant word matches
    words1 = c1.split()
    words2 = c2.split()

    if words1[0] == words2[0]:
        return True

    # Check if one contains the other
    if c1 in c2 or c2 in c1:
        return True

    return False


def fetch_price_yf(
    symbol: str,
    target_date: date,
    expected_company_name: str = "",
    window_days: int = 10,
) -> PriceResult:
    """
    Fetch closing price from yfinance for a given symbol and target date.
    Searches in a window after the target date to handle holidays.
    Validates company name if provided.
    """
    from_date = target_date
    to_date = target_date + timedelta(days=window_days)

    try:
        ticker = yf.Ticker(symbol)

        # Validate company name if we have an expected name
        if expected_company_name:
            info_name = ""
            try:
                info_name = ticker.info.get("longName", "") or ticker.info.get("shortName", "")
            except Exception:
                pass

            if info_name and not _fuzzy_match(expected_company_name, info_name):
                return PriceResult(
                    price=None, source=None, actual_date=None, yahoo_symbol=symbol,
                    error=f"Name mismatch: expected '{expected_company_name}', got '{info_name}'"
                )

        # Fetch historical data
        df = ticker.history(start=from_date.isoformat(), end=to_date.isoformat())

        if df is None or df.empty:
            return PriceResult(
                price=None, source=None, actual_date=None, yahoo_symbol=symbol,
                error=f"No data for {symbol} between {from_date} and {to_date}"
            )

        # Get the first available trading day's close price
        row = df.iloc[0]
        close_price = round(float(row["Close"]), 2)
        actual_date = df.index[0]
        if hasattr(actual_date, "date"):
            actual_date = actual_date.date()

        exchange = "BSE" if symbol.endswith(".BO") else "NSE"

        return PriceResult(
            price=close_price,
            source=exchange,
            actual_date=actual_date,
            yahoo_symbol=symbol,
        )

    except Exception as e:
        return PriceResult(
            price=None, source=None, actual_date=None, yahoo_symbol=symbol,
            error=f"yfinance error for {symbol}: {e}"
        )


def fetch_price(
    target_date: date,
    nse_symbol: str | None = None,
    bse_scrip_code: str | None = None,
    company_name: str = "",
) -> PriceResult:
    """
    Fetch closing price — tries BSE (.BO) first, then NSE (.NS).
    For numeric scrip codes, uses the scrip code with .BO suffix.
    For text symbols, tries SYMBOL.BO first, then SYMBOL.NS.
    """
    candidates = []

    # Build list of Yahoo Finance symbols to try
    if bse_scrip_code and bse_scrip_code.isdigit():
        candidates.append(f"{bse_scrip_code}.BO")

    if nse_symbol:
        candidates.append(f"{nse_symbol}.BO")
        candidates.append(f"{nse_symbol}.NS")

    if not candidates:
        return PriceResult(
            price=None, source=None, actual_date=None,
            error="No symbol available to query"
        )

    # Try each candidate
    errors = []
    for symbol in candidates:
        result = fetch_price_yf(symbol, target_date, expected_company_name=company_name)
        if result.price is not None:
            return result
        errors.append(f"{symbol}: {result.error}")

    return PriceResult(
        price=None, source=None, actual_date=None,
        error=" | ".join(errors)
    )
