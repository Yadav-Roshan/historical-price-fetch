"""
Ticker resolver module - resolves and validates ticker symbols using yfinance.

Handles:
- Numeric tickers → BSE scrip codes (used with .BO suffix)
- Text tickers → tried as NSE/BSE symbols
- Validates by fetching ticker info from yfinance and matching company name
"""

import re
import logging
from dataclasses import dataclass
from typing import Optional

import yfinance as yf

logger = logging.getLogger(__name__)


@dataclass
class ResolvedTicker:
    """Resolved ticker information for a company."""
    company_name: str
    original_ticker: str
    bse_scrip_code: Optional[str] = None
    nse_symbol: Optional[str] = None
    yahoo_name: Optional[str] = None
    resolution_method: str = "unresolved"
    error: Optional[str] = None


def _clean_name(name: str) -> str:
    """Clean company name for comparison."""
    name = name.upper()
    for word in ["LIMITED", "LTD", "LTD.", "PVT", "PRIVATE", "CORPORATION",
                  "CORP", "CO.", "CO", "INC"]:
        name = name.replace(word, "")
    name = re.sub(r"[^A-Z0-9 ]", " ", name)
    return " ".join(name.split()).strip()


def _names_match(expected: str, actual: str) -> bool:
    """Check if two company names are a reasonable match."""
    c1 = _clean_name(expected)
    c2 = _clean_name(actual)

    if not c1 or not c2:
        return True  # Can't compare, assume OK

    words1 = c1.split()
    words2 = c2.split()

    # First word match is a strong signal
    if words1[0] == words2[0]:
        return True

    # Check containment
    if c1 in c2 or c2 in c1:
        return True

    # Check if any significant word (length >= 4) matches
    sig1 = {w for w in words1 if len(w) >= 4}
    sig2 = {w for w in words2 if len(w) >= 4}
    if sig1 & sig2:
        return True

    return False


def _validate_yf_symbol(symbol: str, expected_name: str) -> tuple[bool, str]:
    """
    Validate a Yahoo Finance symbol by checking if it returns data
    and if the company name matches.
    Returns (is_valid, yahoo_company_name).
    """
    try:
        ticker = yf.Ticker(symbol)
        info = ticker.info
        if not info or info.get("regularMarketPrice") is None:
            # Check if we can at least get historical data
            hist = ticker.history(period="5d")
            if hist is None or hist.empty:
                return False, ""

        yahoo_name = info.get("longName", "") or info.get("shortName", "")

        if yahoo_name and expected_name:
            if not _names_match(expected_name, yahoo_name):
                logger.warning(
                    f"  Name mismatch for {symbol}: "
                    f"expected='{expected_name}', yahoo='{yahoo_name}'"
                )
                return False, yahoo_name

        return True, yahoo_name

    except Exception as e:
        logger.debug(f"  Validation failed for {symbol}: {e}")
        return False, ""


def resolve_ticker(company_name: str, ticker: str | int) -> ResolvedTicker:
    """
    Resolve a ticker to valid Yahoo Finance symbols.

    Strategy:
    1. If ticker is numeric → treat as BSE scrip code, validate with .BO suffix
    2. If ticker is text → try SYMBOL.BO first, then SYMBOL.NS
    3. Validate company name matches
    """
    result = ResolvedTicker(
        company_name=company_name,
        original_ticker=str(ticker),
    )

    ticker_str = str(ticker).strip()

    # Case 1: Numeric ticker = BSE scrip code
    if ticker_str.isdigit():
        result.bse_scrip_code = ticker_str
        bo_symbol = f"{ticker_str}.BO"

        valid, yahoo_name = _validate_yf_symbol(bo_symbol, company_name)
        if valid:
            result.yahoo_name = yahoo_name
            result.resolution_method = "bse_scrip_validated"
            logger.info(f"  Resolved {ticker_str} → {bo_symbol} ({yahoo_name})")
            return result
        else:
            result.error = f"BSE scrip {ticker_str} validation failed (yahoo name: '{yahoo_name}')"
            result.resolution_method = "bse_scrip_unvalidated"
            logger.warning(f"  BSE scrip {ticker_str} failed validation, using as-is")
            return result

    # Case 2: Text ticker — try .BO first, then .NS
    for suffix, exchange in [(".BO", "bse"), (".NS", "nse")]:
        symbol = f"{ticker_str}{suffix}"
        valid, yahoo_name = _validate_yf_symbol(symbol, company_name)

        if valid:
            if suffix == ".BO":
                result.bse_scrip_code = ticker_str  # Not a real scrip code, but helps
            result.nse_symbol = ticker_str
            result.yahoo_name = yahoo_name
            result.resolution_method = f"{exchange}_validated"
            logger.info(f"  Resolved {ticker_str} → {symbol} ({yahoo_name})")
            return result

    # Fallback: just set the NSE symbol and hope for the best
    result.nse_symbol = ticker_str
    result.resolution_method = "unvalidated_fallback"
    result.error = f"Could not validate {ticker_str} on BSE or NSE"
    logger.warning(f"  Could not validate {ticker_str}, using as fallback")
    return result
