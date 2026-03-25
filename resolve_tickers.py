"""
Ticker Resolution Script
=========================
For each company in the Excel file, validates the ticker on NSE (.NS) and BSE (.BO)
using yfinance. Outputs an Excel with separate NSE and BSE ticker columns.

Approach:
  1. Batch-download 5-day history for all TICKER.NS and TICKER.BO at once (fast)
  2. Mark which exchange returned data
  3. For symbols that returned data, fetch company name via ticker.info
  4. Flag mismatches where yfinance company name doesn't match Excel company name
  5. Write results to data/ticker-mapping.xlsx
"""

import sys
import re
import time
import logging

sys.path.insert(0, ".")

import openpyxl
import yfinance as yf
import pandas as pd
from datetime import datetime

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
logger = logging.getLogger(__name__)


def clean_name(name: str) -> str:
    """Clean company name for fuzzy comparison."""
    name = name.upper()
    for word in ["LIMITED", "LTD", "LTD.", "PVT", "PRIVATE", "CORPORATION",
                  "CORP", "CO.", "CO", "INC", "INDIA", "THE", "OF"]:
        name = name.replace(f" {word} ", " ").replace(f" {word}", "").replace(f"{word} ", "")
    name = re.sub(r"\(.*?\)", "", name)  # Remove parenthetical
    name = re.sub(r"[^A-Z0-9 ]", " ", name)
    return " ".join(name.split()).strip()


def names_match(expected: str, actual: str) -> bool:
    """Check if company names reasonably match."""
    if not expected or not actual:
        return True  # Can't compare

    c1 = clean_name(expected)
    c2 = clean_name(actual)

    if not c1 or not c2:
        return True

    w1 = c1.split()
    w2 = c2.split()

    # First word match
    if w1[0] == w2[0]:
        return True

    # Containment
    if c1 in c2 or c2 in c1:
        return True

    # Significant word overlap (words >= 4 chars)
    sig1 = {w for w in w1 if len(w) >= 4}
    sig2 = {w for w in w2 if len(w) >= 4}
    if sig1 & sig2:
        return True

    return False


def read_companies(filepath: str) -> list[dict]:
    """Read companies from Excel."""
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    companies = []
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row or not row[0]:
            continue
        companies.append({
            "row": i,
            "name": str(row[0]).strip(),
            "listed_date": row[1],
            "ticker": row[2],
        })
    wb.close()
    return companies


def batch_check_symbols(symbols: list[str]) -> set[str]:
    """
    Batch check which yfinance symbols have data.
    Downloads last 5 days of data for all symbols at once.
    Returns set of symbols that have data.
    """
    if not symbols:
        return set()

    valid = set()
    # Process in chunks to avoid overwhelming yfinance
    chunk_size = 50
    for i in range(0, len(symbols), chunk_size):
        chunk = symbols[i:i + chunk_size]
        tickers_str = " ".join(chunk)
        logger.info(f"  Batch checking {len(chunk)} symbols (chunk {i // chunk_size + 1})...")

        try:
            df = yf.download(tickers_str, period="5d", progress=False, threads=True)
            if df is not None and not df.empty:
                if isinstance(df.columns, pd.MultiIndex):
                    # Multiple tickers — columns are MultiIndex (Price, Ticker)
                    available_tickers = df.columns.get_level_values(1).unique()
                    for sym in chunk:
                        if sym in available_tickers:
                            sub = df.xs(sym, level=1, axis=1)
                            if not sub["Close"].dropna().empty:
                                valid.add(sym)
                else:
                    # Single ticker — no MultiIndex
                    if len(chunk) == 1 and not df["Close"].dropna().empty:
                        valid.add(chunk[0])
        except Exception as e:
            logger.warning(f"  Batch download error: {e}")
            # Fallback: check individually
            for sym in chunk:
                try:
                    t = yf.Ticker(sym)
                    h = t.history(period="5d")
                    if h is not None and not h.empty:
                        valid.add(sym)
                except Exception:
                    pass

        time.sleep(1)

    return valid


def get_yahoo_name(symbol: str) -> str:
    """Get company name from yfinance for a symbol."""
    try:
        t = yf.Ticker(symbol)
        info = t.info
        return info.get("longName", "") or info.get("shortName", "")
    except Exception:
        return ""


def main():
    logger.info("=" * 60)
    logger.info("Ticker Resolution Script")
    logger.info("=" * 60)

    # Read companies
    companies = read_companies("data/unfilled-data.xlsx")
    logger.info(f"Loaded {len(companies)} companies")

    # Separate text tickers and numeric tickers
    text_tickers = []
    numeric_tickers = []

    for c in companies:
        t = c["ticker"]
        if t is None or str(t).strip() in ("", "—", "-", "NA"):
            continue
        t_str = str(t).strip()
        if t_str.isdigit():
            numeric_tickers.append(t_str)
        else:
            text_tickers.append(t_str)

    text_tickers_unique = list(set(text_tickers))
    numeric_tickers_unique = list(set(numeric_tickers))

    logger.info(f"Text tickers: {len(text_tickers_unique)}, Numeric (BSE scrip): {len(numeric_tickers_unique)}")

    # Step 1: Batch check text tickers on NSE and BSE
    logger.info("\n--- Checking text tickers on NSE (.NS) ---")
    ns_symbols = [f"{t}.NS" for t in text_tickers_unique]
    valid_ns = batch_check_symbols(ns_symbols)
    logger.info(f"  Valid on NSE: {len(valid_ns)} / {len(ns_symbols)}")

    logger.info("\n--- Checking text tickers on BSE (.BO) ---")
    bo_symbols = [f"{t}.BO" for t in text_tickers_unique]
    valid_bo = batch_check_symbols(bo_symbols)
    logger.info(f"  Valid on BSE: {len(valid_bo)} / {len(bo_symbols)}")

    # Step 2: Check numeric tickers on BSE
    logger.info("\n--- Checking numeric scrip codes on BSE (.BO) ---")
    bo_numeric = [f"{t}.BO" for t in numeric_tickers_unique]
    valid_bo_numeric = batch_check_symbols(bo_numeric)
    logger.info(f"  Valid on BSE: {len(valid_bo_numeric)} / {len(bo_numeric)}")

    # Build lookup sets (strip suffix for easy lookup)
    ns_valid_set = {s.replace(".NS", "") for s in valid_ns}
    bo_valid_set = {s.replace(".BO", "") for s in valid_bo}
    bo_numeric_set = {s.replace(".BO", "") for s in valid_bo_numeric}

    # Step 3: For each company, build results and validate names
    logger.info("\n--- Building results and validating names ---")
    results = []

    for idx, c in enumerate(companies):
        t = c["ticker"]
        t_str = str(t).strip() if t is not None else ""
        name = c["name"]

        nse_sym = ""
        bse_sym = ""
        nse_name = ""
        bse_name = ""
        status = ""

        if not t_str or t_str in ("—", "-", "NA"):
            status = "NO_TICKER"
        elif t_str.isdigit():
            # Numeric — BSE scrip code
            if t_str in bo_numeric_set:
                bse_sym = t_str
                bse_name = get_yahoo_name(f"{t_str}.BO")
                if bse_name and not names_match(name, bse_name):
                    status = f"BSE_NAME_MISMATCH (yahoo: {bse_name})"
                else:
                    status = "OK_BSE"
                time.sleep(0.3)
            else:
                status = "BSE_SCRIP_NOT_FOUND"
        else:
            # Text ticker
            if t_str in ns_valid_set:
                nse_sym = t_str
            if t_str in bo_valid_set:
                bse_sym = t_str

            if nse_sym or bse_sym:
                # Validate name on the first available exchange
                check_sym = f"{nse_sym}.NS" if nse_sym else f"{bse_sym}.BO"
                yahoo_name = get_yahoo_name(check_sym)
                if nse_sym:
                    nse_name = yahoo_name
                if bse_sym:
                    bse_name = yahoo_name

                if yahoo_name and not names_match(name, yahoo_name):
                    status = f"NAME_MISMATCH (yahoo: {yahoo_name})"
                else:
                    parts = []
                    if nse_sym:
                        parts.append("NSE")
                    if bse_sym:
                        parts.append("BSE")
                    status = f"OK_{'_'.join(parts)}"
                time.sleep(0.3)
            else:
                status = "NOT_FOUND_EITHER"

        results.append({
            "name": name,
            "listed_date": c["listed_date"],
            "original_ticker": t_str,
            "nse_symbol": nse_sym,
            "bse_symbol": bse_sym,
            "yahoo_name": nse_name or bse_name,
            "status": status,
        })

        if (idx + 1) % 25 == 0:
            logger.info(f"  Progress: {idx + 1}/{len(companies)}")

    # Step 4: Write output
    logger.info("\n--- Writing results ---")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Ticker Mapping"

    headers = ["Company Name", "Listed Date", "Original Ticker",
               "NSE Symbol", "BSE Symbol", "Yahoo Finance Name", "Status"]

    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.border = thin_border

    # Color fills for status
    ok_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    warn_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
    err_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    for row_idx, r in enumerate(results, 2):
        dt = r["listed_date"]
        if isinstance(dt, datetime):
            dt_str = dt.strftime("%d-%m-%Y")
        else:
            dt_str = str(dt) if dt else "—"

        values = [r["name"], dt_str, r["original_ticker"],
                  r["nse_symbol"], r["bse_symbol"], r["yahoo_name"], r["status"]]
        for col, v in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col, value=v)
            cell.border = thin_border

        # Color the status cell
        status_cell = ws.cell(row=row_idx, column=7)
        if r["status"].startswith("OK"):
            status_cell.fill = ok_fill
        elif "MISMATCH" in r["status"]:
            status_cell.fill = warn_fill
        elif "NOT_FOUND" in r["status"] or "NO_TICKER" in r["status"]:
            status_cell.fill = err_fill

    # Column widths
    for i, w in enumerate([40, 14, 16, 16, 16, 45, 40], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    ws.freeze_panes = "A2"

    output_path = "data/ticker-mapping.xlsx"
    wb.save(output_path)

    # Summary
    ok_count = sum(1 for r in results if r["status"].startswith("OK"))
    mismatch_count = sum(1 for r in results if "MISMATCH" in r["status"])
    not_found = sum(1 for r in results if "NOT_FOUND" in r["status"])
    no_ticker = sum(1 for r in results if r["status"] == "NO_TICKER")

    logger.info(f"\n{'=' * 60}")
    logger.info(f"RESULTS SUMMARY")
    logger.info(f"  Total:          {len(results)}")
    logger.info(f"  ✅ OK:           {ok_count}")
    logger.info(f"  ⚠️  Mismatch:    {mismatch_count}")
    logger.info(f"  ❌ Not found:    {not_found}")
    logger.info(f"  ⬜ No ticker:    {no_ticker}")
    logger.info(f"\n  Output: {output_path}")
    logger.info(f"{'=' * 60}")


if __name__ == "__main__":
    main()
