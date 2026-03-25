"""
Stock Price Fetcher for IPO Companies
=====================================

Fetches historical closing prices from BSE India (primary) and NSE India (fallback)
for IPO companies at 1-month, 6-month, and 12-month intervals after listing.

Data Sources:
  - BSE India (api.bseindia.com) — Official Bombay Stock Exchange
  - NSE India (via jugaad-data) — Official National Stock Exchange
"""

import logging
import sys
import time
from datetime import date
from pathlib import Path

from src.date_utils import parse_listing_date, get_target_dates, TODAY
from src.excel_handler import read_input, write_output, CompanyRecord
from src.ticker_resolver import resolve_ticker
from src.price_fetcher import fetch_price

# Configure logging
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("data/fetch_log.txt", mode="w", encoding="utf-8"),
    ],
)
logger = logging.getLogger(__name__)

INPUT_FILE = Path("data/unfilled-data.xlsx")
OUTPUT_FILE = Path("data/filled-data.xlsx")

# Companies listed in March 2026 → skip entirely (per user instruction)
SKIP_MONTH = date(2026, 3, 1)


def process_company(record: CompanyRecord) -> CompanyRecord:
    """Process a single company: resolve ticker, calculate dates, fetch prices."""

    # 1. Parse listing date
    listing_date = parse_listing_date(record.listing_date_raw)

    if listing_date is None:
        record.notes = "Missing listing date — skipped"
        logger.warning(f"  [{record.row_index}] {record.company_name}: Missing listing date")
        return record

    # Skip companies listed in March 2026 (current month)
    if listing_date >= SKIP_MONTH:
        record.notes = "Listed in Mar 2026 — data not yet available"
        logger.info(f"  [{record.row_index}] {record.company_name}: Listed in Mar 2026, skipping")
        return record

    # 2. Resolve ticker
    ticker = record.ticker_raw
    if ticker is None or str(ticker).strip() in ("", "—", "-", "NA"):
        record.notes = "Missing ticker symbol — skipped"
        logger.warning(f"  [{record.row_index}] {record.company_name}: Missing ticker")
        return record

    resolved = resolve_ticker(record.company_name, ticker)
    logger.info(
        f"  [{record.row_index}] {record.company_name}: "
        f"BSE={resolved.bse_scrip_code}, NSE={resolved.nse_symbol}, "
        f"method={resolved.resolution_method}"
    )

    # 3. Calculate target dates
    targets = get_target_dates(listing_date)

    # 4. Fetch prices for each interval
    for key, label, set_price, set_source, set_date in [
        ("1m", "1 Month", "price_1m", "source_1m", "actual_date_1m"),
        ("6m", "6 Months", "price_6m", "source_6m", "actual_date_6m"),
        ("12m", "1 Year", "price_12m", "source_12m", "actual_date_12m"),
    ]:
        target_date = targets[key]

        if target_date is None:
            logger.info(f"    {label}: Future date — skipping")
            if record.notes:
                record.notes += f"; {label}: future date"
            else:
                record.notes = f"{label}: future date"
            continue

        result = fetch_price(
            target_date=target_date,
            nse_symbol=resolved.nse_symbol,
            bse_scrip_code=resolved.bse_scrip_code,
            company_name=record.company_name,
        )

        if result.price is not None:
            setattr(record, set_price, result.price)
            setattr(record, set_source, result.source)
            setattr(record, set_date, result.actual_date)
            logger.info(f"    {label}: ₹{result.price} ({result.source}, {result.actual_date})")
        else:
            logger.warning(f"    {label}: FAILED — {result.error}")
            if record.notes:
                record.notes += f"; {label}: {result.error}"
            else:
                record.notes = f"{label}: {result.error}"

    return record


def main():
    """Main entry point."""
    logger.info("=" * 70)
    logger.info("Stock Price Fetcher for IPO Companies")
    logger.info(f"Date: {TODAY}")
    logger.info(f"Input: {INPUT_FILE}")
    logger.info(f"Output: {OUTPUT_FILE}")
    logger.info("=" * 70)

    # Read input
    records = read_input(INPUT_FILE)
    total = len(records)
    logger.info(f"Loaded {total} companies")

    # Process each company
    success_count = 0
    partial_count = 0
    fail_count = 0
    skip_count = 0

    for i, record in enumerate(records, 1):
        logger.info(f"\n[{i}/{total}] Processing: {record.company_name}")

        try:
            process_company(record)
        except Exception as e:
            logger.error(f"  EXCEPTION: {e}", exc_info=True)
            record.notes = f"Error: {e}"

        # Count results
        prices_filled = sum(
            1 for p in [record.price_1m, record.price_6m, record.price_12m]
            if p is not None
        )

        if "skipping" in record.notes.lower() or "missing" in record.notes.lower():
            skip_count += 1
        elif prices_filled == 3:
            success_count += 1
        elif prices_filled > 0:
            partial_count += 1
        else:
            fail_count += 1

        # Progress update every 20 companies
        if i % 20 == 0:
            logger.info(f"\n--- Progress: {i}/{total} processed ---")

    # Write output
    write_output(OUTPUT_FILE, records)

    # Summary
    logger.info("\n" + "=" * 70)
    logger.info("SUMMARY")
    logger.info(f"  Total companies:  {total}")
    logger.info(f"  Fully fetched:    {success_count}")
    logger.info(f"  Partially fetched: {partial_count}")
    logger.info(f"  Failed:           {fail_count}")
    logger.info(f"  Skipped:          {skip_count}")
    logger.info(f"  Output file:      {OUTPUT_FILE}")
    logger.info("=" * 70)


if __name__ == "__main__":
    main()
