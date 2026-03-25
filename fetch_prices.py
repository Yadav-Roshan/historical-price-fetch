"""
Price Fetching Script
======================
Reads ticker-mapping.xlsx (from resolve_tickers.py), fetches closing prices
at +1 month, +6 months, +12 months after listing using yfinance.

For each company:
  - Uses NSE symbol (.NS) as primary, BSE symbol (.BO) as fallback
  - Skips companies with NOT_FOUND status (puts NA)
  - Name-mismatched companies ARE fetched and flagged yellow/orange
  - Skips companies listed in March 2026 (puts NA)
  - If target date is in the future, puts NA
  - Adds Yahoo Finance links for verification

Color coding (see Legend sheet):
  🟢 Green       = All prices fetched successfully
  🔵 Light blue  = Partial (some prices fetched, others future/unavailable)
  🔴 Red         = Fetch attempted but failed entirely
  🟡 Yellow      = Name mismatch, all prices fetched (verify company)
  🟠 Orange      = Name mismatch, partial fetch
  ⬜ Grey        = Skipped — ticker not found on NSE/BSE
  🟣 Lavender    = Skipped — listing date missing in input
  ❄️ Pale blue   = Skipped — listed in March 2026 (too recent)

Outputs: data/filled-data.xlsx
"""

import sys
import time
import logging
from datetime import date, datetime, timedelta

sys.path.insert(0, ".")

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
import yfinance as yf
from dateutil.relativedelta import relativedelta

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("data/fetch_log.txt", mode="w", encoding="utf-8"),
    ],
)
logger = logging.getLogger(__name__)

TODAY = date(2026, 3, 26)
SKIP_MONTH = date(2026, 3, 1)

# ---------------------------------------------------------------------------
# Market holidays (NSE/BSE) 2021-2027
# ---------------------------------------------------------------------------
MARKET_HOLIDAYS = {
    # 2021
    date(2021, 1, 26), date(2021, 3, 11), date(2021, 3, 29),
    date(2021, 4, 2), date(2021, 4, 14), date(2021, 4, 21),
    date(2021, 5, 13), date(2021, 7, 21), date(2021, 8, 19),
    date(2021, 9, 10), date(2021, 10, 15), date(2021, 11, 4),
    date(2021, 11, 5), date(2021, 11, 19),
    # 2022
    date(2022, 1, 26), date(2022, 3, 1), date(2022, 3, 18),
    date(2022, 4, 14), date(2022, 4, 15), date(2022, 5, 3),
    date(2022, 8, 9), date(2022, 8, 15), date(2022, 8, 31),
    date(2022, 10, 5), date(2022, 10, 24), date(2022, 10, 26),
    date(2022, 11, 8),
    # 2023
    date(2023, 1, 26), date(2023, 3, 7), date(2023, 3, 30),
    date(2023, 4, 4), date(2023, 4, 7), date(2023, 4, 14),
    date(2023, 5, 1), date(2023, 6, 28), date(2023, 6, 29),
    date(2023, 8, 15), date(2023, 9, 19), date(2023, 10, 2),
    date(2023, 10, 24), date(2023, 11, 14), date(2023, 11, 27),
    date(2023, 12, 25),
    # 2024
    date(2024, 1, 22), date(2024, 1, 26), date(2024, 3, 8),
    date(2024, 3, 25), date(2024, 3, 29), date(2024, 4, 11),
    date(2024, 4, 14), date(2024, 4, 17), date(2024, 4, 21),
    date(2024, 5, 1), date(2024, 5, 20), date(2024, 5, 23),
    date(2024, 6, 17), date(2024, 7, 17), date(2024, 8, 15),
    date(2024, 10, 2), date(2024, 11, 1), date(2024, 11, 15),
    date(2024, 11, 20), date(2024, 12, 25),
    # 2025
    date(2025, 2, 26), date(2025, 3, 14), date(2025, 3, 31),
    date(2025, 4, 10), date(2025, 4, 14), date(2025, 4, 18),
    date(2025, 5, 1), date(2025, 8, 15), date(2025, 8, 27),
    date(2025, 10, 2), date(2025, 10, 21), date(2025, 10, 22),
    date(2025, 11, 5), date(2025, 11, 26), date(2025, 12, 25),
    # 2026
    date(2026, 1, 26), date(2026, 2, 17), date(2026, 3, 19),
    date(2026, 3, 20), date(2026, 3, 25), date(2026, 4, 3),
    date(2026, 4, 14), date(2026, 5, 1), date(2026, 5, 25),
    date(2026, 7, 7), date(2026, 8, 15), date(2026, 8, 17),
    date(2026, 10, 2), date(2026, 10, 20), date(2026, 11, 9),
    date(2026, 11, 16), date(2026, 11, 25), date(2026, 12, 25),
}


def next_trading_day(d: date) -> date:
    """Shift to next trading day if weekend or holiday."""
    while d.weekday() >= 5 or d in MARKET_HOLIDAYS:
        d += timedelta(days=1)
    return d


def get_target_dates(listing_date: date) -> dict[str, date | None]:
    """Calculate target dates. None if in the future."""
    result = {}
    for key, months in [("1m", 1), ("6m", 6), ("12m", 12)]:
        raw = listing_date + relativedelta(months=months)
        td = next_trading_day(raw)
        result[key] = td if td <= TODAY else None
    return result


def parse_listing_date(raw) -> date | None:
    """Parse listing date from various formats."""
    if raw is None or str(raw).strip() in ("", "—", "-", "NA"):
        return None
    if isinstance(raw, datetime):
        return raw.date()
    if isinstance(raw, date):
        return raw
    if isinstance(raw, str):
        for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                return datetime.strptime(raw.strip(), fmt).date()
            except ValueError:
                continue
    return None


def fetch_prices_for_company(
    yf_symbol: str,
    target_dates: dict[str, date | None],
) -> dict[str, dict]:
    """
    Fetch closing prices for a company at the given target dates.
    Makes ONE yfinance call covering the full date range.
    """
    results = {}

    valid_dates = {k: v for k, v in target_dates.items() if v is not None}
    if not valid_dates:
        return {k: {"price": None, "date": None, "error": "future"} for k in target_dates}

    min_date = min(valid_dates.values())
    max_date = max(valid_dates.values()) + timedelta(days=10)

    try:
        ticker = yf.Ticker(yf_symbol)
        df = ticker.history(start=min_date.isoformat(), end=max_date.isoformat())

        if df is None or df.empty:
            return {
                k: {"price": None, "date": None, "error": f"no data from {yf_symbol}"}
                for k in target_dates
            }

        df.index = df.index.tz_localize(None)

        for key in target_dates:
            td = target_dates[key]
            if td is None:
                results[key] = {"price": None, "date": None, "error": "future"}
                continue

            mask = df.index.date >= td
            matching = df[mask]

            if not matching.empty:
                row = matching.iloc[0]
                actual_date = matching.index[0].date()
                close_price = round(float(row["Close"]), 2)
                results[key] = {"price": close_price, "date": actual_date, "error": None}
            else:
                results[key] = {"price": None, "date": None, "error": f"no data at {td}"}

    except Exception as e:
        return {
            k: {"price": None, "date": None, "error": str(e)}
            for k in target_dates
        }

    return results


def build_yahoo_link(symbol: str, target_date: date | None = None) -> str:
    """Build a Yahoo Finance URL for manual verification, optionally around a specific date."""
    if target_date is None:
        return f"https://finance.yahoo.com/quote/{symbol}/history/"
    import calendar
    # Show a 5-day window around the target date
    d1 = target_date - timedelta(days=2)
    d2 = target_date + timedelta(days=3)
    p1 = int(calendar.timegm(d1.timetuple()))
    p2 = int(calendar.timegm(d2.timetuple()))
    return f"https://finance.yahoo.com/quote/{symbol}/history/?period1={p1}&period2={p2}"


def read_ticker_mapping(filepath: str) -> list[dict]:
    """Read the ticker mapping Excel."""
    wb = openpyxl.load_workbook(filepath)
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        rows.append({
            "name": row[0],
            "listed_date_str": row[1],
            "original_ticker": row[2],
            "nse_symbol": row[3] if row[3] else "",
            "bse_symbol": row[4] if row[4] else "",
            "yahoo_name": row[5] if row[5] else "",
            "status": row[6] if row[6] else "",
        })
    wb.close()
    return rows


def main():
    logger.info("=" * 60)
    logger.info("Price Fetching Script")
    logger.info(f"Today: {TODAY}")
    logger.info("=" * 60)

    companies = read_ticker_mapping("data/ticker-mapping.xlsx")
    logger.info(f"Loaded {len(companies)} companies from ticker mapping")

    results = []
    success = partial = failed = skipped = 0

    for idx, c in enumerate(companies):
        name = c["name"]
        status = c["status"]
        nse = c["nse_symbol"].strip() if c["nse_symbol"] else ""
        bse = c["bse_symbol"].strip() if c["bse_symbol"] else ""
        yahoo_name = c["yahoo_name"].strip() if c["yahoo_name"] else ""

        listing_date = parse_listing_date(c["listed_date_str"])

        is_mismatch = "MISMATCH" in status

        row = {
            "name": name,
            "listed_date": c["listed_date_str"],
            "original_ticker": c["original_ticker"],
            "nse_symbol": nse,
            "bse_symbol": bse,
            "yahoo_name": yahoo_name,
            "is_mismatch": is_mismatch,
            "price_1m": None, "price_6m": None, "price_12m": None,
            "source_1m": "", "source_6m": "", "source_12m": "",
            "actual_date_1m": "", "actual_date_6m": "", "actual_date_12m": "",
            "notes": "",
            "row_status": "",
            "yf_link_1m": "",
            "yf_link_6m": "",
            "yf_link_12m": "",
        }

        # --- Skip: ticker not found on either exchange ---
        if not status.startswith("OK") and not is_mismatch:
            row["notes"] = f"SKIPPED — Ticker not found on NSE or BSE ({status})"
            row["row_status"] = "skipped_not_found"
            skipped += 1
            results.append(row)
            logger.info(f"[{idx+1}/{len(companies)}] {name}: SKIP ({status})")
            continue

        # --- Flag mismatch but continue fetching ---
        if is_mismatch:
            row["notes"] = (
                f"⚠️ NAME MISMATCH — "
                f"Excel: '{name}' | Yahoo Finance: '{yahoo_name}'. "
                f"Verify this is the correct company."
            )
            logger.info(
                f"[{idx+1}/{len(companies)}] {name}: "
                f"MISMATCH (yahoo: {yahoo_name}) — fetching anyway"
            )

        # --- Skip: missing listing date ---
        if listing_date is None:
            row["notes"] = "SKIPPED — Listing date is missing (shown as '—' in input)"
            row["row_status"] = "skipped_no_date"
            skipped += 1
            results.append(row)
            logger.info(f"[{idx+1}/{len(companies)}] {name}: SKIP (no listing date)")
            continue

        # --- Skip: listed in March 2026 ---
        if listing_date >= SKIP_MONTH:
            row["notes"] = "SKIPPED — Listed in March 2026, price data not yet available"
            row["row_status"] = "skipped_future"
            skipped += 1
            results.append(row)
            logger.info(f"[{idx+1}/{len(companies)}] {name}: SKIP (Mar 2026)")
            continue

        # Calculate target dates
        targets = get_target_dates(listing_date)

        # Determine yfinance symbol: prefer NSE, fallback BSE
        if nse:
            yf_symbol = f"{nse}.NS"
            exchange = "NSE"
        elif bse:
            yf_symbol = f"{bse}.BO"
            exchange = "BSE"
        else:
            row["notes"] = "SKIPPED — No valid NSE or BSE symbol available"
            row["row_status"] = "skipped_not_found"
            skipped += 1
            results.append(row)
            continue

        # Fetch prices
        logger.info(f"[{idx+1}/{len(companies)}] {name} ({yf_symbol})")
        prices = fetch_prices_for_company(yf_symbol, targets)

        # If NSE failed, try BSE
        all_failed = all(
            p["price"] is None and p.get("error") != "future"
            for p in prices.values()
        )
        if all_failed and nse and bse:
            yf_symbol = f"{bse}.BO"
            exchange = "BSE"
            logger.info(f"  NSE failed, trying BSE: {yf_symbol}")
            prices = fetch_prices_for_company(yf_symbol, targets)
        elif all_failed and nse:
            yf_symbol_bo = f"{nse}.BO"
            logger.info(f"  .NS failed, trying .BO: {yf_symbol_bo}")
            prices_bo = fetch_prices_for_company(yf_symbol_bo, targets)
            if any(p["price"] is not None for p in prices_bo.values()):
                prices = prices_bo
                yf_symbol = yf_symbol_bo
                exchange = "BSE"

        # Yahoo Finance links for verification (one per date point)

        # Fill results
        filled_count = 0
        fetch_notes = []

        for key, label, price_col, source_col, date_col in [
            ("1m", "1M", "price_1m", "source_1m", "actual_date_1m"),
            ("6m", "6M", "price_6m", "source_6m", "actual_date_6m"),
            ("12m", "12M", "price_12m", "source_12m", "actual_date_12m"),
        ]:
            p = prices.get(key, {"price": None, "date": None, "error": "missing"})

            if p["price"] is not None:
                row[price_col] = p["price"]
                row[source_col] = exchange
                row[date_col] = str(p["date"]) if p["date"] else ""
                row[f"yf_link_{key}"] = build_yahoo_link(yf_symbol, p["date"])
                filled_count += 1
                logger.info(f"  {label}: ₹{p['price']} ({exchange}, {p['date']})")
            elif p.get("error") == "future":
                logger.info(f"  {label}: future date")
                fetch_notes.append(f"{label}: target date is in the future")
            else:
                logger.warning(f"  {label}: FAILED ({p.get('error', 'unknown')})")
                fetch_notes.append(f"{label}: FAILED — {p.get('error', 'unknown')}")

        # Build final notes (preserve mismatch note if present)
        fetch_note_str = "; ".join(fetch_notes)
        if row["notes"] and fetch_note_str:
            row["notes"] += " | " + fetch_note_str
        elif fetch_note_str:
            row["notes"] = fetch_note_str

        # Determine row status
        expected = sum(1 for v in targets.values() if v is not None)
        if filled_count == expected and expected > 0:
            success += 1
            row["row_status"] = "mismatch_full" if is_mismatch else "full"
            if not row["notes"]:
                row["notes"] = f"✅ All {expected} prices fetched from {exchange} ({yf_symbol})"
        elif filled_count > 0:
            partial += 1
            row["row_status"] = "mismatch_partial" if is_mismatch else "partial"
            row["notes"] += f" | Fetched {filled_count}/{expected} prices"
        else:
            failed += 1
            row["row_status"] = "mismatch_failed" if is_mismatch else "failed"
            row["notes"] += f" | ❌ FAILED: Could not fetch any prices from {yf_symbol}"

        time.sleep(0.3)
        results.append(row)

    # Write output
    _write_output("data/filled-data.xlsx", results)

    logger.info(f"\n{'=' * 60}")
    logger.info("SUMMARY")
    logger.info(f"  Total:     {len(companies)}")
    logger.info(f"  ✅ Full:    {success}")
    logger.info(f"  🟡 Partial: {partial}")
    logger.info(f"  ❌ Failed:  {failed}")
    logger.info(f"  ⬜ Skipped: {skipped}")
    logger.info(f"\n  Output: data/filled-data.xlsx")
    logger.info(f"  Log:    data/fetch_log.txt")
    logger.info(f"{'=' * 60}")


# ---------------------------------------------------------------------------
# EXCEL OUTPUT
# ---------------------------------------------------------------------------

# Color fills for each status
FILLS = {
    "full":              PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),
    "partial":           PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid"),
    "failed":            PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"),
    "mismatch_full":     PatternFill(start_color="FFD966", end_color="FFD966", fill_type="solid"),
    "mismatch_partial":  PatternFill(start_color="F4B084", end_color="F4B084", fill_type="solid"),
    "mismatch_failed":   PatternFill(start_color="FF9999", end_color="FF9999", fill_type="solid"),
    "skipped_not_found": PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"),
    "skipped_no_date":   PatternFill(start_color="E2BFEE", end_color="E2BFEE", fill_type="solid"),
    "skipped_future":    PatternFill(start_color="D6E4F0", end_color="D6E4F0", fill_type="solid"),
}

LEGEND = [
    ("full",              "🟢", "All prices fetched successfully"),
    ("partial",           "🔵", "Some prices fetched (others are future or unavailable)"),
    ("failed",            "🔴", "Price fetch attempted but failed entirely"),
    ("mismatch_full",     "🟡", "Name mismatch — all prices fetched (VERIFY company is correct)"),
    ("mismatch_partial",  "🟠", "Name mismatch — some prices fetched (VERIFY company is correct)"),
    ("mismatch_failed",   "🔴🟡", "Name mismatch — price fetch failed (VERIFY company)"),
    ("skipped_not_found", "⬜", "Skipped — ticker not found on NSE or BSE"),
    ("skipped_no_date",   "🟣", "Skipped — listing date missing in input data"),
    ("skipped_future",    "❄️", "Skipped — listed in March 2026, data not yet available"),
]


def _write_output(filepath: str, results: list[dict]):
    """Write results to Excel with color coding, verification links, and legend."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "IPO Stock Prices"

    headers = [
        "Company Name", "Listed Date", "Ticker Symbol",
        "Price After\n1 Month (₹)", "Price After\n6 Months (₹)", "Price After\n1 Year (₹)",
        "Source (1M)", "Source (6M)", "Source (12M)",
        "Actual Date (1M)", "Actual Date (6M)", "Actual Date (12M)",
        "NSE Symbol", "BSE Symbol", "Yahoo Finance Name",
        "Verify 1M", "Verify 6M", "Verify 12M", "Notes",
    ]

    header_font = Font(bold=True, color="FFFFFF", size=10)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    link_font = Font(color="0563C1", underline="single", size=10)
    thin_border = Border(
        left=Side(style="thin"), right=Side(style="thin"),
        top=Side(style="thin"), bottom=Side(style="thin"),
    )

    # Write headers
    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    # Write data rows
    for row_idx, r in enumerate(results, 2):
        link_1m = r.get("yf_link_1m", "")
        link_6m = r.get("yf_link_6m", "")
        link_12m = r.get("yf_link_12m", "")

        values = [
            r["name"], r["listed_date"], r["original_ticker"],
            r["price_1m"] if r["price_1m"] is not None else "NA",
            r["price_6m"] if r["price_6m"] is not None else "NA",
            r["price_12m"] if r["price_12m"] is not None else "NA",
            r["source_1m"], r["source_6m"], r["source_12m"],
            r["actual_date_1m"], r["actual_date_6m"], r["actual_date_12m"],
            r["nse_symbol"], r["bse_symbol"],
            r.get("yahoo_name", ""),
            "Verify" if link_1m else "",
            "Verify" if link_6m else "",
            "Verify" if link_12m else "",
            r["notes"],
        ]

        row_fill = FILLS.get(r.get("row_status", ""))

        for col, v in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col, value=v)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center")
            if row_fill:
                cell.fill = row_fill

        # Add hyperlinks for the 3 verification link columns (cols 16, 17, 18)
        for col_num, link in [(16, link_1m), (17, link_6m), (18, link_12m)]:
            if link:
                cell = ws.cell(row=row_idx, column=col_num)
                cell.hyperlink = link
                cell.font = link_font

    # Column widths
    widths = [40, 12, 14, 16, 16, 16, 8, 8, 8, 12, 12, 12, 14, 14, 35, 10, 10, 10, 70]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws.freeze_panes = "A2"

    # --- Legend sheet ---
    leg = wb.create_sheet("Legend")
    leg.column_dimensions["A"].width = 6
    leg.column_dimensions["B"].width = 22
    leg.column_dimensions["C"].width = 65

    leg.cell(row=1, column=1, value="").font = Font(bold=True)
    leg.cell(row=1, column=2, value="Status").font = Font(bold=True)
    leg.cell(row=1, column=3, value="Description").font = Font(bold=True)
    for col in range(1, 4):
        leg.cell(row=1, column=col).border = thin_border
        leg.cell(row=1, column=col).fill = header_fill
        leg.cell(row=1, column=col).font = header_font

    for i, (key, emoji, desc) in enumerate(LEGEND, 2):
        cell_a = leg.cell(row=i, column=1, value=emoji)
        cell_a.alignment = Alignment(horizontal="center")
        cell_a.border = thin_border

        cell_b = leg.cell(row=i, column=2, value=key)
        cell_b.fill = FILLS[key]
        cell_b.border = thin_border

        cell_c = leg.cell(row=i, column=3, value=desc)
        cell_c.border = thin_border

    wb.save(filepath)
    logger.info(f"Written {len(results)} records to {filepath}")


if __name__ == "__main__":
    main()
