"""
Financial Data Fetcher — EBITDA (L-2) and PAT (L-2)
=====================================================
Fetches Operating Profit (EBITDA proxy) and Net Profit (PAT) from Screener.in
consolidated P&L. Falls back to Yahoo Finance.

L-2 = FY ending 2 years before the FY containing the listing date.
  E.g., listed Jul 2023 → listing FY ends Mar 2024 → L-2 = FY Mar 2022

Source: Screener.in (primary, uses NSE symbol directly in URL)
Fallback: Yahoo Finance (yfinance income_stmt)

Output: data/financials-data.xlsx
"""

import re
import sys
import math
import time
import logging
from datetime import date, datetime

sys.path.insert(0, ".")

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from bs4 import BeautifulSoup
import yfinance as yf

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("data/financials_log.txt", mode="w", encoding="utf-8"),
    ],
)
logger = logging.getLogger(__name__)

SESSION = requests.Session()
SESSION.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36",
})


# ──────────────────────────────────────────────────────────
# Date / FY helpers
# ──────────────────────────────────────────────────────────

def compute_l2_fy(listing_date: date) -> tuple[str, int]:
    """
    Returns (label, year) e.g., ("Mar 2022", 2022).
    Indian FY ends March 31.
    """
    listing_fy_end = listing_date.year + 1 if listing_date.month >= 4 else listing_date.year
    l2_year = listing_fy_end - 2
    return f"Mar {l2_year}", l2_year


def parse_listing_date(raw) -> date | None:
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


def parse_number(text: str) -> float | None:
    """Parse number from Screener.in format (e.g., '1,234' or '-372')."""
    text = text.strip().replace(",", "")
    if not text or text == "--" or text == "-":
        return None
    try:
        return float(text)
    except ValueError:
        return None


# ──────────────────────────────────────────────────────────
# Screener.in scraper
# ──────────────────────────────────────────────────────────

def fetch_screener(nse_symbol: str, target_fy_label: str) -> dict:
    """
    Scrape Screener.in consolidated P&L for a company.
    URL: https://www.screener.in/company/SYMBOL/consolidated/
    
    Returns dict with: operating_profit, net_profit, fy_found, screener_url, error
    """
    result = {
        "operating_profit": None, "net_profit": None,
        "fy_found": None, "screener_url": "", "error": None,
    }

    # Try consolidated first, then standalone
    for suffix in ["/consolidated/", "/"]:
        url = f"https://www.screener.in/company/{nse_symbol}{suffix}"
        try:
            r = SESSION.get(url, timeout=15)
            if r.status_code == 200:
                result["screener_url"] = url
                break
        except Exception as e:
            result["error"] = str(e)
            return result
    else:
        result["error"] = f"Screener.in returned 404 for {nse_symbol}"
        return result

    try:
        soup = BeautifulSoup(r.text, "html.parser")

        # Find the profit-loss section
        pl_section = soup.find("section", id="profit-loss")
        if not pl_section:
            result["error"] = "No profit-loss section found"
            return result

        table = pl_section.find("table")
        if not table:
            result["error"] = "No P&L table found"
            return result

        # Parse year headers from THEAD (more reliable than first TR)
        thead = table.find("thead")
        year_headers = []
        if thead:
            header_cells = thead.find_all("th")
            year_headers = [th.get_text(strip=True) for th in header_cells]

        # Filter out empty headers — if ALL are empty, it's a JS-rendered page (banks/NBFCs)
        non_empty = [h for h in year_headers if h]
        if not non_empty:
            result["error"] = "JS-rendered table (bank/NBFC) — data not available via scraping"
            return result

        # Find column index matching target FY (e.g., "Mar 2022")
        col_idx = None
        for i, yh in enumerate(year_headers):
            if target_fy_label in yh:
                col_idx = i
                result["fy_found"] = yh
                break

        if col_idx is None:
            result["error"] = f"FY '{target_fy_label}' not in columns: {year_headers}"
            return result

        # Parse data rows from TBODY
        tbody = table.find("tbody")
        data_rows = tbody.find_all("tr") if tbody else table.find_all("tr")[1:]

        for tr in data_rows:
            cells = tr.find_all(["td", "th"])
            if len(cells) <= col_idx:
                continue

            label = cells[0].get_text(strip=True).lower()

            if "operating profit" in label or "financing profit" in label:
                result["operating_profit"] = parse_number(cells[col_idx].get_text(strip=True))

            if "net profit" in label:
                result["net_profit"] = parse_number(cells[col_idx].get_text(strip=True))

    except Exception as e:
        result["error"] = str(e)

    return result


# ──────────────────────────────────────────────────────────
# yfinance fallback
# ──────────────────────────────────────────────────────────

def fetch_yf_financials(nse_symbol: str, target_year: int) -> dict:
    """
    Fallback: fetch EBITDA and Net Income from yfinance.
    Values are converted to crores (÷ 1e7).
    """
    result = {
        "operating_profit": None, "net_profit": None,
        "fy_found": None, "error": None,
    }

    try:
        ticker = yf.Ticker(f"{nse_symbol}.NS")
        inc = ticker.income_stmt

        if inc is None or inc.empty:
            result["error"] = "No income statement data"
            return result

        # Find matching column (year)
        target_col = None
        for col in inc.columns:
            col_date = col.date() if hasattr(col, "date") else col
            if hasattr(col_date, "year") and col_date.year == target_year:
                target_col = col
                result["fy_found"] = str(col_date)
                break

        if target_col is None:
            avail = [str(c.date().year) if hasattr(c, "date") else str(c) for c in inc.columns]
            result["error"] = f"Year {target_year} not in {avail}"
            return result

        # EBITDA
        if "EBITDA" in inc.index:
            val = inc.loc["EBITDA", target_col]
            if not math.isnan(val):
                result["operating_profit"] = round(val / 1e7, 2)  # → crores

        # Net Income
        for field in ["Net Income", "Net Income Common Stockholders"]:
            if field in inc.index:
                val = inc.loc[field, target_col]
                if not math.isnan(val):
                    result["net_profit"] = round(val / 1e7, 2)  # → crores
                    break

    except Exception as e:
        result["error"] = str(e)

    return result


# ──────────────────────────────────────────────────────────
# Read existing data
# ──────────────────────────────────────────────────────────

def read_filled_data() -> list[dict]:
    """Read companies from filled-data.xlsx."""
    wb = openpyxl.load_workbook("data/filled-data.xlsx")
    ws = wb.active
    companies = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        companies.append({
            "name": row[0],
            "listed_date": row[1],
            "ticker": row[2],
            "nse_symbol": str(row[12]).strip() if row[12] else "",
        })
    wb.close()
    return companies


# ──────────────────────────────────────────────────────────
# Main
# ──────────────────────────────────────────────────────────

def main():
    logger.info("=" * 60)
    logger.info("Financial Data Fetcher — EBITDA (L-2) & PAT (L-2)")
    logger.info("Fetching from BOTH Screener.in AND Yahoo Finance")
    logger.info("=" * 60)

    companies = read_filled_data()
    logger.info(f"Loaded {len(companies)} companies")

    results = []
    both_ok = screener_only = yf_only = neither = skipped = 0

    for idx, c in enumerate(companies):
        name = c["name"]
        nse = c["nse_symbol"]

        listing_date = parse_listing_date(c["listed_date"])

        row = {
            "name": name,
            "nse_symbol": nse,
            "fy_l2": "",
            # Screener.in data
            "sc_ebitda": None, "sc_pat": None, "sc_fy": "",
            "sc_link": "", "sc_error": "",
            # Yahoo Finance data
            "yf_ebitda": None, "yf_pat": None, "yf_fy": "",
            "yf_link": "", "yf_error": "",
            # Status
            "notes": "",
            "row_status": "",
        }

        if listing_date is None:
            row["notes"] = "No listing date — cannot compute L-2"
            row["row_status"] = "skipped"
            skipped += 1
            results.append(row)
            logger.info(f"[{idx+1}/{len(companies)}] {name}: SKIP (no date)")
            continue

        if not nse:
            row["notes"] = "No NSE symbol available"
            row["row_status"] = "skipped"
            skipped += 1
            results.append(row)
            logger.info(f"[{idx+1}/{len(companies)}] {name}: SKIP (no symbol)")
            continue

        target_fy_label, target_year = compute_l2_fy(listing_date)
        row["fy_l2"] = target_fy_label
        logger.info(f"[{idx+1}/{len(companies)}] {name} (listed {listing_date}) → L-2 = {target_fy_label}")

        # ── Source 1: Screener.in ──
        sc = fetch_screener(nse, target_fy_label)
        row["sc_link"] = sc["screener_url"]
        sc_ok = False
        if sc["operating_profit"] is not None or sc["net_profit"] is not None:
            row["sc_ebitda"] = sc["operating_profit"]
            row["sc_pat"] = sc["net_profit"]
            row["sc_fy"] = sc["fy_found"] or target_fy_label
            sc_ok = True
            logger.info(f"  ✅ Screener: EBITDA={sc['operating_profit']}, PAT={sc['net_profit']}")
        else:
            row["sc_error"] = sc["error"] or "No data"
            logger.info(f"  ❌ Screener: {sc['error']}")

        time.sleep(0.5)

        # ── Source 2: Yahoo Finance ──
        row["yf_link"] = f"https://finance.yahoo.com/quote/{nse}.NS/financials/"
        yf_res = fetch_yf_financials(nse, target_year)
        yf_ok_flag = False
        if yf_res["operating_profit"] is not None or yf_res["net_profit"] is not None:
            row["yf_ebitda"] = yf_res["operating_profit"]
            row["yf_pat"] = yf_res["net_profit"]
            row["yf_fy"] = yf_res["fy_found"] or str(target_year)
            yf_ok_flag = True
            logger.info(f"  ✅ YFinance: EBITDA={yf_res['operating_profit']}, PAT={yf_res['net_profit']}")
        else:
            row["yf_error"] = yf_res["error"] or "No data"
            logger.info(f"  ❌ YFinance: {yf_res['error']}")

        # Determine status
        if sc_ok and yf_ok_flag:
            row["row_status"] = "both"
            both_ok += 1
        elif sc_ok:
            row["row_status"] = "screener_only"
            screener_only += 1
        elif yf_ok_flag:
            row["row_status"] = "yf_only"
            yf_only += 1
        else:
            row["row_status"] = "failed"
            row["notes"] = f"Screener: {row['sc_error']} | YF: {row['yf_error']}"
            neither += 1

        results.append(row)
        time.sleep(0.3)

    # Write output
    _write_output("data/financials-data.xlsx", results)

    logger.info(f"\n{'=' * 60}")
    logger.info("SUMMARY")
    logger.info(f"  Total:              {len(companies)}")
    logger.info(f"  ✅ Both sources:     {both_ok}")
    logger.info(f"  🟢 Screener only:   {screener_only}")
    logger.info(f"  🟡 YFinance only:   {yf_only}")
    logger.info(f"  ❌ Neither:          {neither}")
    logger.info(f"  ⬜ Skipped:          {skipped}")
    logger.info(f"\n  Output: data/financials-data.xlsx")
    logger.info(f"{'=' * 60}")


# ──────────────────────────────────────────────────────────
# Excel output
# ──────────────────────────────────────────────────────────

FILLS = {
    "both":          PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"),  # Green
    "screener_only": PatternFill(start_color="BDD7EE", end_color="BDD7EE", fill_type="solid"),  # Blue
    "yf_only":       PatternFill(start_color="FFD966", end_color="FFD966", fill_type="solid"),   # Yellow
    "failed":        PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid"),   # Red
    "skipped":       PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid"),   # Grey
}


def _write_output(filepath: str, results: list[dict]):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "EBITDA & PAT (L-2)"

    headers = [
        "Company Name", "NSE Symbol", "L-2 FY",
        # Screener.in columns
        "Screener\nEBITDA (₹ Cr)", "Screener\nPAT (₹ Cr)", "Screener\nFY",
        "Screener\nVerify",
        # Yahoo Finance columns
        "Yahoo\nEBITDA (₹ Cr)", "Yahoo\nPAT (₹ Cr)", "Yahoo\nFY",
        "Yahoo\nVerify",
        # Notes
        "Notes",
    ]

    hfont = Font(bold=True, color="FFFFFF", size=10)
    hfill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    # Screener header = green tint, Yahoo header = orange tint
    sc_hfill = PatternFill(start_color="548235", end_color="548235", fill_type="solid")
    yf_hfill = PatternFill(start_color="BF8F00", end_color="BF8F00", fill_type="solid")
    halign = Alignment(horizontal="center", vertical="center", wrap_text=True)
    link_font = Font(color="0563C1", underline="single", size=10)
    border = Border(left=Side("thin"), right=Side("thin"), top=Side("thin"), bottom=Side("thin"))

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = hfont
        cell.alignment = halign
        cell.border = border
        # Color-code header groups
        if 4 <= col <= 7:
            cell.fill = sc_hfill
        elif 8 <= col <= 11:
            cell.fill = yf_hfill
        else:
            cell.fill = hfill

    for row_idx, r in enumerate(results, 2):
        vals = [
            r["name"], r["nse_symbol"], r["fy_l2"],
            # Screener
            r["sc_ebitda"] if r["sc_ebitda"] is not None else "NA",
            r["sc_pat"] if r["sc_pat"] is not None else "NA",
            r["sc_fy"],
            "Verify" if r["sc_link"] else "",
            # Yahoo
            r["yf_ebitda"] if r["yf_ebitda"] is not None else "NA",
            r["yf_pat"] if r["yf_pat"] is not None else "NA",
            r["yf_fy"],
            "Verify" if r["yf_link"] else "",
            # Notes
            r["notes"],
        ]

        fill = FILLS.get(r.get("row_status", ""))

        for col, v in enumerate(vals, 1):
            cell = ws.cell(row=row_idx, column=col, value=v)
            cell.border = border
            cell.alignment = Alignment(vertical="center")
            if fill:
                cell.fill = fill

        # Hyperlinks
        if r["sc_link"]:
            c = ws.cell(row=row_idx, column=7)
            c.hyperlink = r["sc_link"]
            c.font = link_font
        if r["yf_link"]:
            c = ws.cell(row=row_idx, column=11)
            c.hyperlink = r["yf_link"]
            c.font = link_font

    widths = [40, 14, 12, 16, 16, 12, 10, 16, 16, 12, 10, 55]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws.freeze_panes = "A2"

    # Legend sheet
    leg = wb.create_sheet("Legend")
    legend_data = [
        ("both",          "🟢", "Data found on BOTH Screener.in and Yahoo Finance"),
        ("screener_only", "🔵", "Data found on Screener.in only"),
        ("yf_only",       "🟡", "Data found on Yahoo Finance only"),
        ("failed",        "🔴", "No data found on either source"),
        ("skipped",       "⬜", "Skipped — no listing date or NSE symbol"),
    ]
    leg.cell(row=1, column=1, value="").font = Font(bold=True)
    leg.cell(row=1, column=2, value="Status").font = Font(bold=True)
    leg.cell(row=1, column=3, value="Description").font = Font(bold=True)
    for i, (key, emoji, desc) in enumerate(legend_data, 2):
        leg.cell(row=i, column=1, value=emoji).border = border
        c = leg.cell(row=i, column=2, value=key)
        c.fill = FILLS[key]
        c.border = border
        leg.cell(row=i, column=3, value=desc).border = border
    leg.column_dimensions["A"].width = 6
    leg.column_dimensions["B"].width = 18
    leg.column_dimensions["C"].width = 55

    wb.save(filepath)
    logger.info(f"Written {len(results)} records to {filepath}")


if __name__ == "__main__":
    main()
