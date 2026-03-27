"""
Moneycontrol ID Resolver
=========================
For each company, finds the Moneycontrol financials page URL.

Strategy:
1. Try scraping MC's stock quote page using NSE symbol to find financials link
2. If that fails, try common slug patterns from company name
3. Validate by checking if the consolidated P&L page returns data

Output: data/mc-mapping.xlsx
"""

import re
import sys
import time
import logging
from datetime import datetime

sys.path.insert(0, ".")

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Border, Side
from bs4 import BeautifulSoup

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler("data/mc_resolve_log.txt", mode="w", encoding="utf-8"),
    ],
)
logger = logging.getLogger(__name__)

SESSION = requests.Session()
SESSION.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "text/html,application/xhtml+xml",
    "Accept-Language": "en-US,en;q=0.9",
})


def slugify(name: str) -> str:
    """Convert company name to MC-style slug (lowercase, no spaces/specials)."""
    name = name.lower()
    # Remove common suffixes
    for suffix in ["limited", "ltd", "ltd.", "pvt", "private", "(india)", "india"]:
        name = name.replace(suffix, "")
    name = re.sub(r"\(.*?\)", "", name)  # Remove parenthetical
    name = re.sub(r"[^a-z0-9]", "", name)  # Keep only alphanumeric
    return name.strip()


def find_mc_link_from_stock_page(nse_symbol: str) -> dict | None:
    """
    Try to find MC financials URL by hitting the stock page with NSE symbol
    and extracting the financials link.
    """
    try:
        # MC redirects /stockpricequote pages; try searching via their sitemap-style URL
        url = f"https://www.moneycontrol.com/india/stockpricequote/_/{nse_symbol}"
        r = SESSION.get(url, timeout=15, allow_redirects=True)
        if r.status_code != 200:
            return None

        soup = BeautifulSoup(r.text, "html.parser")

        # Look for financials link in the page
        for a in soup.find_all("a", href=True):
            href = a["href"]
            if "/financials/" in href and "profit-loss" in href:
                # Extract slug and ID from URL like /financials/zomato/profit-lossVI/Z
                match = re.search(r"/financials/([^/]+)/(?:consolidated-)?profit-lossVI/([^/#?]+)", href)
                if match:
                    return {
                        "slug": match.group(1),
                        "mc_id": match.group(2),
                        "source_url": r.url,
                    }

        # Alternative: extract from the page's own URL after redirect
        match = re.search(r"/stockpricequote/[^/]+/([^/]+)/([^/#?]+)", r.url)
        if match:
            slug = match.group(1)
            mc_id = match.group(2)
            return {"slug": slug, "mc_id": mc_id, "source_url": r.url}

    except Exception as e:
        logger.debug(f"  Stock page failed for {nse_symbol}: {e}")

    return None


def try_slug_variations(company_name: str) -> dict | None:
    """
    Brute-force try common slug patterns from company name.
    MC slugs are typically the company name in lowercase without spaces.
    """
    slug = slugify(company_name)
    if not slug:
        return None

    # Try the slug with common MC ID patterns (first letter, first 2-3 letters, etc.)
    name_upper = re.sub(r"[^A-Z]", "", company_name.upper().replace("LIMITED", "").replace("LTD", ""))
    candidates = []

    # Try first 1, 2, 3 characters of the cleaned uppercase name
    for length in [1, 2, 3, 4]:
        if len(name_upper) >= length:
            candidates.append(name_upper[:length])

    # Also try the NSE symbol-like abbreviations
    words = re.sub(r"[^a-zA-Z ]", "", company_name).split()
    if len(words) >= 2:
        candidates.append("".join(w[0] for w in words[:3]).upper())

    seen = set()
    for mc_id in candidates:
        if mc_id in seen:
            continue
        seen.add(mc_id)

        url = f"https://www.moneycontrol.com/financials/{slug}/consolidated-profit-lossVI/{mc_id}"
        try:
            r = SESSION.get(url, timeout=10, allow_redirects=True)
            if r.status_code == 200 and len(r.text) > 100000:
                # Verify it has a financial table
                if "Profit/Loss For The Period" in r.text or "Net Profit" in r.text:
                    return {"slug": slug, "mc_id": mc_id, "source_url": url}
        except Exception:
            pass
        time.sleep(0.3)

    return None


def validate_mc_url(slug: str, mc_id: str) -> bool:
    """Check if the consolidated P&L page returns valid financial data."""
    url = f"https://www.moneycontrol.com/financials/{slug}/consolidated-profit-lossVI/{mc_id}"
    try:
        r = SESSION.get(url, timeout=10)
        return r.status_code == 200 and len(r.text) > 100000
    except Exception:
        return False


def read_ticker_mapping() -> list[dict]:
    """Read companies from ticker-mapping.xlsx."""
    wb = openpyxl.load_workbook("data/ticker-mapping.xlsx")
    ws = wb.active
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        rows.append({
            "name": row[0],
            "listed_date_str": row[1],
            "original_ticker": row[2],
            "nse_symbol": str(row[3]).strip() if row[3] else "",
            "bse_symbol": str(row[4]).strip() if row[4] else "",
            "yahoo_name": str(row[5]).strip() if row[5] else "",
            "status": str(row[6]).strip() if row[6] else "",
        })
    wb.close()
    return rows


def main():
    logger.info("=" * 60)
    logger.info("Moneycontrol ID Resolver")
    logger.info("=" * 60)

    companies = read_ticker_mapping()
    logger.info(f"Loaded {len(companies)} companies")

    results = []
    found = not_found = 0

    for idx, c in enumerate(companies):
        name = c["name"]
        nse = c["nse_symbol"]

        result = {
            "name": name,
            "listed_date": c["listed_date_str"],
            "nse_symbol": nse,
            "mc_slug": "",
            "mc_id": "",
            "mc_pl_url": "",
            "resolve_method": "",
            "status": "",
        }

        # Method 1: Try via stock page with NSE symbol
        if nse:
            logger.info(f"[{idx+1}/{len(companies)}] {name} — trying NSE symbol '{nse}'...")
            mc_info = find_mc_link_from_stock_page(nse)
            if mc_info:
                result["mc_slug"] = mc_info["slug"]
                result["mc_id"] = mc_info["mc_id"]
                result["mc_pl_url"] = f"https://www.moneycontrol.com/financials/{mc_info['slug']}/consolidated-profit-lossVI/{mc_info['mc_id']}"
                result["resolve_method"] = "nse_stock_page"
                result["status"] = "OK"
                found += 1
                logger.info(f"  ✅ Found: slug={mc_info['slug']}, id={mc_info['mc_id']}")
                results.append(result)
                time.sleep(0.5)
                continue

        # Method 2: Try slug variations from company name
        logger.info(f"  Trying slug variations for '{name}'...")
        mc_info = try_slug_variations(name)
        if mc_info:
            result["mc_slug"] = mc_info["slug"]
            result["mc_id"] = mc_info["mc_id"]
            result["mc_pl_url"] = f"https://www.moneycontrol.com/financials/{mc_info['slug']}/consolidated-profit-lossVI/{mc_info['mc_id']}"
            result["resolve_method"] = "slug_bruteforce"
            result["status"] = "OK"
            found += 1
            logger.info(f"  ✅ Found via slug: {mc_info['slug']}/{mc_info['mc_id']}")
        else:
            result["status"] = "NOT_FOUND"
            not_found += 1
            logger.warning(f"  ❌ Not found on Moneycontrol")

        results.append(result)
        time.sleep(0.5)

    # Write output
    _write_mapping("data/mc-mapping.xlsx", results)

    logger.info(f"\n{'=' * 60}")
    logger.info("SUMMARY")
    logger.info(f"  Total: {len(companies)}")
    logger.info(f"  ✅ Found:     {found}")
    logger.info(f"  ❌ Not found: {not_found}")
    logger.info(f"\n  Output: data/mc-mapping.xlsx")
    logger.info(f"{'=' * 60}")


def _write_mapping(filepath: str, results: list[dict]):
    """Write MC mapping to Excel."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "MC Mapping"

    headers = ["Company Name", "Listed Date", "NSE Symbol",
               "MC Slug", "MC ID", "MC P&L URL", "Method", "Status"]

    hfont = Font(bold=True, color="FFFFFF", size=10)
    hfill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    border = Border(left=Side("thin"), right=Side("thin"), top=Side("thin"), bottom=Side("thin"))
    ok_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    for col, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=h)
        cell.font = hfont
        cell.fill = hfill
        cell.border = border

    for row_idx, r in enumerate(results, 2):
        vals = [r["name"], r["listed_date"], r["nse_symbol"],
                r["mc_slug"], r["mc_id"], r["mc_pl_url"], r["resolve_method"], r["status"]]
        for col, v in enumerate(vals, 1):
            cell = ws.cell(row=row_idx, column=col, value=v)
            cell.border = border
            if r["status"] == "OK":
                cell.fill = ok_fill
            elif r["status"] == "NOT_FOUND":
                cell.fill = fail_fill

    for i, w in enumerate([40, 12, 14, 30, 8, 80, 18, 14], 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

    ws.freeze_panes = "A2"
    wb.save(filepath)
    logger.info(f"Written {len(results)} records to {filepath}")


if __name__ == "__main__":
    main()
