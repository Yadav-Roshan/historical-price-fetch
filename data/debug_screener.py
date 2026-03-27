"""Debug: check thead/tbody structure for IRFC (bank) vs PAYTM (non-bank)."""
import requests
from bs4 import BeautifulSoup

s = requests.Session()
s.headers.update({"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"})

for sym in ["IRFC", "PAYTM"]:
    r = s.get(f"https://www.screener.in/company/{sym}/consolidated/", timeout=15)
    soup = BeautifulSoup(r.text, "html.parser")
    pl = soup.find("section", id="profit-loss")
    print(f"\n{'='*60}")
    print(f"{sym}")
    print(f"{'='*60}")
    
    if not pl:
        print("  No profit-loss section")
        continue
    
    # Check thead
    thead = pl.find("thead")
    if thead:
        for tr in thead.find_all("tr"):
            cells = tr.find_all(["th", "td"])
            texts = [c.get_text(strip=True) for c in cells[:10]]
            dkeys = [c.get("data-date-key", "") for c in cells[:10]]
            print(f"  THEAD texts: {texts}")
            print(f"  THEAD dkeys: {dkeys}")
    else:
        print("  No THEAD")

    # Check tbody
    tbody = pl.find("tbody")
    if tbody:
        rows = tbody.find_all("tr")
        print(f"  TBODY: {len(rows)} rows")
        for tr in rows[:3]:
            cells = tr.find_all(["th", "td"])
            texts = [c.get_text(strip=True) for c in cells[:10]]
            dkeys = [c.get("data-date-key", "") for c in cells[:10]]
            print(f"    texts: {texts}")
            print(f"    dkeys: {dkeys}")
    else:
        print("  No TBODY")
        # Fall back to direct table rows
        table = pl.find("table")
        rows = table.find_all("tr")
        print(f"  Direct rows: {len(rows)}")
        for tr in rows[:5]:
            cells = tr.find_all(["th", "td"])
            texts = [c.get_text(strip=True) for c in cells[:10]]
            dkeys = [c.get("data-date-key", "") for c in cells[:10]]
            print(f"    texts: {texts}")
            print(f"    dkeys: {dkeys}")
