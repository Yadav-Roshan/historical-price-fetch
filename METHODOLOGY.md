# How Stock Prices Were Fetched — Summary

## Data Source

All stock prices were fetched from **Yahoo Finance**, which aggregates data from both:
- **NSE** (National Stock Exchange of India)
- **BSE** (Bombay Stock Exchange)

Yahoo Finance is one of the most widely used financial data platforms globally and provides historical price data for Indian stocks using standard exchange suffixes (`.NS` for NSE, `.BO` for BSE).

---

## Process (Two Steps)

### Step 1: Ticker Verification (`resolve_tickers.py`)

Before fetching any prices, we first verified that each company's ticker symbol is correct on both NSE and BSE.

- For each of the 320 companies, we checked if the ticker exists on **NSE** and **BSE** via Yahoo Finance
- We also matched the **company name** returned by Yahoo Finance against the name in our Excel sheet
- This produced `ticker-mapping.xlsx` — a mapping of each company to its verified NSE and BSE symbols
- Companies where the name didn't match were flagged as **"Name Mismatch"** for manual review

**Results:** 285 matched perfectly, 17 had name mismatches, 18 were not found on either exchange.

### Step 2: Price Fetching (`fetch_prices.py`)

For each company with a verified ticker:

1. **Calculate target dates** — listing date + 1 month, + 6 months, + 12 months
2. **Handle holidays** — if the target date falls on a weekend or market holiday, shift to the next trading day
3. **Fetch the closing price** on that date from Yahoo Finance (NSE first, BSE as fallback)
4. **Record the source** — which exchange (NSE/BSE) the price came from

---

## How Holidays Are Handled

Indian stock market holidays (for 2021–2026) are hardcoded based on official NSE/BSE holiday circulars. If a target date falls on a weekend (Saturday/Sunday) or a market holiday, the program automatically uses the **next available trading day's closing price**.

---

## Output File (`filled-data.xlsx`)

The output Excel has:
- **Price columns** — closing price at 1 month, 6 months, and 1 year after listing
- **Source columns** — whether the price came from NSE or BSE
- **Actual date columns** — the exact trading date used (may differ from target if holiday)
- **Yahoo Finance Name** — the company name as it appears on Yahoo Finance
- **Verification links** — clickable links to Yahoo Finance for manual cross-checking
- **Color coding** — green (success), blue (partial), yellow (name mismatch), grey (skipped), etc.
- **Legend sheet** — explains all the color codes

---

## Limitations

1. **Yahoo Finance data** — while generally reliable, it may occasionally have minor discrepancies compared to official exchange records
2. **Name mismatches** — 17 companies had different names on Yahoo Finance vs the input sheet; their data was fetched but flagged for manual verification
3. **Not found** — 18 companies could not be found on either NSE or BSE via Yahoo Finance (possibly unlisted, delisted, or using a different ticker)
4. **March 2026 listings** — companies listed in March 2026 don't have 1-month/6-month/12-month data yet, so they remain as NA
