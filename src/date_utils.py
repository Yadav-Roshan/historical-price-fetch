"""
Date utilities for calculating target dates and handling market holidays.
"""

from datetime import date, datetime, timedelta
from dateutil.relativedelta import relativedelta


# NSE/BSE market holidays for 2021-2026 (publicly published by exchanges)
# Source: NSE India circulars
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

TODAY = date(2026, 3, 25)


def is_trading_day(d: date) -> bool:
    """Check if a given date is a trading day (not weekend, not holiday)."""
    if d.weekday() >= 5:  # Saturday=5, Sunday=6
        return False
    if d in MARKET_HOLIDAYS:
        return False
    return True


def get_next_trading_day(d: date) -> date:
    """Return the given date if it's a trading day, otherwise the next trading day."""
    while not is_trading_day(d):
        d += timedelta(days=1)
    return d


def get_target_dates(listing_date: date) -> dict:
    """
    Calculate target dates for 1-month, 6-month, and 12-month after listing.
    Returns dict with keys '1m', '6m', '12m'.
    Value is None if the target date is in the future.
    """
    targets = {}
    for key, months in [("1m", 1), ("6m", 6), ("12m", 12)]:
        raw_date = listing_date + relativedelta(months=months)
        trading_date = get_next_trading_day(raw_date)
        if trading_date > TODAY:
            targets[key] = None
        else:
            targets[key] = trading_date
    return targets


def parse_listing_date(raw_date) -> date | None:
    """
    Parse listing date from Excel. Could be:
    - datetime object
    - string in DD-MM-YYYY format
    - '—' (em-dash) meaning missing
    - None
    """
    if raw_date is None or raw_date == "—" or raw_date == "-":
        return None
    if isinstance(raw_date, datetime):
        return raw_date.date()
    if isinstance(raw_date, date):
        return raw_date
    if isinstance(raw_date, str):
        raw_date = raw_date.strip()
        if not raw_date or raw_date in ("—", "-", "NA", "N/A"):
            return None
        for fmt in ("%d-%m-%Y", "%Y-%m-%d", "%d/%m/%Y"):
            try:
                return datetime.strptime(raw_date, fmt).date()
            except ValueError:
                continue
    return None
