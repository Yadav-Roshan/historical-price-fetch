"""
Excel handler module - reads input and writes output Excel files.
"""

import logging
from datetime import date, datetime
from pathlib import Path
from dataclasses import dataclass, field
from typing import Optional

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

logger = logging.getLogger(__name__)


@dataclass
class CompanyRecord:
    """A single company record from the input Excel file."""
    row_index: int  # Original row index in Excel (1-based, header=1)
    company_name: str
    listing_date_raw: object  # Could be datetime, str, None
    ticker_raw: object  # Could be str, int
    price_1m: Optional[float] = None
    price_6m: Optional[float] = None
    price_12m: Optional[float] = None
    source_1m: Optional[str] = None
    source_6m: Optional[str] = None
    source_12m: Optional[str] = None
    actual_date_1m: Optional[date] = None
    actual_date_6m: Optional[date] = None
    actual_date_12m: Optional[date] = None
    notes: str = ""


def read_input(filepath: str | Path) -> list[CompanyRecord]:
    """Read the unfilled Excel file and return company records."""
    wb = openpyxl.load_workbook(str(filepath))
    ws = wb.active

    records = []
    for i, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if not row or not row[0]:
            continue

        record = CompanyRecord(
            row_index=i,
            company_name=str(row[0]).strip(),
            listing_date_raw=row[1],
            ticker_raw=row[2],
        )
        records.append(record)

    wb.close()
    logger.info(f"Read {len(records)} companies from {filepath}")
    return records


def write_output(filepath: str | Path, records: list[CompanyRecord]):
    """Write the filled data to a new Excel file with formatting."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "IPO Stock Prices"

    # Headers
    headers = [
        "Company Name",
        "Listed Date",
        "Ticker Symbol",
        "Price After 1 Month (₹)",
        "Price After 6 Months (₹)",
        "Price After 1 Year (₹)",
        "Source (1M)",
        "Source (6M)",
        "Source (12M)",
        "Notes",
    ]

    # Header styling
    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    header_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    thin_border = Border(
        left=Side(style="thin"),
        right=Side(style="thin"),
        top=Side(style="thin"),
        bottom=Side(style="thin"),
    )

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_align
        cell.border = thin_border

    # Data rows
    for row_idx, rec in enumerate(records, 2):
        # Format listing date
        if isinstance(rec.listing_date_raw, datetime):
            listing_date_str = rec.listing_date_raw.strftime("%d-%m-%Y")
        elif isinstance(rec.listing_date_raw, date):
            listing_date_str = rec.listing_date_raw.strftime("%d-%m-%Y")
        else:
            listing_date_str = str(rec.listing_date_raw) if rec.listing_date_raw else "—"

        values = [
            rec.company_name,
            listing_date_str,
            str(rec.ticker_raw) if rec.ticker_raw else "",
            rec.price_1m if rec.price_1m is not None else "NA",
            rec.price_6m if rec.price_6m is not None else "NA",
            rec.price_12m if rec.price_12m is not None else "NA",
            rec.source_1m or "",
            rec.source_6m or "",
            rec.source_12m or "",
            rec.notes,
        ]

        for col, val in enumerate(values, 1):
            cell = ws.cell(row=row_idx, column=col, value=val)
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center")

    # Column widths
    col_widths = [40, 14, 16, 18, 18, 18, 10, 10, 10, 40]
    for i, width in enumerate(col_widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = width

    # Freeze header row
    ws.freeze_panes = "A2"

    wb.save(str(filepath))
    logger.info(f"Written {len(records)} records to {filepath}")
