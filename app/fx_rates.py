"""Read FX rates from the generated Excel and apply to Expense_Index."""
from __future__ import annotations

from datetime import date, datetime
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

from app.config import (
    THEME_COLORS,
    SHEET_EXPENSE_INDEX,
    SHEET_FX_RATES,
    SHEET_SUMMARY,
)
from app.logger_setup import get_logger

logger = get_logger()


def _warning_fill() -> PatternFill:
    return PatternFill("solid", fgColor=THEME_COLORS["warning"].lstrip("#"))


def _success_fill() -> PatternFill:
    return PatternFill("solid", fgColor=THEME_COLORS["success"].lstrip("#"))


def _error_fill() -> PatternFill:
    return PatternFill("solid", fgColor=THEME_COLORS["error"].lstrip("#"))


def load_fx_rates(wb: openpyxl.Workbook) -> dict[date, float]:
    """Read FX_Rates sheet. Returns {date: rate_usd_to_clp}."""
    ws = wb[SHEET_FX_RATES]
    rates: dict[date, float] = {}

    for row in ws.iter_rows(min_row=3, values_only=True):  # row 1 = instruction, row 2 = header
        if not row or not row[0]:
            continue
        fx_date_raw, currency, rate, *_ = list(row) + [None] * 6
        if currency != "USD":
            continue
        if fx_date_raw is None or rate is None:
            continue
        try:
            if isinstance(fx_date_raw, (date, datetime)):
                fx_date = fx_date_raw.date() if isinstance(fx_date_raw, datetime) else fx_date_raw
            else:
                continue
            rates[fx_date] = float(rate)
        except Exception:
            continue

    return rates


def apply_fx_and_calculate(excel_path: Path) -> Path:
    """Read existing Excel, apply FX rates, save updated copy."""
    logger.info("[4/6] Updating FX and KPIs...")

    wb = openpyxl.load_workbook(excel_path)

    if SHEET_EXPENSE_INDEX not in wb.sheetnames:
        raise ValueError(f"Sheet '{SHEET_EXPENSE_INDEX}' not found in {excel_path}")
    if SHEET_FX_RATES not in wb.sheetnames:
        raise ValueError(f"Sheet '{SHEET_FX_RATES}' not found in {excel_path}")

    fx_rates = load_fx_rates(wb)

    ws_idx = wb[SHEET_EXPENSE_INDEX]
    headers = [c.value for c in ws_idx[1]]

    def col(name: str) -> int:
        return headers.index(name) + 1

    c_expense_date = col("Expense Date")
    c_currency = col("Source Currency")
    c_amount = col("Source Amount")
    c_fx_rate = col("FX Rate USD to CLP")
    c_total_usd = col("Total USD")
    c_total_clp = col("Total CLP")
    c_status = col("Data Quality Status")
    c_notes = col("Notes")

    usd_fmt = '#,##0.00'
    clp_fmt = '#,##0'

    for row in ws_idx.iter_rows(min_row=2):
        expense_date_cell = row[c_expense_date - 1]
        currency_cell = row[c_currency - 1]
        amount_cell = row[c_amount - 1]
        fx_rate_cell = row[c_fx_rate - 1]
        total_usd_cell = row[c_total_usd - 1]
        total_clp_cell = row[c_total_clp - 1]
        status_cell = row[c_status - 1]
        notes_cell = row[c_notes - 1]

        expense_date_raw = expense_date_cell.value
        currency = str(currency_cell.value).strip().upper() if currency_cell.value else ""
        amount_raw = amount_cell.value
        notes_existing = notes_cell.value or ""

        # Parse expense date
        expense_date: Optional[date] = None
        if isinstance(expense_date_raw, datetime):
            expense_date = expense_date_raw.date()
        elif isinstance(expense_date_raw, date):
            expense_date = expense_date_raw

        # Look up FX rate
        rate: Optional[float] = None
        if expense_date:
            rate = fx_rates.get(expense_date)
        if rate is None and fx_rate_cell.value:
            try:
                rate = float(fx_rate_cell.value)
            except Exception:
                pass

        # Write rate back
        if rate is not None:
            fx_rate_cell.value = rate

        # Check if totals manually provided
        manual_usd = total_usd_cell.value
        manual_clp = total_clp_cell.value
        if manual_usd is not None and manual_clp is not None:
            notes_cell.value = (notes_existing + " | Manual totals preserved.").strip(" |")
            status_cell.value = "Manual"
            continue

        # Validate inputs
        if not currency:
            status_cell.value = "Missing Currency"
            status_cell.fill = _error_fill()
            total_usd_cell.value = None
            total_clp_cell.value = None
            continue

        if amount_raw is None:
            status_cell.value = "Missing Amount"
            status_cell.fill = _warning_fill()
            total_usd_cell.value = None
            total_clp_cell.value = None
            continue

        try:
            amount = float(amount_raw)
        except (TypeError, ValueError):
            status_cell.value = "Invalid Amount"
            status_cell.fill = _error_fill()
            continue

        if currency == "USD":
            total_usd_cell.value = amount
            total_usd_cell.number_format = usd_fmt
            if rate is not None:
                total_clp_cell.value = round(amount * rate)
                total_clp_cell.number_format = clp_fmt
                status_cell.value = "Complete"
                status_cell.fill = _success_fill()
            else:
                total_clp_cell.value = None
                status_cell.value = "Missing FX Rate"
                status_cell.fill = _warning_fill()

        elif currency == "CLP":
            total_clp_cell.value = round(amount)
            total_clp_cell.number_format = clp_fmt
            if rate is not None and rate != 0:
                total_usd_cell.value = round(amount / rate, 2)
                total_usd_cell.number_format = usd_fmt
                status_cell.value = "Complete"
                status_cell.fill = _success_fill()
            else:
                total_usd_cell.value = None
                status_cell.value = "Missing FX Rate for USD equivalent"
                status_cell.fill = _warning_fill()

        else:
            status_cell.value = "Unknown Currency"
            status_cell.fill = _warning_fill()

    # Save as new file
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = excel_path.parent / f"travel_expense_index_fx_updated_{ts}.xlsx"
    wb.save(out_path)
    logger.info(f"FX updated Excel saved: {out_path}")
    return out_path
