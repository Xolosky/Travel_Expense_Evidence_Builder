"""Build/update the KPI_Dashboard sheet in the Excel workbook."""
from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from app.config import (
    THEME_COLORS,
    SHEET_EXPENSE_INDEX,
    SHEET_KPI_DASHBOARD,
    SHEET_DATA_QUALITY,
    SHEET_SUMMARY,
)
from app.logger_setup import get_logger

logger = get_logger()


def _navy_fill() -> PatternFill:
    return PatternFill("solid", fgColor=THEME_COLORS["navy"].lstrip("#"))


def _light_gray_fill() -> PatternFill:
    return PatternFill("solid", fgColor=THEME_COLORS["light_gray"].lstrip("#"))


def _navy_font(size: int = 11, bold: bool = True) -> Font:
    return Font(name="Calibri", bold=bold, size=size, color="FFFFFF")


def _section_header(ws, title: str, row: int, col: int = 1, width: int = 3) -> None:
    end_col = col + width - 1
    merge_ref = f"{get_column_letter(col)}{row}:{get_column_letter(end_col)}{row}"
    ws.merge_cells(merge_ref)
    cell = ws.cell(row=row, column=col, value=title)
    cell.fill = _navy_fill()
    cell.font = _navy_font()
    cell.alignment = Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[row].height = 22


def _kv_row(ws, label: str, value: Any, row: int, col: int = 1) -> None:
    ws.cell(row=row, column=col, value=label).font = Font(name="Calibri", bold=True)
    ws.cell(row=row, column=col + 1, value=value)


def _table_header(ws, headers: list[str], row: int, col: int = 1) -> None:
    for i, h in enumerate(headers):
        cell = ws.cell(row=row, column=col + i, value=h)
        cell.fill = _navy_fill()
        cell.font = _navy_font(bold=True)
        cell.alignment = Alignment(horizontal="center")


def update_kpi_dashboard(excel_path: Path) -> None:
    """Update KPI_Dashboard sheet in the given workbook (in-place before re-save)."""
    wb = openpyxl.load_workbook(excel_path)

    if SHEET_EXPENSE_INDEX not in wb.sheetnames:
        return

    ws_idx = wb[SHEET_EXPENSE_INDEX]
    headers = [c.value for c in ws_idx[1]]

    def col(name: str) -> int | None:
        try:
            return headers.index(name) + 1
        except ValueError:
            return None

    rows = list(ws_idx.iter_rows(min_row=2, values_only=True))

    # Collect data
    total_usd = 0.0
    total_clp = 0.0
    included = 0
    excluded = 0
    missing_amount = 0
    missing_currency = 0
    missing_fx = 0
    missing_date = 0
    by_payment: dict[str, float] = defaultdict(float)
    by_category: dict[str, float] = defaultdict(float)
    by_day: dict[str, float] = defaultdict(float)
    by_currency: dict[str, float] = defaultdict(float)
    top_expenses: list[tuple[float, str, str]] = []

    c_include = col("Include In Word")
    c_status = col("Data Quality Status")
    c_currency = col("Source Currency")
    c_amount = col("Source Amount")
    c_tusd = col("Total USD")
    c_tclp = col("Total CLP")
    c_payment = col("Payment Method")
    c_category = col("Category")
    c_date = col("Expense Date")
    c_detail = col("Detail")

    for r in rows:
        if not r or r[0] is None:
            continue

        def v(c: int | None):
            if c is None:
                return None
            try:
                return r[c - 1]
            except IndexError:
                return None

        include_val = str(v(c_include) or "YES").upper()
        if include_val == "NO":
            excluded += 1
            continue
        included += 1

        status = str(v(c_status) or "")
        if "Missing Amount" in status:
            missing_amount += 1
        if "Missing Currency" in status:
            missing_currency += 1
        if "Missing FX" in status:
            missing_fx += 1

        expense_date = v(c_date)
        if expense_date is None:
            missing_date += 1

        tusd = v(c_tusd)
        tclp = v(c_tclp)
        try:
            total_usd += float(tusd or 0)
        except Exception:
            pass
        try:
            total_clp += float(tclp or 0)
        except Exception:
            pass

        payment = str(v(c_payment) or "Unknown")
        try:
            by_payment[payment] += float(tusd or 0)
        except Exception:
            pass

        category = str(v(c_category) or "Unknown")
        try:
            by_category[category] += float(tusd or 0)
        except Exception:
            pass

        date_str = ""
        if isinstance(expense_date, (date, datetime)):
            date_str = expense_date.strftime("%d-%m-%Y") if isinstance(expense_date, date) else expense_date.date().strftime("%d-%m-%Y")
        elif expense_date:
            date_str = str(expense_date)
        try:
            by_day[date_str] += float(tusd or 0)
        except Exception:
            pass

        currency = str(v(c_currency) or "Unknown")
        try:
            by_currency[currency] += float(tusd or 0)
        except Exception:
            pass

        try:
            expense_val = float(tusd or 0)
            detail = str(v(c_detail) or "")
            top_expenses.append((expense_val, date_str, detail))
        except Exception:
            pass

    top_expenses.sort(key=lambda x: x[0], reverse=True)
    top10 = top_expenses[:10]

    # Build KPI_Dashboard
    if SHEET_KPI_DASHBOARD in wb.sheetnames:
        del wb[SHEET_KPI_DASHBOARD]
    ws = wb.create_sheet(SHEET_KPI_DASHBOARD)
    wb.move_sheet(SHEET_KPI_DASHBOARD, offset=-(len(wb.sheetnames) - 4))

    current_row = 1
    ws.column_dimensions["A"].width = 35
    ws.column_dimensions["B"].width = 20
    ws.column_dimensions["C"].width = 20

    _section_header(ws, "Executive KPIs", current_row)
    current_row += 1
    _kv_row(ws, "Total Expenses USD", round(total_usd, 2), current_row); current_row += 1
    _kv_row(ws, "Total Expenses CLP", round(total_clp), current_row); current_row += 1
    _kv_row(ws, "Total Tickets (Included)", included, current_row); current_row += 1
    _kv_row(ws, "Total Tickets (Excluded)", excluded, current_row); current_row += 1
    _kv_row(ws, "Missing Amount Count", missing_amount, current_row); current_row += 1
    _kv_row(ws, "Missing Currency Count", missing_currency, current_row); current_row += 1
    _kv_row(ws, "Missing FX Count", missing_fx, current_row); current_row += 1
    _kv_row(ws, "Missing Date Count", missing_date, current_row); current_row += 1
    current_row += 1

    _section_header(ws, "Totals by Payment Method", current_row)
    current_row += 1
    _table_header(ws, ["Payment Method", "Total USD"], current_row); current_row += 1
    for payment, amt in sorted(by_payment.items()):
        ws.cell(current_row, 1, payment)
        ws.cell(current_row, 2, round(amt, 2))
        current_row += 1
    current_row += 1

    _section_header(ws, "Totals by Category", current_row)
    current_row += 1
    _table_header(ws, ["Category", "Total USD"], current_row); current_row += 1
    for category, amt in sorted(by_category.items()):
        ws.cell(current_row, 1, category)
        ws.cell(current_row, 2, round(amt, 2))
        current_row += 1
    current_row += 1

    _section_header(ws, "Totals by Day", current_row)
    current_row += 1
    _table_header(ws, ["Date", "Total USD"], current_row); current_row += 1
    for day, amt in sorted(by_day.items()):
        ws.cell(current_row, 1, day)
        ws.cell(current_row, 2, round(amt, 2))
        current_row += 1
    current_row += 1

    _section_header(ws, "Totals by Currency", current_row)
    current_row += 1
    _table_header(ws, ["Currency", "Total USD Equivalent"], current_row); current_row += 1
    for currency, amt in sorted(by_currency.items()):
        ws.cell(current_row, 1, currency)
        ws.cell(current_row, 2, round(amt, 2))
        current_row += 1
    current_row += 1

    _section_header(ws, "Top 10 Highest Expenses (USD)", current_row)
    current_row += 1
    _table_header(ws, ["Total USD", "Date", "Detail"], current_row); current_row += 1
    for amt, d, detail in top10:
        ws.cell(current_row, 1, round(amt, 2))
        ws.cell(current_row, 2, d)
        ws.cell(current_row, 3, detail)
        current_row += 1

    wb.save(excel_path)
    logger.info("KPI_Dashboard updated.")
