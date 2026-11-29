"""Build the initial Excel workbook from scanned evidence files."""
from __future__ import annotations

import re
from datetime import datetime, date
from pathlib import Path
from typing import Optional

import openpyxl
from openpyxl.styles import (
    Alignment, Border, Font, PatternFill, Side
)
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

from app.config import (
    APP_GENERATED_BY,
    THEME_COLORS,
    SHEET_DATA_QUALITY,
    SHEET_EVIDENCE_FILES,
    SHEET_EXPENSE_INDEX,
    SHEET_FX_RATES,
    SHEET_KPI_DASHBOARD,
    SHEET_SUMMARY,
)
from app.folder_scanner import EvidenceFile
from app.logger_setup import get_logger

logger = get_logger()

# -- style helpers ------------------------------------------------------------

def _navy_font(bold: bool = True) -> Font:
    return Font(name="Calibri", bold=bold, color="FFFFFF")


def _navy_fill() -> PatternFill:
    return PatternFill("solid", fgColor=THEME_COLORS["navy"].lstrip("#"))


def _light_blue_fill() -> PatternFill:
    return PatternFill("solid", fgColor=THEME_COLORS["light_blue"].lstrip("#"))


def _warning_fill() -> PatternFill:
    return PatternFill("solid", fgColor=THEME_COLORS["warning"].lstrip("#"))


def _thin_border() -> Border:
    s = Side(style="thin", color="D9E1E8")
    return Border(left=s, right=s, top=s, bottom=s)


def _apply_header_row(ws: Worksheet, headers: list[str], row: int = 1) -> None:
    fill = _navy_fill()
    font = _navy_font()
    align = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for col, header in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col, value=header)
        cell.fill = fill
        cell.font = font
        cell.alignment = align
        cell.border = _thin_border()


def _auto_width(ws: Worksheet) -> None:
    for col in ws.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            try:
                length = len(str(cell.value)) if cell.value else 0
                if length > max_len:
                    max_len = length
            except Exception:
                pass
        ws.column_dimensions[col_letter].width = min(max_len + 4, 50)


# -- sheet builders -----------------------------------------------------------

def _build_expense_index(
    ws: Worksheet,
    files: list[EvidenceFile],
    ocr_results: dict | None = None,
) -> None:
    headers = [
        "Sequence", "Include In Word", "Expense Date", "Date Detection Method",
        "Payment Method", "Place/Type", "Detail", "Category",
        "Source Currency", "Source Amount", "FX Date", "FX Rate USD to CLP",
        "Total USD", "Total CLP", "Evidence File Name", "Evidence File Path",
        "File Type", "File Size KB", "Notes", "Data Quality Status",
    ]
    _apply_header_row(ws, headers)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    date_fmt = "DD-MM-YYYY"
    usd_fmt  = "#,##0.00"
    clp_fmt  = "#,##0"

    ocr_results = ocr_results or {}

    for ef in files:
        ocr = ocr_results.get(str(ef.file_path))

        # OCR note: record method + confidence so the user can see what was auto-filled
        notes = ""
        if ocr and ocr.ocr_method != "none":
            notes = f"OCR:{ocr.ocr_method} conf={ocr.ocr_confidence}"

        row = [
            ef.sequence,
            "YES" if ef.include else "NO",
            ef.detected_date,
            ef.date_detection_method,
            ocr.payment_method  if ocr else "",
            ocr.place_type      if ocr else "",
            ocr.detail          if ocr else "",
            ocr.category        if ocr else "",
            ocr.source_currency if ocr else "",
            ocr.source_amount   if ocr else None,
            ef.detected_date,   # FX Date = Expense Date
            None,               # FX Rate (user fills)
            None,               # Total USD (calculated after FX)
            None,               # Total CLP (calculated after FX)
            ef.file_name,
            str(ef.file_path),
            ef.file_type,
            ef.file_size_kb,
            notes,
            "Pending Review",
        ]
        ws.append(row)
        r = ws.max_row
        ws.cell(r, 3).number_format  = date_fmt
        ws.cell(r, 11).number_format = date_fmt
        ws.cell(r, 13).number_format = usd_fmt
        ws.cell(r, 14).number_format = clp_fmt

    _auto_width(ws)


def _build_fx_rates(ws: Worksheet, files: list[EvidenceFile]) -> None:
    # Instruction box in A1
    ws.merge_cells("A1:F1")
    instr_cell = ws["A1"]
    instr_cell.value = (
        "Please complete FX Rate To CLP for each required USD date. "
        "Do not modify the Date or Currency columns unless correcting a detected date."
    )
    instr_cell.fill = _light_blue_fill()
    instr_cell.font = Font(name="Calibri", bold=True, color=THEME_COLORS["dark_gray"].lstrip("#"))
    instr_cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 36

    headers = ["FX Date", "Currency", "FX Rate To CLP", "Source", "Required", "Notes"]
    _apply_header_row(ws, headers, row=2)
    ws.freeze_panes = "A3"

    # Collect unique dates
    unique_dates: list[date] = sorted(
        set(ef.detected_date for ef in files if ef.detected_date is not None)
    )

    date_fmt = "DD-MM-YYYY"

    for d in unique_dates:
        ws.append([d, "USD", None, "", "YES", ""])
        r = ws.max_row
        ws.cell(r, 1).number_format = date_fmt
        # Highlight required rows
        ws.cell(r, 5).fill = _warning_fill()

    # CLP reference row
    ws.append([None, "CLP", 1, "Reference", "NO", "1 CLP = 1 CLP"])

    _auto_width(ws)


def _build_evidence_files(ws: Worksheet, files: list[EvidenceFile]) -> None:
    headers = [
        "Include", "Sequence", "File Name", "File Path", "File Type",
        "Detected Date", "Date Detection Method", "File Size KB",
        "Created Date", "Modified Date", "Open Status", "Notes",
    ]
    _apply_header_row(ws, headers)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(headers))}1"

    date_fmt = "DD-MM-YYYY"
    dt_fmt = "DD-MM-YYYY HH:MM"

    for ef in files:
        ws.append([
            "YES" if ef.include else "NO",
            ef.sequence,
            ef.file_name,
            str(ef.file_path),
            ef.file_type,
            ef.detected_date,
            ef.date_detection_method,
            ef.file_size_kb,
            ef.created_date,
            ef.modified_date,
            ef.open_status,
            ef.notes,
        ])
        r = ws.max_row
        ws.cell(r, 6).number_format = date_fmt
        if ef.created_date:
            ws.cell(r, 9).number_format = dt_fmt
        if ef.modified_date:
            ws.cell(r, 10).number_format = dt_fmt

    _auto_width(ws)


def _build_kpi_placeholder(ws: Worksheet) -> None:
    ws.merge_cells("A1:D1")
    cell = ws["A1"]
    cell.value = "KPI Dashboard -- Pending FX update and manual expense completion."
    cell.fill = _warning_fill()
    cell.font = Font(name="Calibri", bold=True, size=12)
    cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 30


def _build_data_quality(ws: Worksheet, files: list[EvidenceFile]) -> None:
    headers = ["Check", "Status", "Details", "Recommended Action"]
    _apply_header_row(ws, headers)
    ws.freeze_panes = "A2"

    checks = []

    missing_dates = [ef.file_name for ef in files if ef.detected_date is None]
    checks.append((
        "Missing Expense Date",
        "WARNING" if missing_dates else "OK",
        ", ".join(missing_dates) if missing_dates else "All dates detected",
        "Manually set Expense Date in Expense_Index" if missing_dates else "",
    ))

    checks.append(("Missing Source Currency", "Pending", "Complete after manual data entry", "Fill Source Currency in Expense_Index"))
    checks.append(("Missing Source Amount", "Pending", "Complete after manual data entry", "Fill Source Amount in Expense_Index"))
    checks.append(("Missing FX Rate", "Pending", "Complete FX_Rates sheet first", "Fill FX Rate To CLP in FX_Rates"))
    checks.append(("Missing Evidence File", "OK", "All files present at scan time", "Re-scan if files moved"))

    file_names = [ef.file_name for ef in files]
    dupes = [n for n in set(file_names) if file_names.count(n) > 1]
    checks.append((
        "Duplicate Evidence File",
        "WARNING" if dupes else "OK",
        ", ".join(set(dupes)) if dupes else "No duplicates",
        "Review duplicates" if dupes else "",
    ))

    checks.append(("Unsupported File", "OK", "Unsupported files excluded during scan", ""))
    excluded = sum(1 for ef in files if not ef.include)
    checks.append((
        "Excluded From Word",
        "INFO" if excluded else "OK",
        f"{excluded} files excluded",
        "Review Include In Word column",
    ))

    for check in checks:
        ws.append(check)

    _auto_width(ws)


def _build_summary(
    ws: Worksheet,
    files: list[EvidenceFile],
    travel_month: str,
    traveler: str,
    project: str,
    country: str,
    source_folder: str,
    output_folder: str,
    generated_at: str,
) -> None:
    ws.column_dimensions["A"].width = 35
    ws.column_dimensions["B"].width = 60

    def add_row(label: str, value) -> None:
        ws.append([label, value])
        r = ws.max_row
        ws.cell(r, 1).font = Font(name="Calibri", bold=True)

    add_row("Travel Month", travel_month)
    add_row("Traveler Name", traveler)
    add_row("Project", project)
    add_row("Country", country)
    add_row("Source Folder", source_folder)
    add_row("Output Folder", output_folder)
    add_row("Total Evidence Files Detected", len(files))
    add_row("Total Files Included", sum(1 for ef in files if ef.include))
    add_row("Total Files Excluded", sum(1 for ef in files if not ef.include))
    unique_fx_dates = len(set(ef.detected_date for ef in files if ef.detected_date))
    add_row("Total Unique FX Dates Required", unique_fx_dates)
    add_row("Generated At", generated_at)
    add_row("Generated By", APP_GENERATED_BY)
    add_row("Current Process Status", "Excel Base Created -- Awaiting FX Completion")


# -- public entry point -------------------------------------------------------

def build_excel_base(
    files: list[EvidenceFile],
    output_dir: Path,
    travel_month: str = "",
    traveler: str = "",
    project: str = "",
    country: str = "",
    source_folder: str = "",
) -> Path:
    """Create the initial Excel workbook from scanned evidence files."""
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    output_dir.mkdir(parents=True, exist_ok=True)

    out_path = output_dir / f"travel_expense_index_{ts}.xlsx"
    wb = openpyxl.Workbook()

    # Remove default sheet
    default_sheet = wb.active
    wb.remove(default_sheet)

    wb.create_sheet(SHEET_EXPENSE_INDEX)
    wb.create_sheet(SHEET_FX_RATES)
    wb.create_sheet(SHEET_EVIDENCE_FILES)
    wb.create_sheet(SHEET_KPI_DASHBOARD)
    wb.create_sheet(SHEET_DATA_QUALITY)
    wb.create_sheet(SHEET_SUMMARY)

    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # ── OCR extraction ────────────────────────────────────────────────────────
    from app.ocr_extractor import extract_fields, _tesseract_available

    logger.info("[2/6] 📊 Creating Excel base...")
    logger.info(f"  Running OCR on {len(files)} file(s) — "
                f"{'Tesseract available' if _tesseract_available() else 'Tesseract not found, PDF text-layer only'}...")

    ocr_results: dict = {}
    for i, ef in enumerate(files, start=1):
        logger.info(f"  [{i}/{len(files)}] OCR: {ef.file_name}")
        ocr_results[str(ef.file_path)] = extract_fields(ef.file_path)

    logger.info("  OCR complete.")
    # ─────────────────────────────────────────────────────────────────────────

    _build_expense_index(wb[SHEET_EXPENSE_INDEX], files, ocr_results)
    logger.info("[3/6] 💱 Preparing FX_Rates sheet...")
    _build_fx_rates(wb[SHEET_FX_RATES], files)
    _build_evidence_files(wb[SHEET_EVIDENCE_FILES], files)
    _build_kpi_placeholder(wb[SHEET_KPI_DASHBOARD])
    _build_data_quality(wb[SHEET_DATA_QUALITY], files)
    _build_summary(
        wb[SHEET_SUMMARY], files,
        travel_month, traveler, project, country,
        source_folder, str(output_dir), generated_at,
    )

    wb.save(out_path)
    logger.info(f"Excel base saved: {out_path}")
    return out_path
