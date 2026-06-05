"""Generate Word evidence pack from the updated Excel workbook."""
from __future__ import annotations

from datetime import date, datetime
from io import BytesIO
from pathlib import Path
from typing import Any, Optional

import openpyxl
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.shared import Cm, Inches, Pt, RGBColor

from app.config import (
    APP_GENERATED_BY,
    ENGIE_COLORS,
    SHEET_EXPENSE_INDEX,
    SHEET_SUMMARY,
)
from app.image_utils import load_image_bytes, pdf_all_pages_to_images
from app.logger_setup import get_logger

logger = get_logger()

# Colour constants
_NAVY      = RGBColor(0x00, 0x1B, 0x3F)
_WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
_BLACK     = RGBColor(0x00, 0x00, 0x00)
_DARK_GRAY = RGBColor(0x2E, 0x3A, 0x46)
_WARNING   = RGBColor(0xF5, 0xA6, 0x23)


# ── low-level helpers ─────────────────────────────────────────────────────────

def _set_cell_bg(cell, hex_color: str) -> None:
    """Set table cell background colour via OOXML shading."""
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color.lstrip("#"))
    tcPr.append(shd)


def _set_run_colour(run, colour: RGBColor) -> None:
    run.font.color.rgb = colour


def _cell_text(cell, text: str, bold: bool = False,
               colour: RGBColor = _BLACK, size_pt: int = 11) -> None:
    """Replace all cell text with a single run using explicit formatting."""
    for p in cell.paragraphs:
        for run in p.runs:
            run.text = ""
    p = cell.paragraphs[0]
    run = p.add_run(text)
    run.bold = bold
    run.font.color.rgb = colour
    run.font.size = Pt(size_pt)


def _section_heading(doc: Document, text: str, level: int = 2) -> None:
    """Add a plain bold paragraph styled as a heading — no theme colour inheritance."""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = _NAVY
    run.font.size = Pt(14 if level == 2 else 12)
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after  = Pt(4)


def _ticket_heading(doc: Document, text: str) -> None:
    """Compact level-3 heading for individual ticket sections."""
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = True
    run.font.color.rgb = _NAVY
    run.font.size = Pt(11)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after  = Pt(2)


# ── table builders ────────────────────────────────────────────────────────────

def _add_info_table(doc: Document, data: list[tuple[str, Any]]) -> None:
    """Two-column key/value table with plain black text."""
    table = doc.add_table(rows=len(data), cols=2)
    table.style = "Table Grid"
    for i, (label, value) in enumerate(data):
        cells = table.rows[i].cells
        _cell_text(cells[0], str(label), bold=True,  colour=_BLACK, size_pt=10)
        _cell_text(cells[1], str(value) if value is not None else "",
                   bold=False, colour=_BLACK, size_pt=10)


def _add_expense_summary_table(doc: Document, rows: list[dict]) -> None:
    """Expense summary table: font 8 pt, narrow columns, plain values."""
    col_headers = [
        "Seq", "Expense Date", "Payment Method", "Place/Type",
        "Detail", "Category", "Curr.", "Amount", "Total USD", "Total CLP", "Status",
    ]
    # Narrow column widths in cm
    col_widths_cm = [0.9, 2.2, 2.5, 3.5, 3.5, 2.5, 1.2, 1.8, 1.8, 2.2, 2.2]

    table = doc.add_table(rows=1 + len(rows), cols=len(col_headers))
    table.style = "Table Grid"

    # Header row
    for i, h in enumerate(col_headers):
        cell = table.rows[0].cells[i]
        cell.width = Cm(col_widths_cm[i])
        _set_cell_bg(cell, ENGIE_COLORS["navy"])
        _cell_text(cell, h, bold=True, colour=_WHITE, size_pt=8)
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

    # Data rows
    for ri, r in enumerate(rows, start=1):
        vals = [
            _safe_str(r.get("Sequence")),
            _safe_str(r.get("Expense Date")),
            _safe_str(r.get("Payment Method")),
            _safe_str(r.get("Place/Type")),
            _safe_str(r.get("Detail")),
            _safe_str(r.get("Category")),
            _safe_str(r.get("Source Currency")),
            _fmt_number(r.get("Source Amount"), 2),
            _fmt_number(r.get("Total USD"), 2),
            _fmt_number(r.get("Total CLP"), 0),
            _safe_str(r.get("Data Quality Status")),
        ]
        for ci, v in enumerate(vals):
            cell = table.rows[ri].cells[ci]
            cell.width = Cm(col_widths_cm[ci])
            _cell_text(cell, v, bold=False, colour=_BLACK, size_pt=8)


# ── formatting helpers ────────────────────────────────────────────────────────

def _safe_str(val: Any) -> str:
    return str(val) if val is not None else ""


def _fmt_date(val: Any) -> str:
    if isinstance(val, datetime):
        return val.strftime("%d-%m-%Y")
    if isinstance(val, date):
        return val.strftime("%d-%m-%Y")
    return str(val) if val else ""


def _fmt_number(val: Any, decimals: int = 2) -> str:
    if val is None or val == "":
        return ""
    # If the value is already a formula string, return empty (should be
    # resolved by data_only=True when loading, but guard here anyway)
    if isinstance(val, str) and val.startswith("="):
        return ""
    try:
        f = float(val)
        return f"{f:,.{decimals}f}"
    except Exception:
        return str(val)


# ── image embedding ───────────────────────────────────────────────────────────

def _embed_image(doc: Document, img_bytes: bytes,
                 width_in: float, height_in: float) -> None:
    """Add a centred picture using pre-computed print dimensions."""
    doc.add_picture(BytesIO(img_bytes), width=Inches(width_in))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER


# ── main entry point ──────────────────────────────────────────────────────────

def build_word(
    excel_path: Path,
    output_dir: Path,
    travel_month: str = "",
    traveler: str = "",
    project: str = "",
    country: str = "",
) -> Path:
    """Generate Word evidence pack from the updated Excel."""
    logger.info("[5/6] 🧾 Creating Word evidence pack...")

    # data_only=True reads cached cell values, not formula strings
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    ws_idx = wb[SHEET_EXPENSE_INDEX]
    headers = [c.value for c in ws_idx[1]]

    def col(name: str) -> Optional[int]:
        try:
            return headers.index(name) + 1
        except ValueError:
            return None

    def get_val(row_values: tuple, col_name: str) -> Any:
        c = col(col_name)
        if c is None:
            return None
        try:
            return row_values[c - 1]
        except IndexError:
            return None

    # ── Read summary metadata ────────────────────────────────────────────────
    summary_data: dict = {}
    if SHEET_SUMMARY in wb.sheetnames:
        for row in wb[SHEET_SUMMARY].iter_rows(values_only=True):
            if row and row[0]:
                summary_data[str(row[0])] = row[1]

    travel_month = travel_month or summary_data.get("Travel Month", "")
    traveler     = traveler     or summary_data.get("Traveler Name", "")
    project      = project      or summary_data.get("Project", "")
    country      = country      or summary_data.get("Country", "")
    generated_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # ── Build document ───────────────────────────────────────────────────────
    doc = Document()

    for section in doc.sections:
        section.top_margin    = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin   = Inches(1)
        section.right_margin  = Inches(1)

    # Title
    title_para = doc.add_paragraph()
    title_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title_para.add_run(f"Travel Expense Evidence Pack — {travel_month}")
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = _NAVY

    doc.add_paragraph()

    # Document Information — only the 4 key fields
    _section_heading(doc, "Document Information")
    _add_info_table(doc, [
        ("Travel Month", travel_month),
        ("Traveler",     traveler),
        ("Project",      project),
        ("Country",      country),
    ])
    doc.add_paragraph()

    # ── Collect included expense rows ────────────────────────────────────────
    expense_rows: list[dict] = []
    total_usd    = 0.0
    total_clp    = 0.0
    missing_fx   = 0
    missing_amt  = 0
    missing_curr = 0

    for row_vals in ws_idx.iter_rows(min_row=2, values_only=True):
        if not row_vals or row_vals[0] is None:
            continue
        include_val = str(get_val(row_vals, "Include In Word") or "YES").upper()
        if include_val != "YES":
            continue

        status = str(get_val(row_vals, "Data Quality Status") or "")
        if "Missing FX"       in status: missing_fx   += 1
        if "Missing Amount"   in status: missing_amt  += 1
        if "Missing Currency" in status: missing_curr += 1

        try: total_usd += float(get_val(row_vals, "Total USD") or 0)
        except Exception: pass
        try: total_clp += float(get_val(row_vals, "Total CLP") or 0)
        except Exception: pass

        row_dict = {h: row_vals[i] for i, h in enumerate(headers) if h}
        for dc in ("Expense Date", "FX Date"):
            if dc in row_dict:
                row_dict[dc] = _fmt_date(row_dict[dc])
        expense_rows.append(row_dict)

    # ── Executive Summary — only the 3 totals ───────────────────────────────
    _section_heading(doc, "Executive Summary")
    _add_info_table(doc, [
        ("Total Tickets (Included)", len(expense_rows)),
        ("Total Expenses USD",       _fmt_number(total_usd, 2)),
        ("Total Expenses CLP",       _fmt_number(total_clp, 0)),
    ])
    doc.add_paragraph()

    # ── Expense Summary Table ────────────────────────────────────────────────
    _section_heading(doc, "Expense Summary Table")
    _add_expense_summary_table(doc, expense_rows)
    doc.add_paragraph()

    # ── Ticket Evidence Details ──────────────────────────────────────────────
    _section_heading(doc, "Ticket Evidence Details")
    warnings_in_word: list[str] = []

    for row_dict in expense_rows:
        seq          = _safe_str(row_dict.get("Sequence"))
        expense_date = _safe_str(row_dict.get("Expense Date"))
        place_type   = _safe_str(row_dict.get("Place/Type"))
        file_name    = _safe_str(row_dict.get("Evidence File Name"))
        file_path_str = _safe_str(row_dict.get("Evidence File Path"))

        # Ticket heading: number · date · filename only
        _ticket_heading(doc, f"Ticket {seq}  ·  {expense_date}  ·  {file_name}")

        # Evidence embedding only
        file_path = Path(file_path_str) if file_path_str else None

        if file_path and file_path.exists():
            ext = file_path.suffix.lower()

            if ext in {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}:
                result = load_image_bytes(file_path)
                if result:
                    img_bytes, w_in, h_in = result
                    try:
                        _embed_image(doc, img_bytes, w_in, h_in)
                    except Exception as e:
                        msg = f"Could not embed image '{file_name}': {e}"
                        warnings_in_word.append(msg)
                        doc.add_paragraph(f"[Warning: {msg}]")
                else:
                    msg = f"Image could not be loaded: '{file_name}'"
                    warnings_in_word.append(msg)
                    doc.add_paragraph(f"[Warning: {msg}]")

            elif ext == ".pdf":
                pages = pdf_all_pages_to_images(file_path)
                if pages:
                    for page_idx, (img_bytes, w_in, h_in) in enumerate(pages, start=1):
                        try:
                            _embed_image(doc, img_bytes, w_in, h_in)
                        except Exception as e:
                            msg = f"Could not embed PDF page {page_idx} for '{file_name}': {e}"
                            warnings_in_word.append(msg)
                            doc.add_paragraph(f"[Warning: {msg}]")
                else:
                    doc.add_paragraph("PDF evidence file referenced but could not be converted.")
                    doc.add_paragraph(f"File path: {file_path_str}")
        else:
            if file_path_str:
                msg = f"Evidence file not found: '{file_path_str}'"
                warnings_in_word.append(msg)
                doc.add_paragraph(f"[Warning: {msg}]")

        doc.add_page_break()

    # ── Save ─────────────────────────────────────────────────────────────────
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = output_dir / f"travel_expense_evidence_pack_{ts}.docx"
    doc.save(out_path)
    logger.info(f"Word evidence pack saved: {out_path}")
    return out_path
