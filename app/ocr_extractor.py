"""
OCR-based field extraction from evidence files (images and PDFs).

Extraction priority
-------------------
PDF files   → PyMuPDF text layer (fast, no Tesseract needed).
              If the text layer is empty / too short → fall back to Tesseract OCR.
Image files → Tesseract OCR (pytesseract).
              If Tesseract is not installed → fields remain blank (graceful).

Fields extracted
----------------
  payment_method  : Amex / Visa / Mastercard / Cash / Debit …
  place_type      : Business name (first meaningful line of the document)
  detail          : Lunch / Dinner / Taxi / Hotel …
  category        : Meals / Transportation / Accommodation / Communication / Other
  source_currency : USD / CLP / EUR …
  source_amount   : Numeric total (largest plausible number near bottom of document)

The user can always override any extracted value directly in the Excel.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Optional

from app.logger_setup import get_logger

logger = get_logger()


# ── Result dataclass ──────────────────────────────────────────────────────────

@dataclass
class ExtractedFields:
    payment_method:  str            = ""
    place_type:      str            = ""
    detail:          str            = ""
    category:        str            = ""
    source_currency: str            = ""
    source_amount:   Optional[float] = None
    ocr_confidence:  str            = "None"   # "High" | "Low" | "None"
    ocr_method:      str            = ""       # "PDF-text" | "Tesseract" | ""


# ── Availability checks ───────────────────────────────────────────────────────

_tesseract_checked: Optional[bool] = None   # cache result

def _tesseract_available() -> bool:
    global _tesseract_checked
    if _tesseract_checked is not None:
        return _tesseract_checked
    try:
        import pytesseract
        pytesseract.get_tesseract_version()
        _tesseract_checked = True
        logger.info("Tesseract OCR detected — image OCR enabled.")
    except Exception:
        _tesseract_checked = False
        logger.warning(
            "Tesseract not found. Image OCR disabled.\n"
            "To enable: install Tesseract from "
            "https://github.com/UB-Mannheim/tesseract/wiki "
            "then: pip install pytesseract"
        )
    return _tesseract_checked


# ── Text extraction ───────────────────────────────────────────────────────────

def _pdf_text_layer(file_path: Path) -> str:
    """Extract embedded text from a PDF (fast, no OCR needed)."""
    try:
        import fitz
        doc = fitz.open(str(file_path))
        text = "\n".join(page.get_text() for page in doc)
        doc.close()
        return text.strip()
    except Exception as e:
        logger.debug(f"PDF text-layer extraction failed [{file_path.name}]: {e}")
        return ""


def _tesseract_ocr_image(file_path: Path) -> str:
    """Run Tesseract OCR on an image file."""
    try:
        import pytesseract
        from PIL import Image

        with Image.open(file_path) as img:
            if img.mode not in ("RGB", "L"):
                img = img.convert("RGB")
            # --psm 6 = assume a single uniform block of text (good for receipts)
            config = "--psm 6 -l eng+spa"
            return pytesseract.image_to_string(img, config=config).strip()
    except Exception as e:
        logger.debug(f"Tesseract OCR failed [{file_path.name}]: {e}")
        return ""


def _tesseract_ocr_pdf(file_path: Path) -> str:
    """Render each PDF page as an image and OCR it (for scanned/image PDFs)."""
    try:
        import fitz
        import pytesseract
        from PIL import Image
        from io import BytesIO

        doc = fitz.open(str(file_path))
        parts: list[str] = []
        for page in doc:
            # 2× zoom → ~192 DPI → good OCR quality
            pix = page.get_pixmap(matrix=fitz.Matrix(2.0, 2.0))
            img = Image.open(BytesIO(pix.tobytes("png")))
            parts.append(pytesseract.image_to_string(img, config="--psm 6 -l eng+spa"))
        doc.close()
        return "\n".join(parts).strip()
    except Exception as e:
        logger.debug(f"PDF Tesseract OCR failed [{file_path.name}]: {e}")
        return ""


def get_document_text(file_path: Path) -> tuple[str, str]:
    """
    Return (text, method) for a file.
    method is one of: "PDF-text", "Tesseract", "none"
    """
    ext = file_path.suffix.lower()

    if ext == ".pdf":
        text = _pdf_text_layer(file_path)
        if len(text.strip()) >= 30:
            return text, "PDF-text"
        # Scanned / image-based PDF → try Tesseract
        if _tesseract_available():
            text = _tesseract_ocr_pdf(file_path)
            if text:
                return text, "Tesseract"
        return text, "PDF-text" if text else "none"

    # Image files
    if ext in {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff"}:
        if _tesseract_available():
            text = _tesseract_ocr_image(file_path)
            return text, "Tesseract" if text else "none"

    return "", "none"


# ── Keyword tables ────────────────────────────────────────────────────────────

_CATEGORY_MAP: dict[str, list[str]] = {
    "Meals": [
        "restaurant", "kitchen", "grill", "cafe", "coffee", "diner", "bistro",
        "lunch", "dinner", "breakfast", "brunch", "food", "eat", "dining",
        "pizza", "burger", "steak", "sushi", "bar & grill", "cantina",
        "taqueria", "bakery", "buffet", "steakhouse", "seafood", "sandwich",
        "fooda", "pappasito", "king ranch", "ginger kale", "chipotle",
        "whataburger", "chick-fil-a", "panera", "mcdonald", "subway",
    ],
    "Transportation": [
        "uber", "lyft", "taxi", "cab", "transport", "transit", "airline",
        "flight", "airport", "car rental", "parking", "fuel", "gas station",
        "shell", "exxon", "chevron", "metro", "bus", "train", "amtrak",
        "southwest", "american airlines", "delta", "united",
        "aeroport", "aeropuerto",
    ],
    "Accommodation": [
        "hotel", "inn", "lodge", "resort", "airbnb", "motel", "suites",
        "hilton", "marriott", "hyatt", "sheraton", "radisson", "holiday inn",
        "westin", "omni", "hampton",
    ],
    "Communication": [
        "phone", "mobile", "internet", "data plan", "at&t", "verizon",
        "sprint", "t-mobile", "wifi", "connectivity", "conectividad",
        "roaming",
    ],
}

_DETAIL_MAP: dict[str, list[str]] = {
    "Breakfast": ["breakfast", "desayuno", "morning meal"],
    "Lunch":     ["lunch", "almuerzo", "midday"],
    "Dinner":    ["dinner", "cena", "supper", "evening meal"],
    "Coffee":    ["coffee", "starbucks", "espresso", "latte", "cafe"],
    "Taxi":      ["uber", "lyft", "taxi", "cab", "ride", "trip"],
    "Flight":    ["flight", "airline", "boarding", "vuelo", "plane"],
    "Hotel":     ["hotel", "inn", "check-in", "checkout", "lodge"],
    "Parking":   ["parking", "estacionamiento", "valet"],
    "Gas":       ["fuel", "gas", "gallon", "fill up"],
    "Team Meal": ["team", "group", "reunion", "meeting", "equipo"],
}

_PAYMENT_MAP: dict[str, list[str]] = {
    "Amex":       ["amex", "american express", "americanexpress"],
    "Visa":       [r"\bvisa\b"],
    "Mastercard": ["mastercard", "master card", r"\bmc\b"],
    "Cash":       ["cash", "efectivo"],
    "Debit":      ["debit", "débito"],
}

_CURRENCY_PATTERNS: list[tuple[str, str]] = [
    (r"\bUSD\b",              "USD"),
    (r"\bCLP\b",              "CLP"),
    (r"\bEUR\b",              "EUR"),
    (r"CLP\s*\$|\$\s*CLP",   "CLP"),
    (r"\$\s*\d",              "USD"),   # bare $ + digit → USD (US context)
]


# ── Field detectors ───────────────────────────────────────────────────────────

def _detect_payment_method(text: str) -> str:
    lower = text.lower()
    for method, patterns in _PAYMENT_MAP.items():
        for pat in patterns:
            if re.search(pat, lower):
                return method
    return ""


def _detect_category(text: str) -> str:
    lower = text.lower()
    for category, keywords in _CATEGORY_MAP.items():
        for kw in keywords:
            if kw in lower:
                return category
    return "Other"


def _detect_detail(text: str, category: str) -> str:
    lower = text.lower()
    for detail, keywords in _DETAIL_MAP.items():
        for kw in keywords:
            if kw in lower:
                return detail
    # Fallback by category + time hints
    if category == "Meals":
        if any(x in lower for x in ["am", "a.m.", "morning"]):
            return "Breakfast"
        if any(x in lower for x in ["pm", "p.m.", "evening", "night", "noche"]):
            return "Dinner"
        return "Meal"
    if category == "Transportation":
        return "Travel"
    if category == "Accommodation":
        return "Hotel Stay"
    return ""


def _detect_currency(text: str) -> str:
    for pattern, currency in _CURRENCY_PATTERNS:
        if re.search(pattern, text, re.IGNORECASE):
            return currency
    return ""


def _detect_place_type(text: str) -> str:
    """
    Business name = first 1-2 meaningful non-numeric lines near the top.
    Skip common receipt header noise (date, time, server, table, receipt #…).
    """
    skip_re = re.compile(
        r"^(date|time|server|table|order|receipt|invoice|ticket|"
        r"subtotal|total|tax|tip|amount|address|tel|phone|www|http|"
        r"thank|welcome|cashier|register|\d{1,2}[/:]\d{2})",
        re.IGNORECASE,
    )
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    candidates: list[str] = []
    for line in lines[:20]:
        if len(line) < 4:
            continue
        if re.match(r"^[\d\s\W]+$", line):
            continue
        if skip_re.match(line):
            continue
        candidates.append(line)
        if len(candidates) == 1:   # Take just the top candidate
            break
    return candidates[0][:80] if candidates else ""


def _detect_amount(text: str) -> Optional[float]:
    """
    Detect the expense total.

    Strategy (in order):
    1. Lines that explicitly contain "total", "amount due", "sale", "charge".
    2. Bottom 35 % of text: largest XX.XX number (receipts print totals last).
    3. Whole document: largest XX.XX number as last resort.
    The user said totals are sometimes handwritten → if no printed total is
    found the bottom-of-document fallback usually catches it.
    """
    lines = text.splitlines()

    # 1 ── explicit total keywords
    total_re = re.compile(
        r"(?:total|amount\s*due|sale|charge|grand\s*total|net\s*total)"
        r"\s*[:\-]?\s*[\$]?\s*([\d,]{1,7}\.[\d]{2})",
        re.IGNORECASE,
    )
    for line in lines:
        m = total_re.search(line)
        if m:
            try:
                val = float(m.group(1).replace(",", ""))
                if 0.01 <= val <= 99_999:
                    return val
            except ValueError:
                pass

    # 2 ── bottom 35 % of document
    split = max(0, int(len(lines) * 0.65))
    bottom_text = "\n".join(lines[split:])
    amounts: list[float] = []
    for m in re.finditer(r"[\$]?\s*([\d,]{1,7}\.[\d]{2})", bottom_text):
        try:
            val = float(m.group(1).replace(",", ""))
            if 0.01 <= val <= 99_999:
                amounts.append(val)
        except ValueError:
            pass
    if amounts:
        return max(amounts)

    # 3 ── whole document fallback
    all_amounts: list[float] = []
    for m in re.finditer(r"[\$]?\s*([\d,]{1,7}\.[\d]{2})", text):
        try:
            val = float(m.group(1).replace(",", ""))
            if 0.01 <= val <= 99_999:
                all_amounts.append(val)
        except ValueError:
            pass
    return max(all_amounts) if all_amounts else None


# ── Public API ────────────────────────────────────────────────────────────────

def extract_fields(file_path: Path) -> ExtractedFields:
    """
    Run text extraction + rule-based field detection on one evidence file.
    Never raises — returns an empty ExtractedFields on any failure.
    """
    result = ExtractedFields()
    try:
        text, method = get_document_text(file_path)
        result.ocr_method = method

        if not text:
            result.ocr_confidence = "None"
            return result

        result.payment_method  = _detect_payment_method(text)
        result.place_type      = _detect_place_type(text)
        result.category        = _detect_category(text)
        result.detail          = _detect_detail(text, result.category)
        result.source_currency = _detect_currency(text) or "USD"   # default USD for US travel
        result.source_amount   = _detect_amount(text)

        filled = sum(bool(x) for x in [
            result.payment_method,
            result.place_type,
            result.source_amount,
        ])
        result.ocr_confidence = "High" if filled >= 3 else ("Low" if filled >= 1 else "None")

        logger.debug(
            f"  OCR [{file_path.name}] via {method}: "
            f"place='{result.place_type}'  "
            f"amount={result.source_amount} {result.source_currency}  "
            f"payment={result.payment_method}  "
            f"conf={result.ocr_confidence}"
        )

    except Exception as e:
        logger.warning(f"OCR extraction error [{file_path.name}]: {e}")
        result.ocr_confidence = "None"

    return result
