"""Image handling utilities for embedding in Word documents."""
from __future__ import annotations

from io import BytesIO
from pathlib import Path
from typing import Optional

from app.logger_setup import get_logger

logger = get_logger()

# Maximum print dimensions in centimetres (as requested)
MAX_WIDTH_CM = 14.0
MAX_HEIGHT_CM = 20.0

# Convert cm → inches for python-docx
CM_TO_INCH = 1 / 2.54
MAX_WIDTH_IN = MAX_WIDTH_CM * CM_TO_INCH    # ≈ 5.51"
MAX_HEIGHT_IN = MAX_HEIGHT_CM * CM_TO_INCH  # ≈ 7.87"

# Working pixel budget at 96 DPI (used for PIL resize only)
MAX_WIDTH_PX = int(MAX_WIDTH_IN * 96)    # ≈ 529 px
MAX_HEIGHT_PX = int(MAX_HEIGHT_IN * 96)  # ≈ 756 px


def _constrained_size_inches(w_px: int, h_px: int, dpi: int = 96) -> tuple[float, float]:
    """
    Return (width_inches, height_inches) that fits within MAX_WIDTH_IN × MAX_HEIGHT_IN
    while preserving the original aspect ratio.
    Both constraints are checked; the tighter one wins.
    """
    w_in = w_px / dpi
    h_in = h_px / dpi

    scale = 1.0
    if w_in > MAX_WIDTH_IN:
        scale = min(scale, MAX_WIDTH_IN / w_in)
    if h_in > MAX_HEIGHT_IN:
        scale = min(scale, MAX_HEIGHT_IN / h_in)

    return w_in * scale, h_in * scale


def load_image_bytes(file_path: Path) -> Optional[tuple[bytes, float, float]]:
    """
    Load an image, resize so it fits within 14 cm × 20 cm, and return
    (png_bytes, final_width_inches, final_height_inches).
    """
    try:
        from PIL import Image

        with Image.open(file_path) as img:
            img = img.convert("RGB")
            orig_w, orig_h = img.size

            # Calculate target print size in inches
            w_in, h_in = _constrained_size_inches(orig_w, orig_h)

            # Resize in pixels to match (keeps quality without over-scaling)
            target_w_px = int(w_in * 96)
            target_h_px = int(h_in * 96)
            if (target_w_px, target_h_px) != (orig_w, orig_h):
                img = img.resize((target_w_px, target_h_px), Image.LANCZOS)

            buf = BytesIO()
            img.save(buf, format="PNG")
            return buf.getvalue(), w_in, h_in

    except Exception as e:
        logger.warning(f"Could not load image {file_path}: {e}")
        return None


def pdf_all_pages_to_images(file_path: Path) -> list[tuple[bytes, float, float]]:
    """
    Convert ALL pages of a PDF to PNG bytes using PyMuPDF.
    Returns a list of (png_bytes, width_inches, height_inches).
    """
    results: list[tuple[bytes, float, float]] = []
    try:
        import fitz  # PyMuPDF

        doc = fitz.open(str(file_path))
        for page in doc:
            # Render at 150 DPI (matrix 1.5625 ≈ 150/96)
            mat = fitz.Matrix(1.5625, 1.5625)
            pix = page.get_pixmap(matrix=mat)
            w_in, h_in = _constrained_size_inches(pix.width, pix.height, dpi=150)
            img_bytes = pix.tobytes("png")
            results.append((img_bytes, w_in, h_in))

        logger.info(f"PDF '{file_path.name}' converted: {len(results)} page(s)")
    except Exception as e:
        logger.warning(f"Could not convert PDF to images '{file_path}': {e}")

    return results
