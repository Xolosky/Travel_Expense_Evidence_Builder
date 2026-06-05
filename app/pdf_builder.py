"""Generate PDF copy from a validated Word document."""
from __future__ import annotations

from datetime import datetime
from pathlib import Path

from app.logger_setup import get_logger

logger = get_logger()


def build_pdf(word_path: Path) -> Path | None:
    """Convert Word document to PDF using Microsoft Word COM automation."""
    logger.info("[6/6] 📄 Creating PDF copy...")

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    pdf_path = word_path.parent / f"travel_expense_evidence_pack_{ts}.pdf"

    word_app = None
    try:
        import win32com.client

        word_app = win32com.client.Dispatch("Word.Application")
        word_app.Visible = False

        # Must pass absolute path as a string
        abs_word = str(word_path.resolve())
        abs_pdf  = str(pdf_path.resolve())

        doc = word_app.Documents.Open(abs_word)
        doc.SaveAs2(abs_pdf, FileFormat=17)   # 17 = wdFormatPDF
        doc.Close(SaveChanges=False)
        word_app.Quit()
        word_app = None

        logger.info(f"PDF saved: {pdf_path}")
        return pdf_path

    except ImportError:
        logger.warning(
            "PDF export skipped — pywin32 not installed. "
            "Run: pip install pywin32"
        )
        return None
    except Exception as e:
        logger.error(f"PDF generation failed: {e}")
        return None
    finally:
        # Always try to close Word cleanly
        if word_app is not None:
            try:
                word_app.Quit()
            except Exception:
                pass
