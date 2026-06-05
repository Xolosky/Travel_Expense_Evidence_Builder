"""Scan a folder for evidence files (images and PDFs only)."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
from typing import Optional

from app.config import (
    EXCLUDED_FOLDERS,
    SCAN_RECURSIVE,
    SUPPORTED_EVIDENCE_EXTENSIONS,
)
from app.logger_setup import get_logger

logger = get_logger()

# Allow importing constant
OUTPUT_SUBFOLDER_NAME = "_expense_outputs"

_MONTH_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


@dataclass
class EvidenceFile:
    """Represents a single scanned evidence file."""
    file_path: Path
    sequence: int = 0
    include: bool = True
    detected_date: Optional[date] = None
    date_detection_method: str = "Missing"
    file_size_kb: float = 0.0
    modified_date: Optional[datetime] = None
    created_date: Optional[datetime] = None
    status: str = "Detected"
    open_status: str = "Not Opened"
    notes: str = ""

    @property
    def file_name(self) -> str:
        return self.file_path.name

    @property
    def file_type(self) -> str:
        return self.file_path.suffix.lower()

    @property
    def detected_date_str(self) -> str:
        if self.detected_date:
            return self.detected_date.strftime("%d-%m-%Y")
        return ""

    @property
    def modified_date_str(self) -> str:
        if self.modified_date:
            return self.modified_date.strftime("%d-%m-%Y %H:%M")
        return ""


def _try_parse_date_from_filename(stem: str) -> tuple[Optional[date], str]:
    """Attempt to extract a date from the file stem. Returns (date, method)."""
    stem_lower = stem.lower()

    # YYYYMMDD (8 consecutive digits)
    m = re.search(r"(\d{8})", stem)
    if m:
        try:
            d = datetime.strptime(m.group(1), "%Y%m%d").date()
            return d, "Filename YYYYMMDD"
        except ValueError:
            pass

    # YYYY-MM-DD / YYYY_MM_DD
    m = re.search(r"(\d{4})[_\-\.](\d{2})[_\-\.](\d{2})", stem)
    if m:
        try:
            d = date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            return d, "Filename YYYY-MM-DD"
        except ValueError:
            pass

    # DD-MM-YYYY / DD_MM_YYYY / DD.MM.YYYY
    m = re.search(r"(\d{2})[_\-\.](\d{2})[_\-\.](\d{4})", stem)
    if m:
        try:
            d = date(int(m.group(3)), int(m.group(2)), int(m.group(1)))
            return d, "Filename DD-MM-YYYY"
        except ValueError:
            pass

    # MM-DD-YYYY (ambiguous, attempt only when day > 12 in second group)
    m = re.search(r"(\d{2})[_\-\.](\d{2})[_\-\.](\d{4})", stem)
    if m:
        try:
            mm, dd, yyyy = int(m.group(1)), int(m.group(2)), int(m.group(3))
            if dd > 12:
                d = date(yyyy, mm, dd)
                return d, "Filename MM-DD-YYYY"
        except ValueError:
            pass

    # mon_DD (e.g. may_02, may_03)
    m = re.search(r"(jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[_\-]?(\d{1,2})", stem_lower)
    if m:
        month_num = _MONTH_MAP[m.group(1)]
        day = int(m.group(2))
        current_year = datetime.now().year
        try:
            d = date(current_year, month_num, day)
            return d, "Filename MON-DD"
        except ValueError:
            pass

    # DD-MM (e.g. 13-05, 14_05) -- assume current year
    m = re.search(r"(\d{2})[_\-](\d{2})(?!\d)", stem)
    if m:
        try:
            dd, mm = int(m.group(1)), int(m.group(2))
            if 1 <= dd <= 31 and 1 <= mm <= 12:
                d = date(datetime.now().year, mm, dd)
                return d, "Filename DD-MM"
        except ValueError:
            pass

    return None, "Missing"


def _try_exif_date(file_path: Path) -> tuple[Optional[date], str]:
    """Try to extract DateTimeOriginal from image EXIF."""
    try:
        from PIL import Image
        from PIL.ExifTags import TAGS

        with Image.open(file_path) as img:
            exif_data = img._getexif()
            if exif_data:
                for tag_id, value in exif_data.items():
                    tag = TAGS.get(tag_id, tag_id)
                    if tag == "DateTimeOriginal":
                        dt = datetime.strptime(value, "%Y:%m:%d %H:%M:%S")
                        return dt.date(), "EXIF DateTimeOriginal"
    except Exception:
        pass
    return None, "Missing"


def _get_file_modified_date(file_path: Path) -> Optional[datetime]:
    try:
        return datetime.fromtimestamp(file_path.stat().st_mtime)
    except Exception:
        return None


def _get_file_created_date(file_path: Path) -> Optional[datetime]:
    try:
        return datetime.fromtimestamp(file_path.stat().st_ctime)
    except Exception:
        return None


def scan_folder(folder_path: Path | str) -> list[EvidenceFile]:
    """Scan a folder for evidence files. Returns list sorted by detected_date."""
    folder_path = Path(folder_path)
    if not folder_path.exists():
        logger.error(f"Folder does not exist: {folder_path}")
        return []

    results: list[EvidenceFile] = []

    if SCAN_RECURSIVE:
        iterator = folder_path.rglob("*")
    else:
        iterator = folder_path.iterdir()

    for item in iterator:
        # Skip excluded subdirectories
        if item.is_dir():
            continue
        if any(excl in item.parts for excl in EXCLUDED_FOLDERS):
            continue
        if item.suffix.lower() not in SUPPORTED_EVIDENCE_EXTENSIONS:
            continue
        # Skip files inside _expense_outputs
        if OUTPUT_SUBFOLDER_NAME in str(item):
            continue

        ef = _build_evidence_file(item)
        results.append(ef)

    # Sort by detected_date (None goes last), then by file name
    results.sort(key=lambda e: (e.detected_date is None, e.detected_date or date.max, e.file_name))

    for idx, ef in enumerate(results, start=1):
        ef.sequence = idx

    logger.info(f"[1/6] Scanning evidence files... Found {len(results)} files in {folder_path}")
    return results


def _build_evidence_file(file_path: Path) -> EvidenceFile:
    stat = file_path.stat()
    size_kb = round(stat.st_size / 1024, 2)
    modified = _get_file_modified_date(file_path)
    created = _get_file_created_date(file_path)

    # Date detection priority
    detected_date: Optional[date] = None
    method = "Missing"

    # 1. Filename
    detected_date, method = _try_parse_date_from_filename(file_path.stem)

    # 2. EXIF (only for images)
    if detected_date is None and file_path.suffix.lower() in {".jpg", ".jpeg", ".png", ".tif", ".tiff"}:
        detected_date, method = _try_exif_date(file_path)

    # 3. File modified date
    if detected_date is None and modified:
        detected_date = modified.date()
        method = "File Modified Date"

    return EvidenceFile(
        file_path=file_path,
        detected_date=detected_date,
        date_detection_method=method,
        file_size_kb=size_kb,
        modified_date=modified,
        created_date=created,
    )
