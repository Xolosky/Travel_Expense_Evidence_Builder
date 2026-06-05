"""Open files using the default Windows application."""
from __future__ import annotations

import os
import subprocess
from pathlib import Path

from app.logger_setup import get_logger

logger = get_logger()


def open_file(file_path: Path | str) -> None:
    """Open a file with the default Windows application."""
    path = Path(file_path)
    if not path.exists():
        logger.warning(f"File not found for preview: {path}")
        return
    try:
        os.startfile(str(path))
        logger.info(f"Opened: {path.name}")
    except Exception as e:
        logger.error(f"Could not open file {path}: {e}")


def open_file_location(file_path: Path | str) -> None:
    """Open the folder containing the file in Windows Explorer."""
    path = Path(file_path)
    folder = path.parent if path.is_file() else path
    try:
        subprocess.Popen(["explorer", str(folder)])
        logger.info(f"Opened folder: {folder}")
    except Exception as e:
        logger.error(f"Could not open folder {folder}: {e}")
