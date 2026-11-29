"""Application configuration and constants."""
from pathlib import Path
import os

# Application identity
APP_NAME = "Travel Expense Evidence Builder"
APP_SUBTITLE = "Monthly Travel Expense Evidence Pack"
APP_VERSION = "1.0.0"
APP_GENERATED_BY = "Travel Expense Evidence Builder"

# Default user values
DEFAULT_TRAVELER = os.getenv("TRAVELER_NAME", "")
DEFAULT_PROJECT = os.getenv("TRAVEL_PROJECT", "")
DEFAULT_COUNTRY = os.getenv("TRAVEL_COUNTRY", "")
DEFAULT_DESKTOP = Path(os.path.expanduser("~")) / "Desktop"

# Color palette (configurable)
THEME_COLORS = {
    "navy": "#001B3F",
    "blue": "#00A3E0",
    "cyan": "#00B5E2",
    "green": "#78BE20",
    "light_blue": "#E6F7FC",
    "light_gray": "#F4F6F8",
    "medium_gray": "#D9E1E8",
    "dark_gray": "#2E3A46",
    "white": "#FFFFFF",
    "warning": "#F5A623",
    "error": "#D0021B",
    "success": "#2EAD4B",
}

# Window dimensions
WINDOW_WIDTH = 1200
WINDOW_HEIGHT = 720
WINDOW_MIN_WIDTH = 1000
WINDOW_MIN_HEIGHT = 600

# Scanning config
SUPPORTED_EVIDENCE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff", ".pdf"}
EXCLUDED_EXTENSIONS = {".xlsx", ".xls", ".xlsm", ".csv", ".docx"}
EXCLUDED_FOLDERS = {"_expense_outputs", "output", "logs", "archive", "backup"}
SCAN_RECURSIVE = False

# Output folder name
OUTPUT_SUBFOLDER = "_expense_outputs"

# Excel sheet names
SHEET_EXPENSE_INDEX = "Expense_Index"
SHEET_FX_RATES = "FX_Rates"
SHEET_EVIDENCE_FILES = "Evidence_Files"
SHEET_KPI_DASHBOARD = "KPI_Dashboard"
SHEET_DATA_QUALITY = "Data_Quality"
SHEET_SUMMARY = "Summary"

# Status values
STATUS_READY = "Ready"
STATUS_SCANNING = "Scanning"
STATUS_EXCEL_CREATED = "Excel Created"
STATUS_WAITING_FX = "Waiting FX Rates"
STATUS_FX_UPDATED = "FX Updated"
STATUS_WORD_CREATED = "Word Created"
STATUS_PDF_CREATED = "PDF Created"
STATUS_ERROR = "Error"

STATUS_COLORS = {
    STATUS_READY: THEME_COLORS["medium_gray"],
    STATUS_SCANNING: THEME_COLORS["cyan"],
    STATUS_EXCEL_CREATED: THEME_COLORS["blue"],
    STATUS_WAITING_FX: THEME_COLORS["warning"],
    STATUS_FX_UPDATED: THEME_COLORS["green"],
    STATUS_WORD_CREATED: THEME_COLORS["green"],
    STATUS_PDF_CREATED: THEME_COLORS["green"],
    STATUS_ERROR: THEME_COLORS["error"],
}
