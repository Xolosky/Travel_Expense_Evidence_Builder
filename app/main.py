"""Entry point: supports --ui and CLI modes."""
from __future__ import annotations

import argparse
import sys
from pathlib import Path

from app.logger_setup import setup_logger, get_logger

PROJECT_ROOT = Path(__file__).parent.parent
LOG_DIR = PROJECT_ROOT / "logs"


def _launch_ui() -> None:
    import tkinter as tk
    from app.ui_app import TravelExpenseApp

    setup_logger(log_dir=LOG_DIR)
    root = tk.Tk()
    app = TravelExpenseApp(root)
    root.mainloop()


def _cmd_scan(input_folder: str) -> None:
    setup_logger(log_dir=LOG_DIR)
    logger = get_logger()
    from app.folder_scanner import scan_folder

    files = scan_folder(Path(input_folder))
    logger.info(f"Detected {len(files)} evidence file(s):")
    for ef in files:
        logger.info(f"  [{ef.sequence}] {ef.file_name} | Date: {ef.detected_date_str} | Method: {ef.date_detection_method}")


def _cmd_create_excel(input_folder: str) -> None:
    setup_logger(log_dir=LOG_DIR)
    logger = get_logger()
    from app.folder_scanner import scan_folder
    from app.expense_excel_builder import build_excel_base

    src = Path(input_folder)
    files = scan_folder(src)
    output_dir = src / "_expense_outputs"
    excel_path = build_excel_base(
        files=files,
        output_dir=output_dir,
        travel_month=src.name,
        source_folder=str(src),
    )
    logger.info(f"Excel base created: {excel_path}")


def _cmd_update_fx(excel_path: str) -> None:
    setup_logger(log_dir=LOG_DIR)
    logger = get_logger()
    from app.fx_rates import apply_fx_and_calculate
    from app.kpi_builder import update_kpi_dashboard

    path = Path(excel_path)
    updated = apply_fx_and_calculate(path)
    update_kpi_dashboard(updated)
    logger.info(f"FX updated Excel: {updated}")


def _cmd_create_word(excel_path: str) -> None:
    setup_logger(log_dir=LOG_DIR)
    logger = get_logger()
    from app.word_builder import build_word

    path = Path(excel_path)
    word_path = build_word(excel_path=path, output_dir=path.parent)
    logger.info(f"Word created: {word_path}")


def _cmd_create_pdf(word_path: str) -> None:
    setup_logger(log_dir=LOG_DIR)
    logger = get_logger()
    from app.pdf_builder import build_pdf

    path = Path(word_path)
    pdf_path = build_pdf(path)
    if pdf_path:
        logger.info(f"PDF created: {pdf_path}")
    else:
        logger.warning("PDF creation skipped or failed.")


def main() -> None:
    parser = argparse.ArgumentParser(description="Travel Expense Evidence Builder")
    parser.add_argument("--ui", action="store_true", help="Launch the graphical UI")
    parser.add_argument("--mode", choices=["scan", "create-excel", "update-fx", "create-word", "create-pdf"])
    parser.add_argument("--input", help="Source folder (for scan and create-excel modes)")
    parser.add_argument("--excel", help="Path to generated Excel (for update-fx and create-word modes)")
    parser.add_argument("--word", help="Path to validated Word document (for create-pdf mode)")

    args = parser.parse_args()

    if args.ui or len(sys.argv) == 1:
        _launch_ui()
        return

    if args.mode == "scan":
        if not args.input:
            parser.error("--input required for scan mode")
        _cmd_scan(args.input)
    elif args.mode == "create-excel":
        if not args.input:
            parser.error("--input required for create-excel mode")
        _cmd_create_excel(args.input)
    elif args.mode == "update-fx":
        if not args.excel:
            parser.error("--excel required for update-fx mode")
        _cmd_update_fx(args.excel)
    elif args.mode == "create-word":
        if not args.excel:
            parser.error("--excel required for create-word mode")
        _cmd_create_word(args.excel)
    elif args.mode == "create-pdf":
        if not args.word:
            parser.error("--word required for create-pdf mode")
        _cmd_create_pdf(args.word)
    else:
        parser.print_help()


if __name__ == "__main__":
    main()
