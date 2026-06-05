# AGENTS.md — Travel Expense Evidence Builder

This file defines rules for AI agents and automated tooling working on this codebase.

---

## Project Purpose

This is a local-first Windows desktop application for building monthly travel expense evidence packs. It processes user-provided evidence files (images and PDFs) and produces structured Excel workbooks, Word documents, and PDF copies.

---

## Folder Rules

- `app/` — All Python application modules. Do not create subpackages here without explicit instruction.
- `data/input/` — Reserved for sample input files. Do not write generated outputs here.
- `data/output/` — Reserved for sample outputs. Do not write session outputs here.
- `docs/` — Documentation only. Do not store generated files here.
- `logs/` — Log files only. Do not read or process log files as input data.
- `scripts/` — Launch scripts only (PowerShell, VBS). Do not add Python scripts here.
- `tests/` — Unit and integration tests only.
- `_expense_outputs/` — Created at runtime inside the user's source folder. Never read this folder as input. Never scan it for evidence files.

---

## File Safety Rules

- NEVER move, rename, or delete any evidence file in the source folder. The scanner is strictly read-only.
- NEVER write to the user's source folder except to create the `_expense_outputs` subfolder.
- NEVER write to system directories, AppData, or the Windows registry.
- NEVER create scheduled tasks, startup entries, or persistent background processes.
- NEVER modify existing generated Excel or Word files in-place from outside the app. Always save to a new timestamped file.

---

## No Excel Source Scanning Rule

- The scanner (`folder_scanner.py`) must NEVER include `.xlsx`, `.xls`, `.xlsm`, `.csv`, or `.docx` files in scan results.
- These extensions are explicitly excluded via `EXCLUDED_EXTENSIONS` in `config.py`.
- This prevents the app from accidentally treating a previously generated Excel as evidence.

---

## No Book1.xlsx Dependency

- The application does NOT rely on a template Excel file (`Book1.xlsx` or similar).
- All Excel workbooks are created programmatically using `openpyxl`.
- Do not introduce any dependency on a pre-existing template file.

---

## Coding Standards

- Use Python 3.10+ syntax. `X | Y` union types and `match/case` are acceptable.
- All modules must use `from __future__ import annotations` for forward references.
- Use `pathlib.Path` for all file system paths. Never use raw string concatenation for paths.
- Use the application logger (`from app.logger_setup import get_logger`) in all modules. Never use `print()` for operational output.
- Lazy imports inside functions are acceptable for heavy dependencies (openpyxl, docx, fitz, win32com) to keep UI startup fast.
- Do not use `os.path` — use `pathlib.Path` exclusively.

---

## Dependency Rules

- Do not add new third-party dependencies without updating `requirements.txt`.
- tkinter is part of the Python standard library and must not be listed in `requirements.txt`.
- pywin32 is Windows-only. Any code using `win32com` must be wrapped in a try/except for `ImportError`.
- PyMuPDF (`fitz`) must be wrapped in try/except. PDF features should degrade gracefully if unavailable.
- Do not add GUI frameworks (Qt, wx, etc.). The UI stack is tkinter only.

---

## Validation Rules

- The FX_Rates sheet uses row 1 as an instruction box and row 2 as headers. Data starts at row 3. Parsers must respect this.
- The Expense_Index sheet uses row 1 as headers. Data starts at row 2. Never skip this.
- Date formats in output files use `DD-MM-YYYY`. Do not change this without updating all format strings.
- FX rates are USD to CLP. Do not invert or change the rate direction.
- All totals in USD use 2 decimal places. All totals in CLP use 0 decimal places (integer rounding).

---

## Output and Reporting Format

- All output files are saved to a timestamped subfolder: `<output_dir>/<YYYYMMDD_HHMMSS>/`.
- File naming convention: `travel_expense_index_<ts>.xlsx`, `travel_expense_index_fx_updated_<ts>.xlsx`, `travel_expense_evidence_pack_<ts>.docx`, `travel_expense_evidence_pack_<ts>.pdf`.
- Log messages use the step prefix format: `[1/6]`, `[2/6]`, etc.
- Do not change output file naming conventions without updating all references.

---

## Corporate Environment Constraints

- The app must run without administrator privileges.
- The app must work in environments where internet access is blocked (all FX data is entered manually).
- The app must work in environments where PowerShell execution policy is restricted (the VBS launcher uses `-ExecutionPolicy Bypass`).
- Do not add telemetry, analytics, error reporting services, or any network calls.
- Do not read, transmit, or log the contents of evidence files (images, PDFs) beyond what is needed for embedding.

---

## Manual FX Control Rule

- FX rates are ALWAYS entered manually by the user in the `FX_Rates` sheet.
- Do not implement automatic FX rate fetching from any API or web service.
- Do not add any code that makes HTTP requests for FX data.
- The only correct source of FX rates is the `FX_Rates` sheet in the generated Excel workbook.

---

## Manual Word Validation Before PDF Rule

- The Word document must be reviewed and validated by the user before PDF export.
- The UI warns the user if FX has not been updated before generating Word.
- The PDF step is always a separate manual action. Do not auto-chain Word-to-PDF without user confirmation.
- Do not silently overwrite an existing PDF. Always use a new timestamp.
