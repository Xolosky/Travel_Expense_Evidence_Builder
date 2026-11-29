# Travel Expense Evidence Builder

A local-first Windows desktop application for building monthly travel expense evidence packs from scanned receipts and invoices (images and PDFs).

---

## Purpose

This tool automates the process of:

1. Scanning a folder of expense evidence files (JPG, PNG, PDF, etc.)
2. Building a structured Excel workbook with an expense index, FX rates sheet, data quality checks, and KPI dashboard
3. Generating a Word evidence pack with embedded images and structured metadata per ticket
4. Exporting a PDF copy via Microsoft Word automation

All processing happens locally. No cloud services, no internet required, no data leaves your machine.

---

## User Workflow (6 Steps)

**Step 1 — Select Folder**
Browse to the folder containing your travel expense evidence files (receipts, invoices, tickets).

**Step 2 — Scan Evidence Files**
Click "Scan Evidence Files". The app detects all supported files (JPG, PNG, PDF, etc.), extracts dates from filenames or EXIF data, and lists them in the file table.

**Step 3 — Create Excel Base**
Click "Create Excel Base". The app creates a timestamped Excel workbook with:
- `Expense_Index` — one row per evidence file, ready for manual data entry
- `FX_Rates` — list of unique expense dates requiring USD/CLP exchange rates
- `Evidence_Files` — raw file metadata
- `KPI_Dashboard` — placeholder until FX is updated
- `Data_Quality` — flagged issues
- `Summary` — run metadata

**Step 4 — Complete FX Rates Manually**
Open the generated Excel file. In the `FX_Rates` sheet, fill in the `FX Rate To CLP` column for each date. Also complete the `Expense_Index` sheet with payment method, place/type, detail, category, source currency, and source amount for each ticket.

**Step 5 — Update FX and KPIs**
Click "Update FX and KPIs". The app reads the completed FX rates, calculates USD and CLP totals for each expense row, and regenerates the KPI Dashboard.

**Step 6 — Create Word Evidence Pack**
Click "Create Word Evidence Pack". The app generates a `.docx` file with:
- Document information header
- Executive summary with totals
- Full expense summary table
- Individual ticket sections with embedded images or PDF previews

**Step 7 (Optional) — Create PDF Copy**
Click "Create PDF Copy". Uses Microsoft Word COM automation to export the `.docx` to `.pdf`. Requires Microsoft Word installed.

---

## Installation

### Prerequisites

- Python 3.10 or later
- Microsoft Word (for PDF export only)

### Step 1 — Create Virtual Environment

```powershell
cd C:\Users\s.arevalo.munoz\Laboratory\travel_expense_evidence_builder
python -m venv .venv
```

### Step 2 — Activate Virtual Environment

```powershell
.\.venv\Scripts\Activate.ps1
```

### Step 3 — Install Dependencies

```powershell
pip install -r requirements.txt
```

---

## Running the Application

### Option A — PowerShell (Recommended)

```powershell
cd C:\Users\s.arevalo.munoz\Laboratory\travel_expense_evidence_builder
.\.venv\Scripts\Activate.ps1
python -m app.main --ui
```

### Option B — Run Script

```powershell
.\scripts\run_app.ps1
```

### Option C — VBS Silent Launcher (Minimized Window)

Double-click `scripts\run_app_hidden.vbs` to launch the UI with a minimized PowerShell window.

---

## CLI Examples

All modes are available without the UI.

### Scan a folder

```powershell
python -m app.main --mode scan --input "C:\Expenses\May2026"
```

### Create Excel base

```powershell
python -m app.main --mode create-excel --input "C:\Expenses\May2026"
```

### Update FX rates and KPIs

```powershell
python -m app.main --mode update-fx --excel "C:\Expenses\May2026\_expense_outputs\20260603_120000\travel_expense_index_20260603_120000.xlsx"
```

### Create Word evidence pack

```powershell
python -m app.main --mode create-word --excel "C:\Expenses\May2026\_expense_outputs\20260603_120000\travel_expense_index_fx_updated_20260603_130000.xlsx"
```

### Create PDF copy

```powershell
python -m app.main --mode create-pdf --word "C:\Expenses\May2026\_expense_outputs\20260603_120000\travel_expense_evidence_pack_20260603_140000.docx"
```

---

## Output Structure

Each run creates a timestamped subfolder inside the output directory:

```
_expense_outputs/
  20260603_120000/
    travel_expense_index_20260603_120000.xlsx         (Step 3 output)
    travel_expense_index_fx_updated_20260603_130000.xlsx  (Step 5 output)
    travel_expense_evidence_pack_20260603_140000.docx    (Step 6 output)
    travel_expense_evidence_pack_20260603_150000.pdf     (Step 7 output)
```

---

## Safety Notes

- Evidence files are NEVER moved, renamed, or deleted. The scanner is read-only.
- The app never writes to your source folder except creating the `_expense_outputs` subfolder.
- No startup tasks, scheduled tasks, or registry entries are created.
- The VBS launcher is a manual double-click tool only. It does not install anything.
- All outputs are saved to the output folder. No files are written to system directories.

---

## Known Limitations

- PDF export requires Microsoft Word installed on the machine (uses COM automation via pywin32).
- PDF first-page previews in Word require PyMuPDF (`fitz`) to be installed.
- EXIF date extraction requires Pillow and works only for JPEG/PNG/TIFF files.
- Folder scanning is non-recursive by default (only top-level files are scanned).
- FX rates must be entered manually. No automatic FX rate lookup is performed.

---

## Troubleshooting

**"No module named 'openpyxl'"**
Activate the virtual environment and run `pip install -r requirements.txt`.

**PDF export fails with COM error**
Ensure Microsoft Word is installed and not open with the target document. Try running as administrator if COM dispatch fails.

**Dates show as "File Modified Date"**
Rename your evidence files to include the expense date in the filename (e.g., `receipt_2026-05-15.jpg`) for more accurate date detection.

**Tree shows 0 files after scanning**
Verify the source folder contains files with supported extensions: `.jpg`, `.jpeg`, `.png`, `.webp`, `.bmp`, `.tif`, `.tiff`, `.pdf`.

**FX update shows "Missing FX Rate" for all rows**
Open the generated Excel, go to the `FX_Rates` sheet, and fill in the `FX Rate To CLP` column for each date before clicking Update FX and KPIs.

---

## Configuration (optional)

Default form values are read from environment variables, so no personal data lives in the code:

| Variable | Meaning |
|---|---|
| `TRAVELER_NAME` | Pre-filled traveler name |
| `TRAVEL_PROJECT` | Pre-filled project |
| `TRAVEL_COUNTRY` | Pre-filled country |
