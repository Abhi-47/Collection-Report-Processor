# Collection Report Processor

**Built by Abhishek Shevante(AK-47)**

A self-contained Windows desktop application that converts raw Collection Report exports into exact formatted, A4 print-ready Excel workbooks—with automatic per-user Downloads detection and one-click temporary view/print.

## Download & Install (Windows)

1. Download **`CollectionReportProcessor_Setup_v1.0.exe`** from the [**Latest Release**](https://github.com/Abhi-47/Collection-Report-Processor/releases/latest).
2. Double-click to install (no Python, packages, internet, or Admin password required).
3. Launch **Collection Report Processor** from your **Desktop** or **Start Menu**.

> A portable single-file `CollectionReportProcessor.exe` is also attached to the release.

## Features

- **Auto-detects latest file from each user's Downloads folder** — resolves the real Windows Downloads folder (`SHGetKnownFolderPath`, even if moved to another drive/OneDrive) and loads the newest `YYYYMMDD_CollectionReport[ (N)].<ext>` file on startup. Includes an **Auto-Latest** button to refresh anytime.
- **Supports multiple raw formats** — HTML-table `.xls`, binary `.xls`, `.xlsx`/`.xlsm`, and `.csv`/`.tsv`.
- **Exact Excel formatting** — `Aptos Narrow` font, boxed merged header rows `1–6`, auto-extracted short branch from EDC (e.g., `013-BEED` → `BEED`), `d-mmm-yy` dates, preserved leading zeros in `Group ID` and `Receipt Number`, dynamic `Cash Rs:-` / `Phone Pay :-` (and any extra ledger) totals, medium bottom border under last ledger amount, Indian Rupees in words (`RUPEES ... ONLY`), and `Sign of Depositor` / `Sign Of BM` layout.
- **Live formulas + cached totals** — writes standard Excel formulas (`=SUMIF`, `=SUM`, `=B{total}`) with zero UDF/`#NAME?` issues and embeds cached numeric `<v>` values so every viewer displays real totals immediately.
- **Exact A4 Portrait print setup** — Narrow Margins (`1.91 cm` top/bottom, `0.64 cm` left/right) and **Fit All Columns on One Page** (`fitToWidth=1, fitToHeight=0`). Also supports copying print setup from any reference `.xlsx` template.
- **Output Modes** — **Separate Excel per CO (1 file per CO)**, **Combined Excel (1 sheet per CO)**, or **Both**.
- **Temp View & Print** — **Open in Excel (Temp)** opens formatted file(s) from `%TEMP%\CollectionReportTemp\` without cluttering Downloads (old temp folders auto-clean after 24 hours).
- **Save & Print Preview** — **Save to Folder** for permanent copies, plus one-click **Print Preview (A4)** HTML view.
- **Drag & Drop / Send To** — drop any raw file onto the Desktop shortcut or right-click → **Send to → Collection Report Processor**.

## Build From Source

Requires Python 3.12+ on Windows and [Inno Setup 6](https://jrsoftware.org/isinfo.php) (for the installer).

```powershell
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean --onefile --windowed --icon app.ico --version-file version_info.txt --name CollectionReportProcessor --hidden-import openpyxl.cell._writer --hidden-import xlrd --hidden-import bs4 app.py
& "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe" installer.iss
```

## Note on Privacy

No customer or collection report sample data is included in this repository.
