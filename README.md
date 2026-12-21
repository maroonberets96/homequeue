# HomeQueue

**HomeQueue** is a desktop housing waiting list and lettings manager built with Python and `pywebview` (Microsoft Edge WebView2). It combines paper applications, spreadsheet registers, online web-form submissions, and housing-system tenant exports into a single searchable register with automatic deduplication, audit history, and Excel reporting.

No server or database installation is required: the app runs locally as a single `.exe` alongside a `data/` folder.

## Key Features

- **Unified Waiting List Register**: Search and filter applicants by status, gender, bedroom need, preferred area, housing need (homelessness, medical, council register), household size, source, notes activity, and application date range.
- **Read-Only Drawer & Edit Mode**: Open any applicant to review details, uploaded ID/supporting documents, linked scanned PDFs, and submission history (`x2` / `x3` repeat-application badges). Click **Edit** to make changes with unsaved-change protection.
- **Automatic Deduplication & Duplicate Flagging**:
  - Merges repeat submissions across spreadsheet registers, Supported Exempt Accommodation (SEA) lists, and online CSV exports while preserving every application date and source.
  - Flags records that share a tenancy key, National Insurance number, full name, or phone number (with name similarity verification) as **Possible duplicates** for manual staff review without merging automatically.
- **Tenant Reconciliation & Imports**:
  - Import new online application CSV exports (`data/imports/Wix Housing Applications*.csv`) with automatic deduplication.
  - Sync housing-system tenant exports (`data/imports/housing_system_export.csv` or `.xlsx`) to automatically flag **Already Housed**, **Current Tenant – Transfer / Move-On**, and **Former Tenant (Re-Applying)** records, with a per-import change report saved to `exports/Import reports/`.
- **History, Contact Log & Activity Feed**: Record timestamped staff notes with edit/delete audit trails, pin priority cases to the top of the register, and browse a unified Activity Log across all applicants.
- **Applicant Email Drafts**: Open pre-filled reference-number emails in Outlook (or the default mail client) for staff review before sending, logging each draft in the applicant's contact history.
- **Retention & Archiving**: Review applicants whose latest application exceeds the 6-year retention window (excluding current/former tenants) to permanently delete or archive to `data/archive.csv`, with full restore support and a minimal audit trail in `data/cleanup_log.csv`.
- **Multi-Sheet Excel Export**: Generate a 5-sheet workbook (**Summary**, **Active Waiting List**, **Housed & Closed**, **Contact Log**, and **Full Details**) with Excel tables and column filters.
- **Accessibility & Theming**: Light, dark, and system themes plus per-user adjustable text size (`A-` / `A+` or `Ctrl +` / `Ctrl -` / `Ctrl 0`).

## Quick Start

### Running from source

Requires Python 3.10+ on Windows 10 or 11 (with Edge WebView2, pre-installed on Windows 11).

```powershell
pip install -r requirements.txt
python source/homequeue.py
```

To run an isolated test instance with the `(TEST COPY)` title banner, set `HOMEQUEUE_TEST_COPY=1` before launching.

### Initial Reconciliation from Raw Sources

Place source spreadsheets and CSV exports in `data/imports/`, then run:

```powershell
python source/build_master_waiting_list.py
```

This builds `data/waiting_list.csv`, `data/duplicates_log.csv`, and an initial Master Excel workbook in `exports/`.

## Building the `.exe`

```powershell
pip install pyinstaller
source\build_exe.bat
```

This produces `HomeQueue.exe` in the repository root and updates `app_version.txt` so running copies detect newly published builds.

## Data Files

All application data is stored locally relative to the app folder:

| Path | Description |
|---|---|
| `data/waiting_list.csv` | Master register of deduplicated applicant records |
| `data/duplicates_log.csv` | Audit trail of merged duplicate submissions |
| `data/properties.csv` | Imported housing-system property list |
| `data/pins.json` | Shared pinned applicant list |
| `data/archive.csv` | Archived records that can be restored in-app |
| `data/cleanup_log.csv` | Retention cleanup audit log (App ID, action, date) |
| `data/import_history.csv` | Log of all application and tenant imports |
| `data/imports/` | Copies of imported CSV/Excel files and scanned application PDFs |
| `backups/` | Automatic daily backups of register CSV files (last 60 kept) |
| `exports/` | Master Excel workbooks and per-import Excel reports |

---

Designed & built by [Yafa Studio](https://yafastudio.com)
