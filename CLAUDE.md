# Justwealth Mass Onboarding

## Project Overview

Batch processing pipeline for onboarding investment clients to Justwealth. Clients submit documents (investment statements, void cheques, driver's licenses) which are currently dumped into a single folder (`Mass Onboarding Documents/`). We organize them and extract data using Azure Document Intelligence, then encrypt sensitive fields and generate SQL for database import.

## Repo Structure

```
justwealth-mass-onboarding/
├── scripts/                          # all pipeline scripts
│   ├── organize_files.py             # Step 1: classify & copy docs into subfolders
│   ├── scan_void_checks.py           # Step 2a: extract banking info from void cheques
│   ├── scan_statements.py            # Step 2b: extract account data from statements
│   ├── extract_pacs.py               # Step 2c: extract PAC data from onboarding Excel files
│   ├── encrypt_banking.py            # Step 3: encrypt sensitive banking fields (planned)
│   └── generate_sql.py               # Step 4: turn CSVs into SQL INSERT queries (planned)
├── samples/                          # sample API responses, test fixtures
│   ├── azure_sample_void_check_output.json
│   ├── azure_sample_pdf_statement_scan_output.json
│   └── azure_sample_screenshot_statement_scan_output.json
├── temp/                             # onboarding Excel files (gitignored)
│   ├── Justwealth Onboarding File for A & B Clients...xlsx
│   └── Justwealth RESP Onboarding File_All Accounts...xlsx
├── output/                           # Excel/CSV results from scanners (gitignored)
├── Mass Onboarding Documents/        # raw client docs, flat folder (gitignored)
├── organized/                        # docs sorted into subfolders (gitignored)
│   ├── void_checks/
│   ├── statements_pdf/
│   ├── statements_screenshot/
│   ├── drivers_license/
│   └── other/
├── .env                              # Azure credentials (gitignored)
├── pyproject.toml
└── uv.lock
```

## Document Inventory

- **163 files** in `Mass Onboarding Documents/`
- File types: `.pdf` (67), `.png` (35), `.jpeg` (34), `.jpg` (24), `.JPG` (3)
- ~40+ unique clients (identified by "Firstname Lastname docs" suffix in filenames)

## Document Categories & Filename Patterns

| Category | Keywords in Filename | Typical Format |
|---|---|---|
| Void check | `void check`, `void cheque`, `void chq`, `PAD form`, `checking account`, `EFT doc`, `bank info` | PDF, some JPEG/JPG |
| Statement (PDF) | `stmt` (and NOT `Screenshot`) | PDF |
| Statement (Screenshot) | `Screenshot` | PNG, JPEG |
| Driver's license | `DL`, ` ID `, `Drivers License`, `passport` | JPEG, JPG, some PDF |
| Other | anything not matching above | varies |

## Pipeline Scripts

### 1. `scripts/organize_files.py` — File Organizer
Classifies and copies/moves files from `Mass Onboarding Documents/` into `organized/` subfolders.
- Classification is based on filename keyword matching (see patterns above)
- Preserve original filenames
- Log each file's classification decision
- **Do NOT delete originals** — copy by default, with a `--move` flag option

### 2. `scripts/scan_void_checks.py` — Void Check Scanner
Extracts banking info from void cheques using Azure Document Intelligence `prebuilt-check.us` model.
- Target data: payer name, address, transit number, institution number, account number, check number
- Includes per-field confidence scores (especially MICR sub-fields)
- Output: `output/void_checks_results.xlsx` (one row per cheque)
- `--retry` re-scans only rows missing MICR data

### 3. `scripts/scan_statements.py` — Statement Scanner
Extracts account data from investment statements using two Azure Document Intelligence **custom models**.
- **PDF model (`modern-advisor-pdf`)**: extracts ClientName, ClientAddress, AccountNumber, AccountType, AccountValue from page 1
- **Screenshot model (`modern-advisor-screenshot`)**: extracts ClientName, ClientNetWorth, and an `accounts` array (each with AccountType, AccountID, AccountValue)
- Account number cleaning: strip `#`, truncate to 8 chars, auto-correct `5`->`S` at position 7 (common OCR misread)
- Account type mapping via `ACCOUNT_TYPE_MAP` dict (exact -> normalized -> case-insensitive lookup)
- Net worth validation for screenshots: sum of account values vs reported ClientNetWorth ($5 tolerance)
- Output: `output/statements_results.xlsx` (one row per account; PDFs yield 1 row, screenshots yield N rows)
- CLI flags: `--pdf-only`, `--screenshot-only`, `--retry` (re-scans only rows with errors)
- Last run: 142 rows (21 PDFs + 41 screenshots), 141 success, 1 error, 6 account types needing mapping review

### 4. `scripts/extract_pacs.py` — PAC Extractor
Extracts pre-authorized contribution (PAC) instructions from two onboarding Excel files in `temp/`.
- **File 1 (A & B Clients)**: header row 4, data row 5+, PAC cols AQ–AX (43–50)
- **File 2 (RESP)**: header row 3, data row 4+, PAC cols AY–BD (51–56)
- Multi-row clients: name inherited from nearest non-empty row above
- Filters to rows with non-empty amount (27 total: 23 AB + 4 RESP)
- Frequency/date values preserved as-is (no parsing)
- Output: `output/pacs_raw.csv` (unified columns across both files)
- CLI flags: `--input1`, `--input2`, `--output`

### 5. `scripts/encrypt_banking.py` — Banking Info Encryption (planned)
Encrypts sensitive banking fields from scanner output.

### 6. `scripts/generate_sql.py` — SQL Insert Generator (planned)
Converts CSV results into SQL INSERT statements for database import.

## Tech Stack

- **Python 3.13** (managed by `uv`)
- **azure-ai-documentintelligence** (SDK for Azure Document Intelligence / Form Recognizer)
- **openpyxl** for Excel output (text-formatted columns, auto-sized)
- **python-dotenv** for environment variables
- No web framework needed — CLI scripts only

## Environment Variables (`.env`)

```
AZURE_DI_ENDPOINT=https://<resource-name>.cognitiveservices.azure.com/
AZURE_DI_KEY=<your-key>
```

## File Naming Convention (observed)

Files follow the pattern:
```
<Description> <Firstname Lastname> <docs|Docs|file>.{pdf|png|jpeg|jpg|JPG}
```
The client's full name typically appears as the second-to-last segment before "docs"/"Docs"/"file". Examples:
- `Void Cheque Bradley Hughes docs.pdf`
- `Screenshot of Rick's RRSP & TFSA with MA Rick Carson docs.png`
- `Andy MA RRSP stmt Andrew Appeldoorn file.pdf`

## Key Decisions

- Azure Document Intelligence prebuilt models for void checks; **custom trained models** for statements (`modern-advisor-pdf`, `modern-advisor-screenshot`)
- Keyword-based file classification (filenames are descriptive enough; no need for content-based classification)
- Excel (`.xlsx`) output for easy import into spreadsheets / downstream systems (AccountNumber formatted as text to preserve leading zeros)
- Scripts are independent — can run organizer first, then scanners on the organized subfolders
- All scripts resolve paths relative to project root via `Path(__file__).resolve().parent.parent`

## Running the Scripts

```bash
# 1. Install dependencies
uv sync

# 2. Set up .env with Azure credentials

# 3. Organize files
uv run scripts/organize_files.py

# 4. Scan void checks (after organizing)
uv run scripts/scan_void_checks.py

# 5. Scan statements (after organizing)
uv run scripts/scan_statements.py
uv run scripts/scan_statements.py --pdf-only       # PDFs only
uv run scripts/scan_statements.py --screenshot-only # screenshots only
uv run scripts/scan_statements.py --retry           # re-scan only errored rows

# 6. Extract PAC data from onboarding Excel files
uv run scripts/extract_pacs.py
```
