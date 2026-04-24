"""Scan investment statements using Azure Document Intelligence custom models.

Extracts account data from PDF statements (modern-advisor-pdf model) and
screenshot statements (modern-advisor-screenshot model). PDFs yield one row
per file; screenshots can yield multiple rows (one per account).

Usage:
  uv run scripts/scan_statements.py                # full scan of all files
  uv run scripts/scan_statements.py --pdf-only     # scan only PDFs
  uv run scripts/scan_statements.py --screenshot-only  # scan only screenshots
  uv run scripts/scan_statements.py --retry         # re-scan only rows with errors
"""

import argparse
import os
import re
import sys
import time
from pathlib import Path

from azure.ai.documentintelligence import DocumentIntelligenceClient
from azure.ai.documentintelligence.models import AnalyzeDocumentRequest
from azure.core.credentials import AzureKeyCredential
from dotenv import load_dotenv
from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter

SUPPORTED_EXTENSIONS = {".pdf", ".png", ".jpeg", ".jpg"}

COLUMNS = [
    "Filename",
    "SourceType",
    "ClientName",
    "ClientAddress",
    "AccountNumber",
    "AccountNumberWarning",
    "OriginalAccountType",
    "MappedAccountType",
    "AccountValue",
    "LowestConfidence",
    "NetWorthCheck",
    "Error",
]

STRING_COLUMNS = {"AccountNumber"}

MAX_RETRIES = 3
RETRY_DELAY = 5  # seconds

ACCOUNT_TYPE_MAP = {
    # TFSA
    "TFSA": "TFSA",
    "TFSA TFSA": "",  # OCR noise — needs manual review
    "TFSA & vacn fund": "",  # OCR noise — needs manual review
    "TFSA Alicia's TFSA LT": "",  # OCR noise — needs manual review
    "TFSA Harold's TFSA LT": "",  # OCR noise — needs manual review
    "TFSA Lisa's TFSA": "",  # OCR noise — needs manual review
    # RRSP
    "RRSP": "RRSP",
    "Individual RRSP": "RRSP",
    "Individual RSP": "RRSP",
    "RSP": "RRSP",
    # Spousal RRSP
    "Spousal RSP": "Spousal RRSP",
    "Spousal RRSP": "Spousal RRSP",
    "Spsl RSP": "Spousal RRSP",
    # RRIF
    "RIF": "RRIF",
    "RRIF": "RRIF",
    "Individual RRIF": "RRIF",
    # Spousal RRIF
    "Spousal RIF": "Spousal RRIF",
    "Spousal RRIF": "Spousal RRIF",
    "Spsl RIF": "Spousal RRIF",
    # LIF
    "LIF": "LIF",
    "Life Income Fund (LIF)": "LIF",
    # LIRA
    "LIRA": "LIRA",
    "Locked-in Retirement Account (LIRA)": "LIRA",
    # RESP
    "RESP": "RESP",
    "Family RESP": "RESP",
    "Individual RESP": "RESP",
    # Non-Registered
    "Non-Registered": "Non-Registered",
    "Non-registered": "Non-Registered",
    "Non Reg": "Non-Registered",
    "Joint - Right of Survivorship": "Non-Registered",
    "Joint Right of Survivorship": "Non-Registered",
    "Joint WROS": "Non-Registered",
    # Other registered accounts
    "LRSP": "LRSP",
    "FHSA": "FHSA",
    "RDSP": "RDSP",
    "PRIF": "PRIF",
    "RLIF": "RLIF",
    "LRIF": "LRIF",
    "GRRSP": "GRRSP",
    "GTFSA": "GTFSA",
    # OCR noise — needs manual review
    "Jessa": "",  # OCR noise — needs manual review
}


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def parse_dollar_value(s):
    """Parse a dollar string like '$543,534.22' into a float. Returns None on failure."""
    if not s:
        return None
    cleaned = re.sub(r"[^\d.]", "", s)
    try:
        return float(cleaned)
    except ValueError:
        return None


def clean_account_number(raw):
    """Clean an account number string.

    Rules:
      1. Strip leading '#'
      2. Truncate to 8 characters
      3. If char at index 6 is '5', auto-correct to 'S' (common OCR misread).
         If it's any other digit, leave as-is but return a warning.

    Returns (cleaned_number, warning_string).
    """
    if not raw:
        return ("", "")
    s = raw.lstrip("#").strip()
    s = s[:8]

    warning = ""
    if len(s) >= 7:
        ch = s[6]
        if ch == "5":
            s = s[:6] + "S" + s[7:]
        elif ch.isdigit():
            warning = f"Position 7 is '{ch}' (expected letter) — needs manual review"

    return (s, warning)


def clean_account_type(raw):
    """Normalize account type string: replace newlines with spaces, strip."""
    if not raw:
        return ""
    return raw.replace("\n", " ").strip()


def map_account_type(original):
    """Map an account type to Justwealth's standard types.

    Tries exact match, then normalized (title-case), then case-insensitive.
    Returns 'UNMAPPED' if no match found.
    """
    if not original:
        return "UNMAPPED"

    # Exact match
    if original in ACCOUNT_TYPE_MAP:
        return ACCOUNT_TYPE_MAP[original]

    # Normalized: collapse whitespace variations
    normalized = " ".join(original.split())
    if normalized in ACCOUNT_TYPE_MAP:
        return ACCOUNT_TYPE_MAP[normalized]

    # Case-insensitive
    lower = normalized.lower()
    for key, val in ACCOUNT_TYPE_MAP.items():
        if key.lower() == lower:
            return val

    return "UNMAPPED"


def get_field(fields, field_name):
    """Safely get a field from the document fields dict."""
    if not fields:
        return None
    return fields.get(field_name)


def get_confidence(field):
    """Get the confidence score from a field, or None if missing."""
    if field is None:
        return None
    return field.confidence if field.confidence is not None else None


def lowest_confidence(*values):
    """Return the minimum confidence from a list, ignoring Nones."""
    valid = [v for v in values if v is not None]
    if not valid:
        return ""
    return min(valid)


def make_row(**kwargs):
    """Create a row dict with all COLUMNS defaulting to empty string."""
    row = {col: "" for col in COLUMNS}
    row.update(kwargs)
    return row


# ---------------------------------------------------------------------------
# PDF parsing
# ---------------------------------------------------------------------------

def parse_pdf_statement(filepath, client):
    """Analyze a single PDF statement and return a 1-element list of row dicts."""
    filename = Path(filepath).name
    row = make_row(Filename=filename, SourceType="PDF")

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            with open(filepath, "rb") as f:
                poller = client.begin_analyze_document(
                    "modern-advisor-pdf", body=f, pages="1"
                )
            result = poller.result()

            if not result.documents:
                row["Error"] = "No documents extracted"
                return [row]

            doc = result.documents[0]
            fields = doc.fields

            # ClientName
            name_field = get_field(fields, "ClientName")
            if name_field and name_field.value_string:
                row["ClientName"] = name_field.value_string.replace("\n", " ")

            # ClientAddress
            addr_field = get_field(fields, "ClientAddress")
            if addr_field and addr_field.value_string:
                row["ClientAddress"] = addr_field.value_string.replace("\n", ", ")

            # AccountNumber
            acct_field = get_field(fields, "AccountNumber")
            raw_acct = ""
            if acct_field and acct_field.value_string:
                raw_acct = acct_field.value_string
            cleaned_acct, acct_warning = clean_account_number(raw_acct)
            row["AccountNumber"] = cleaned_acct
            row["AccountNumberWarning"] = acct_warning

            # AccountType
            type_field = get_field(fields, "AccountType")
            raw_type = ""
            if type_field and type_field.value_string:
                raw_type = type_field.value_string
            original_type = clean_account_type(raw_type)
            row["OriginalAccountType"] = original_type
            row["MappedAccountType"] = map_account_type(original_type)

            # AccountValue
            val_field = get_field(fields, "AccountValue")
            if val_field and val_field.value_string:
                row["AccountValue"] = val_field.value_string

            # LowestConfidence across key fields
            row["LowestConfidence"] = lowest_confidence(
                get_confidence(acct_field),
                get_confidence(type_field),
                get_confidence(val_field),
            )

            row["Error"] = ""
            return [row]

        except Exception as e:
            error_str = str(e)
            if "429" in error_str and attempt < MAX_RETRIES:
                print(f"rate limited, retrying in {RETRY_DELAY}s ... ", end="", flush=True)
                time.sleep(RETRY_DELAY)
                continue
            row["Error"] = error_str
            return [row]

    return [row]


# ---------------------------------------------------------------------------
# Screenshot parsing
# ---------------------------------------------------------------------------

def parse_screenshot_statement(filepath, client):
    """Analyze a screenshot statement and return N row dicts (one per account)."""
    filename = Path(filepath).name

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            with open(filepath, "rb") as f:
                poller = client.begin_analyze_document(
                    "modern-advisor-screenshot", body=f
                )
            result = poller.result()

            if not result.documents:
                return [make_row(Filename=filename, SourceType="Screenshot", Error="No documents extracted")]

            doc = result.documents[0]
            fields = doc.fields

            # Top-level fields
            name_field = get_field(fields, "ClientName")
            client_name = ""
            if name_field and name_field.value_string:
                client_name = name_field.value_string.replace("\n", " ")

            net_worth_field = get_field(fields, "ClientNetWorth")
            net_worth_str = ""
            if net_worth_field and net_worth_field.value_string:
                net_worth_str = net_worth_field.value_string
            total_net_worth = parse_dollar_value(net_worth_str)

            # Accounts array
            accounts_field = get_field(fields, "accounts")
            if not accounts_field or not accounts_field.value_array:
                return [make_row(
                    Filename=filename, SourceType="Screenshot",
                    ClientName=client_name, Error="No accounts array found",
                )]

            rows = []
            account_values_sum = 0.0

            for acct_obj in accounts_field.value_array:
                row = make_row(Filename=filename, SourceType="Screenshot", ClientName=client_name)

                acct_fields = acct_obj.value_object if acct_obj.value_object else {}

                # AccountID → AccountNumber
                id_field = acct_fields.get("AccountID")
                raw_acct = ""
                if id_field and id_field.value_string:
                    raw_acct = id_field.value_string
                cleaned_acct, acct_warning = clean_account_number(raw_acct)
                row["AccountNumber"] = cleaned_acct
                row["AccountNumberWarning"] = acct_warning

                # AccountType
                type_field = acct_fields.get("AccountType")
                raw_type = ""
                if type_field and type_field.value_string:
                    raw_type = type_field.value_string
                original_type = clean_account_type(raw_type)
                row["OriginalAccountType"] = original_type
                row["MappedAccountType"] = map_account_type(original_type)

                # AccountValue
                val_field = acct_fields.get("AccountValue")
                if val_field and val_field.value_string:
                    row["AccountValue"] = val_field.value_string
                    parsed = parse_dollar_value(val_field.value_string)
                    if parsed is not None:
                        account_values_sum += parsed

                # LowestConfidence
                row["LowestConfidence"] = lowest_confidence(
                    get_confidence(id_field),
                    get_confidence(type_field),
                    get_confidence(val_field),
                )

                rows.append(row)

            # Net worth validation
            if total_net_worth is not None and rows:
                diff = abs(account_values_sum - total_net_worth)
                if diff <= 5.0:
                    net_worth_check = "PASS"
                else:
                    net_worth_check = f"MISMATCH (sum=${account_values_sum:,.2f} vs total=${total_net_worth:,.2f})"
                for row in rows:
                    row["NetWorthCheck"] = net_worth_check

            return rows

        except Exception as e:
            error_str = str(e)
            if "429" in error_str and attempt < MAX_RETRIES:
                print(f"rate limited, retrying in {RETRY_DELAY}s ... ", end="", flush=True)
                time.sleep(RETRY_DELAY)
                continue
            return [make_row(Filename=filename, SourceType="Screenshot", Error=error_str)]

    return [make_row(Filename=filename, SourceType="Screenshot", Error="Max retries exceeded")]


# ---------------------------------------------------------------------------
# Processing
# ---------------------------------------------------------------------------

def process_files(files, source_type, client):
    """Process a list of files and return all result rows."""
    rows = []
    for i, filepath in enumerate(files, 1):
        print(f"[{i}/{len(files)}] Processing: {filepath.name} ... ", end="", flush=True)

        if source_type == "PDF":
            file_rows = parse_pdf_statement(str(filepath), client)
        else:
            file_rows = parse_screenshot_statement(str(filepath), client)

        has_error = any(r["Error"] for r in file_rows)
        if has_error:
            err_msg = next((r["Error"] for r in file_rows if r["Error"]), "")
            print(f"WARN ({err_msg})")
        else:
            acct_count = len(file_rows)
            print(f"OK ({acct_count} account{'s' if acct_count != 1 else ''})")

        rows.extend(file_rows)
    return rows


# ---------------------------------------------------------------------------
# Excel I/O
# ---------------------------------------------------------------------------

def read_existing_excel(output_path):
    """Read the existing Excel results into a list of row dicts."""
    wb = load_workbook(output_path)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    rows = []
    for excel_row in ws.iter_rows(min_row=2, values_only=True):
        row = {}
        for col, val in zip(headers, excel_row):
            row[col] = val if val is not None else ""
        rows.append(row)
    return rows


def row_needs_retry(row):
    """Return True if a row has a non-empty Error field (i.e. the scan failed)."""
    return str(row.get("Error", "")).strip() != ""


def write_excel(rows, output_path):
    """Write results to an Excel spreadsheet.

    AccountNumber is formatted as text so leading zeros are preserved.
    """
    Path(output_path).parent.mkdir(parents=True, exist_ok=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Statements"

    # Header row
    ws.append(COLUMNS)

    # Data rows
    for row_idx, row in enumerate(rows, start=2):
        for col_idx, col in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            val = row.get(col, "")
            if col in STRING_COLUMNS:
                cell.number_format = "@"
                cell.value = str(val) if val != "" else ""
            else:
                cell.value = val

    # Auto-size columns
    for i, col_name in enumerate(COLUMNS, 1):
        max_len = len(col_name)
        for ws_row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
            for cell in ws_row:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(i)].width = min(max_len + 2, 50)

    wb.save(output_path)

    success = sum(1 for r in rows if not r["Error"])
    errors = len(rows) - success
    print(f"\nResults written to {output_path}")
    print(f"  Total rows: {len(rows)} | Success: {success} | Errors/Warnings: {errors}")


# ---------------------------------------------------------------------------
# Account type summary
# ---------------------------------------------------------------------------

def print_account_type_summary(rows):
    """Print a summary of all unique account types and their mappings."""
    type_counts = {}
    for row in rows:
        orig = row.get("OriginalAccountType", "")
        mapped = row.get("MappedAccountType", "")
        if orig:
            key = (orig, mapped)
            type_counts[key] = type_counts.get(key, 0) + 1

    if not type_counts:
        return

    print("\n--- Account Type Summary ---")
    needs_review = []
    for (orig, mapped), count in sorted(type_counts.items()):
        if mapped == "UNMAPPED":
            flag = " *** UNMAPPED ***"
        elif mapped == "":
            flag = " *** NEEDS MAPPING ***"
        else:
            flag = ""
        display_mapped = mapped if mapped else "(blank)"
        print(f"  {orig:35s} -> {display_mapped:20s} (x{count}){flag}")
        if mapped in ("UNMAPPED", ""):
            needs_review.append(orig)

    if needs_review:
        print(f"\n  WARNING: {len(needs_review)} type(s) need review:")
        for t in needs_review:
            print(f"    - \"{t}\"")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    project_root = Path(__file__).resolve().parent.parent

    parser = argparse.ArgumentParser(description="Scan investment statements with Azure Document Intelligence")
    parser.add_argument("--pdf-input", default=str(project_root / "organized" / "statements_pdf"),
                        help="Input directory for PDF statements (default: organized/statements_pdf)")
    parser.add_argument("--screenshot-input", default=str(project_root / "organized" / "statements_screenshot"),
                        help="Input directory for screenshot statements (default: organized/statements_screenshot)")
    parser.add_argument("--output", default=str(project_root / "output" / "statements_results.xlsx"),
                        help="Output Excel path (default: output/statements_results.xlsx)")
    parser.add_argument("--retry", action="store_true",
                        help="Re-scan only rows with errors or missing account numbers")
    parser.add_argument("--pdf-only", action="store_true", help="Scan only PDF statements")
    parser.add_argument("--screenshot-only", action="store_true", help="Scan only screenshot statements")
    args = parser.parse_args()

    if args.pdf_only and args.screenshot_only:
        print("Error: --pdf-only and --screenshot-only are mutually exclusive")
        sys.exit(1)

    load_dotenv(project_root / ".env")

    endpoint = os.getenv("AZURE_DI_ENDPOINT")
    key = os.getenv("AZURE_DI_KEY")

    if not endpoint or not key:
        print("Error: AZURE_DI_ENDPOINT and AZURE_DI_KEY must be set in .env")
        sys.exit(1)

    client = DocumentIntelligenceClient(endpoint=endpoint, credential=AzureKeyCredential(key))

    if args.retry:
        _run_retry(args, client)
    else:
        _run_full_scan(args, client)


def _run_full_scan(args, client):
    """Run a full scan of all statement files."""
    all_rows = []

    # PDF statements
    if not args.screenshot_only:
        pdf_dir = Path(args.pdf_input)
        if pdf_dir.is_dir():
            pdf_files = sorted(
                f for f in pdf_dir.iterdir()
                if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS
            )
            if pdf_files:
                print(f"=== Scanning {len(pdf_files)} PDF statement(s) ===\n")
                all_rows.extend(process_files(pdf_files, "PDF", client))
            else:
                print(f"No supported files found in {pdf_dir}")
        else:
            print(f"PDF input directory not found: {pdf_dir}")

    # Screenshot statements
    if not args.pdf_only:
        ss_dir = Path(args.screenshot_input)
        if ss_dir.is_dir():
            ss_files = sorted(
                f for f in ss_dir.iterdir()
                if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS
            )
            if ss_files:
                print(f"\n=== Scanning {len(ss_files)} screenshot statement(s) ===\n")
                all_rows.extend(process_files(ss_files, "Screenshot", client))
            else:
                print(f"No supported files found in {ss_dir}")
        else:
            print(f"Screenshot input directory not found: {ss_dir}")

    if all_rows:
        write_excel(all_rows, args.output)
        print_account_type_summary(all_rows)
    else:
        print("\nNo files processed.")


def _run_retry(args, client):
    """Re-scan only rows that had errors or missing data."""
    output_path = Path(args.output)
    if not output_path.is_file():
        print(f"Error: No existing output to retry from: {output_path}")
        sys.exit(1)

    existing_rows = read_existing_excel(output_path)
    retry_rows = [r for r in existing_rows if row_needs_retry(r)]

    if not retry_rows:
        print("All rows look good. Nothing to retry.")
        return

    # Group by (Filename, SourceType) to know which files to re-scan
    files_to_retry = {}
    for r in retry_rows:
        key = (r["Filename"], r["SourceType"])
        files_to_retry[key] = True

    print(f"Found {len(retry_rows)} row(s) needing retry across {len(files_to_retry)} file(s)\n")

    # Re-scan each file
    new_rows_by_filename = {}
    count = 0
    for (filename, source_type) in sorted(files_to_retry.keys()):
        count += 1
        if source_type == "PDF":
            input_dir = Path(args.pdf_input)
        else:
            input_dir = Path(args.screenshot_input)

        filepath = input_dir / filename
        if not filepath.is_file():
            print(f"[{count}/{len(files_to_retry)}] SKIP (file not found): {filename}")
            continue

        print(f"[{count}/{len(files_to_retry)}] Re-scanning: {filename} ... ", end="", flush=True)

        if source_type == "PDF":
            file_rows = parse_pdf_statement(str(filepath), client)
        else:
            file_rows = parse_screenshot_statement(str(filepath), client)

        has_error = any(r["Error"] for r in file_rows)
        if has_error:
            print(f"WARN (still has errors)")
        else:
            print(f"OK ({len(file_rows)} account{'s' if len(file_rows) != 1 else ''})")

        new_rows_by_filename[filename] = file_rows

    # Merge: replace ALL rows for re-scanned filenames with new results
    merged = []
    replaced_filenames = set()
    for row in existing_rows:
        fn = row["Filename"]
        if fn in new_rows_by_filename and fn not in replaced_filenames:
            merged.extend(new_rows_by_filename[fn])
            replaced_filenames.add(fn)
        elif fn not in new_rows_by_filename:
            merged.append(row)
        # else: already replaced, skip old row

    updated = len(replaced_filenames)
    print(f"\nReplaced rows for {updated} file(s) with new scan results")
    write_excel(merged, args.output)
    print_account_type_summary(merged)


if __name__ == "__main__":
    main()
