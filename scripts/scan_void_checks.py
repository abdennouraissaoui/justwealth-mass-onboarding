"""Scan void cheques using Azure Document Intelligence (prebuilt-check.us model).

Extracts payer name, address, and MICR banking details (transit number,
institution number, account number) from void cheques and outputs to Excel.

Usage:
  uv run scripts/scan_void_checks.py              # full scan of all files
  uv run scripts/scan_void_checks.py --retry       # re-scan only files missing MICR
"""

import argparse
import os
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
    "ClientID",
    "Filename",
    "PayerName",
    "PayerAddress",
    "TransitNumber",
    "InstitutionNumber",
    "AccountNumber",
    "CheckNumber",
    "Confidence_PayerName",
    "Confidence_PayerAddress",
    "Confidence_MICR",
    "Confidence_RoutingNumber",
    "Confidence_AccountNumber",
    "Confidence_CheckNumber",
    "Error",
]

STRING_COLUMNS = {
    "ClientID",
    "TransitNumber",
    "InstitutionNumber",
    "AccountNumber",
    "CheckNumber",
}

MAX_RETRIES = 3
RETRY_DELAY = 5  # seconds


def parse_routing_number(routing_str):
    """Split routing number string like '93240-004' into (transit, institution)."""
    if not routing_str:
        return ("", "")
    parts = routing_str.split("-", 1)
    if len(parts) == 2:
        return (parts[0], parts[1])
    return (parts[0], "")


def get_field(fields, field_name):
    """Safely get a field from the document fields dict."""
    if not fields:
        return None
    return fields.get(field_name)


def get_confidence(field):
    """Get the confidence score from a field, or empty string if missing."""
    if field is None:
        return ""
    return field.confidence if field.confidence is not None else ""


def parse_check_document(filepath, client):
    """Analyze a single void cheque file and return extracted data as a dict.

    Retries up to MAX_RETRIES times on rate-limit (429) errors.
    """
    row = {col: "" for col in COLUMNS}
    row["Filename"] = Path(filepath).name

    for attempt in range(1, MAX_RETRIES + 1):
        try:
            with open(filepath, "rb") as f:
                poller = client.begin_analyze_document("prebuilt-check.us", body=f)
            result = poller.result()

            if not result.documents:
                row["Error"] = "No documents extracted"
                return row

            doc = result.documents[0]
            fields = doc.fields

            # Payer Name
            payer_name_field = get_field(fields, "PayerName")
            if payer_name_field and payer_name_field.value_string:
                row["PayerName"] = payer_name_field.value_string.replace("\n", " / ")
            row["Confidence_PayerName"] = get_confidence(payer_name_field)

            # Payer Address
            payer_addr_field = get_field(fields, "PayerAddress")
            if payer_addr_field and payer_addr_field.content:
                row["PayerAddress"] = payer_addr_field.content.replace("\n", ", ")
            row["Confidence_PayerAddress"] = get_confidence(payer_addr_field)

            # MICR
            micr_field = get_field(fields, "MICR")
            row["Confidence_MICR"] = get_confidence(micr_field)

            if micr_field and micr_field.value_object:
                micr = micr_field.value_object

                routing_field = micr.get("RoutingNumber")
                if routing_field and routing_field.value_string:
                    transit, institution = parse_routing_number(routing_field.value_string)
                    row["TransitNumber"] = transit
                    row["InstitutionNumber"] = institution
                row["Confidence_RoutingNumber"] = get_confidence(routing_field)

                account_field = micr.get("AccountNumber")
                if account_field and account_field.value_string:
                    row["AccountNumber"] = account_field.value_string
                row["Confidence_AccountNumber"] = get_confidence(account_field)

                check_num_field = micr.get("CheckNumber")
                if check_num_field and check_num_field.value_string:
                    row["CheckNumber"] = check_num_field.value_string
                row["Confidence_CheckNumber"] = get_confidence(check_num_field)

            row["Error"] = ""
            return row

        except Exception as e:
            error_str = str(e)
            if "429" in error_str and attempt < MAX_RETRIES:
                print(f"rate limited, retrying in {RETRY_DELAY}s ... ", end="", flush=True)
                time.sleep(RETRY_DELAY)
                continue
            row["Error"] = error_str
            return row

    return row


def process_files(files, client):
    """Process a list of file paths and return rows."""
    rows = []
    for i, filepath in enumerate(files, 1):
        print(f"[{i}/{len(files)}] Processing: {filepath.name} ... ", end="", flush=True)
        row = parse_check_document(str(filepath), client)
        if row["Error"]:
            print(f"WARN ({row['Error']})")
        else:
            print("OK")
        rows.append(row)
    return rows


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


def row_missing_micr(row):
    """Return True if a row has no MICR data (no transit and no account number)."""
    transit = str(row.get("TransitNumber", "")).strip()
    account = str(row.get("AccountNumber", "")).strip()
    return not transit and not account


def write_excel(rows, output_path):
    """Write results to an Excel spreadsheet.

    MICR-related columns are explicitly formatted as text so leading zeros are preserved.
    """
    wb = Workbook()
    ws = wb.active
    ws.title = "Void Checks"

    # Header row
    ws.append(COLUMNS)

    # Data rows — write cell-by-cell so we can set text format on MICR columns
    for row_idx, row in enumerate(rows, start=2):
        for col_idx, col in enumerate(COLUMNS, start=1):
            cell = ws.cell(row=row_idx, column=col_idx)
            val = row[col]
            if col in STRING_COLUMNS:
                cell.number_format = "@"
                cell.value = str(val) if val != "" else ""
            else:
                cell.value = val

    # Auto-size columns
    for i, col_name in enumerate(COLUMNS, 1):
        max_len = len(col_name)
        for row in ws.iter_rows(min_row=2, min_col=i, max_col=i):
            for cell in row:
                if cell.value:
                    max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[get_column_letter(i)].width = min(max_len + 2, 50)

    wb.save(output_path)

    success = sum(1 for r in rows if not r["Error"])
    errors = len(rows) - success
    print(f"\nResults written to {output_path}")
    print(f"  Total: {len(rows)} | Success: {success} | Errors/Warnings: {errors}")


def main():
    project_root = Path(__file__).resolve().parent.parent

    parser = argparse.ArgumentParser(description="Scan void cheques with Azure Document Intelligence")
    parser.add_argument("--input", default=str(project_root / "organized" / "void_checks"), help="Input directory (default: organized/void_checks)")
    parser.add_argument("--output", default=str(project_root / "output" / "void_checks_results.xlsx"), help="Output Excel path (default: output/void_checks_results.xlsx)")
    parser.add_argument("--retry", action="store_true", help="Re-scan only files that are missing MICR data in existing output")
    args = parser.parse_args()

    load_dotenv(project_root / ".env")

    endpoint = os.getenv("AZURE_DI_ENDPOINT")
    key = os.getenv("AZURE_DI_KEY")

    if not endpoint or not key:
        print("Error: AZURE_DI_ENDPOINT and AZURE_DI_KEY must be set in .env")
        sys.exit(1)

    if not Path(args.input).is_dir():
        print(f"Error: Input directory not found: {args.input}")
        sys.exit(1)

    client = DocumentIntelligenceClient(endpoint=endpoint, credential=AzureKeyCredential(key))

    if args.retry:
        if not Path(args.output).is_file():
            print(f"Error: No existing output to retry from: {args.output}")
            sys.exit(1)

        existing_rows = read_existing_excel(args.output)
        missing = [r for r in existing_rows if row_missing_micr(r)]

        if not missing:
            print("All rows already have MICR data. Nothing to retry.")
            return

        # Build lookup of filenames to retry
        missing_filenames = {r["Filename"] for r in missing}
        input_dir = Path(args.input)
        files_to_retry = sorted(
            f for f in input_dir.iterdir()
            if f.name in missing_filenames
        )

        print(f"Found {len(missing)} rows missing MICR, {len(files_to_retry)} files to re-scan\n")
        new_rows = process_files(files_to_retry, client)

        # Merge: replace old rows with new results (only if new result has MICR)
        new_by_filename = {r["Filename"]: r for r in new_rows}
        updated = 0
        for i, row in enumerate(existing_rows):
            filename = row["Filename"]
            if filename in new_by_filename:
                new_row = new_by_filename[filename]
                if not row_missing_micr(new_row):
                    existing_rows[i] = new_row
                    updated += 1
                elif not new_row["Error"] and row.get("Error"):
                    # New scan succeeded (no error) but still no MICR — keep new result anyway
                    existing_rows[i] = new_row

        print(f"\nUpdated {updated} rows with new MICR data")
        write_excel(existing_rows, args.output)
    else:
        all_files = sorted(
            f for f in Path(args.input).iterdir()
            if f.is_file() and f.suffix.lower() in SUPPORTED_EXTENSIONS
        )

        if not all_files:
            print(f"No supported files found in {args.input}")
            return

        print(f"Found {len(all_files)} files to process\n")
        rows = process_files(all_files, client)
        if rows:
            write_excel(rows, args.output)


if __name__ == "__main__":
    main()
