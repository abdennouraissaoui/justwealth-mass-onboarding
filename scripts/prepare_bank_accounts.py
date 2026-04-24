"""Bridge script: void check results → bank_accounts CSV for SQL import.

Reads the reviewed void_checks_results.xlsx (with team-filled ClientID column),
encrypts banking fields using AES (C#-compatible via bank_encryption), looks up
bank names from the mapper, and outputs a CSV matching the bank_accounts DB table.

Usage:
  uv run scripts/prepare_bank_accounts.py
  uv run scripts/prepare_bank_accounts.py --dry-run
  uv run scripts/prepare_bank_accounts.py --input output/void_checks_results.xlsx
"""

import argparse
import csv
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

# Add scripts dir so we can import bank_encryption
sys.path.insert(0, str(Path(__file__).resolve().parent))
import bank_encryption

OUTPUT_COLUMNS = [
    "client_id",
    "financial_institution",
    "encrypted_transit_number",
    "encrypted_account_number",
    "account_number",
    "transit_number",
    "aliasname",
    "full_name",
    "delivery_method",
    "is_approved",
    "created_at",
    "created_by",
]


def load_bank_code_mapper(path):
    """Read the bank code mapper Excel into a {institution_number: bank_name} dict."""
    wb = load_workbook(path)
    ws = wb.active
    mapper = {}
    for row in ws.iter_rows(min_row=2, values_only=True):
        inst_num = str(row[0]).strip() if row[0] else ""
        bank_name = str(row[1]).strip() if row[1] else ""
        if inst_num:
            mapper[inst_num] = bank_name
    return mapper


def trim_transit(value):
    """Return the last 2 digits of the transit number."""
    s = str(value).strip()
    return s[-2:] if len(s) >= 2 else s


def trim_account(value):
    """Strip dashes and return the last 4 digits of the account number."""
    s = str(value).replace("-", "").strip()
    return s[-4:] if len(s) >= 4 else s


def build_aliasname(inst_num, mapper):
    """Build aliasname like '010 - Canadian Imperial Bank of Commerce'."""
    bank_name = mapper.get(inst_num, "")
    if bank_name:
        return f"{inst_num} - {bank_name}"
    return inst_num


def should_skip(row):
    """Check if a row should be skipped. Returns (skip: bool, reason: str)."""
    transit = str(row.get("TransitNumber", "")).strip()
    account = str(row.get("AccountNumber", "")).strip()
    if not transit and not account:
        return True, "empty TransitNumber and AccountNumber"

    return False, ""


def map_row(row, mapper, created_at):
    """Transform one Excel row into a bank_accounts output row."""
    client_id = str(row.get("ClientID", "")).strip()
    inst_num = str(row.get("InstitutionNumber", "")).strip()
    transit = str(row.get("TransitNumber", "")).strip()
    account = str(row.get("AccountNumber", "")).strip()
    payer_name = str(row.get("PayerName", "")).strip()

    return {
        "client_id": client_id,
        "financial_institution": inst_num,
        "encrypted_transit_number": bank_encryption.data_encrypt(transit) if transit else "",
        "encrypted_account_number": bank_encryption.data_encrypt(account) if account else "",
        "account_number": trim_account(account) if account else "",
        "transit_number": trim_transit(transit) if transit else "",
        "aliasname": build_aliasname(inst_num, mapper),
        "full_name": payer_name if payer_name else "",
        "delivery_method": "336",
        "is_approved": "0",
        "created_at": created_at,
        "created_by": client_id,
    }


def read_excel(path):
    """Read an Excel file into a list of row dicts."""
    wb = load_workbook(path)
    ws = wb.active
    headers = [cell.value for cell in ws[1]]
    rows = []
    for row in ws.iter_rows(min_row=2, values_only=True):
        rows.append({h: (v if v is not None else "") for h, v in zip(headers, row)})
    return rows


def write_csv(rows, path):
    """Write output rows to CSV."""
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=OUTPUT_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)


def main():
    project_root = Path(__file__).resolve().parent.parent

    parser = argparse.ArgumentParser(
        description="Bridge: void check Excel → bank_accounts CSV for SQL import"
    )
    parser.add_argument(
        "--input",
        default=str(project_root / "output" / "void_checks_results.xlsx"),
        help="Input Excel with ClientID column (default: output/void_checks_results.xlsx)",
    )
    parser.add_argument(
        "--mapper",
        default=str(project_root / "scripts" / "bank_code_mapper.xlsx"),
        help="Bank code mapper Excel (default: scripts/bank_code_mapper.xlsx)",
    )
    parser.add_argument(
        "--output",
        default=str(project_root / "output" / "bank_accounts.csv"),
        help="Output CSV (default: output/bank_accounts.csv)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Print mapped rows and skip summary without writing output",
    )
    args = parser.parse_args()

    # Validate encryption key
    if not bank_encryption._ENCRYPT_KEY:
        print("Error: ENCRYPTION_KEY not set in .env", file=sys.stderr)
        sys.exit(1)

    # Validate input file
    if not Path(args.input).is_file():
        print(f"Error: Input file not found: {args.input}", file=sys.stderr)
        sys.exit(1)

    # Validate mapper file
    if not Path(args.mapper).is_file():
        print(f"Error: Mapper file not found: {args.mapper}", file=sys.stderr)
        sys.exit(1)

    # Load data
    print(f"Reading {args.input}")
    rows = read_excel(args.input)
    print(f"  {len(rows)} rows loaded")

    print(f"Loading bank code mapper from {args.mapper}")
    mapper = load_bank_code_mapper(args.mapper)
    print(f"  {len(mapper)} institution codes loaded")

    # Process rows
    created_at = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    output_rows = []
    skipped = []

    for i, row in enumerate(rows, 1):
        skip, reason = should_skip(row)
        if skip:
            skipped.append((i, row.get("Filename", ""), reason))
            continue
        output_rows.append(map_row(row, mapper, created_at))

    # Summary
    print(f"\nProcessed: {len(output_rows)} rows mapped, {len(skipped)} skipped")

    if skipped:
        print(f"\nSkipped rows:")
        for row_num, filename, reason in skipped:
            print(f"  Row {row_num}: {filename or '(no filename)'} — {reason}")

    if args.dry_run:
        print(f"\n--- Dry Run: {len(output_rows)} rows would be written ---")
        for row in output_rows:
            print(f"  client_id={row['client_id']}, "
                  f"institution={row['financial_institution']}, "
                  f"alias={row['aliasname']}, "
                  f"transit_last2={row['transit_number']}, "
                  f"account_last4={row['account_number']}")
        return

    if not output_rows:
        print("\nNo rows to write. Ensure ClientID is filled in the input file.")
        return

    write_csv(output_rows, args.output)
    print(f"\nWritten to {args.output}")


if __name__ == "__main__":
    main()
