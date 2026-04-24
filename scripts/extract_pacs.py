"""Extract pre-authorized contribution (PAC) data from onboarding Excel files.

Reads PAC columns from both onboarding files, applies name inheritance for
multi-row clients, and outputs a unified CSV.

Usage:
  uv run scripts/extract_pacs.py
  uv run scripts/extract_pacs.py --output output/pacs_raw.csv
"""

import argparse
import csv
import sys
from pathlib import Path

from openpyxl import load_workbook

PROJECT_ROOT = Path(__file__).resolve().parent.parent
TEMP_DIR = PROJECT_ROOT / "temp"

# Auto-detect filenames by prefix
FILE1_PREFIX = "Justwealth Onboarding File for A & B"
FILE2_PREFIX = "Justwealth RESP Onboarding File"

CSV_COLUMNS = [
    "source_file",
    "row_number",
    "last_name",
    "first_name",
    "account_type",
    "financial_institution",
    "transit_number",
    "account_number",
    "amount",
    "frequency_weekly",
    "frequency_semi_monthly",
    "frequency_bi_weekly",
    "frequency_monthly",
    "day_1st",
    "day_15th",
    "day_22nd",
    "catch_up",
]


def cell_value(ws, row, col):
    """Get cell value, returning empty string for None."""
    val = ws.cell(row=row, column=col).value
    if val is None:
        return ""
    return val


def extract_file1(path):
    """Extract PAC rows from A & B Clients file.

    Header row: 4, data starts row 5.
    PAC columns: AQ(43)–AX(50).
    Name columns: C(3), D(4) — inherit from nearest non-empty row above.
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active

    rows = []
    last_name = ""
    first_name = ""

    for row_num in range(5, ws.max_row + 1):
        # Update inherited names when non-empty
        ln = cell_value(ws, row_num, 3)  # col C
        fn = cell_value(ws, row_num, 4)  # col D
        if str(ln).strip():
            last_name = str(ln).strip()
        if str(fn).strip():
            first_name = str(fn).strip()

        amount = cell_value(ws, row_num, 43)  # col AQ
        if str(amount).strip() == "":
            continue

        rows.append({
            "source_file": "AB",
            "row_number": row_num,
            "last_name": last_name,
            "first_name": first_name,
            "account_type": str(cell_value(ws, row_num, 36)).strip(),       # AJ
            "financial_institution": str(cell_value(ws, row_num, 40)).strip(),  # AN
            "transit_number": str(cell_value(ws, row_num, 41)).strip(),     # AO
            "account_number": str(cell_value(ws, row_num, 42)).strip(),     # AP
            "amount": str(amount).strip(),
            "frequency_weekly": str(cell_value(ws, row_num, 44)).strip(),        # AR
            "frequency_semi_monthly": str(cell_value(ws, row_num, 45)).strip(),  # AS
            "frequency_bi_weekly": str(cell_value(ws, row_num, 46)).strip(),     # AT
            "frequency_monthly": str(cell_value(ws, row_num, 47)).strip(),       # AU
            "day_1st": str(cell_value(ws, row_num, 48)).strip(),   # AV
            "day_15th": str(cell_value(ws, row_num, 49)).strip(),  # AW
            "day_22nd": str(cell_value(ws, row_num, 50)).strip(),  # AX
            "catch_up": "",
        })

    wb.close()
    return rows


def extract_file2(path):
    """Extract PAC rows from RESP file.

    Header row: 3, data starts row 4.
    PAC columns: AY(51)–BD(56).
    Name columns: C(3), D(4) — inherit from nearest non-empty row above.
    """
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active

    rows = []
    last_name = ""
    first_name = ""

    for row_num in range(4, ws.max_row + 1):
        # Update inherited names when non-empty
        ln = cell_value(ws, row_num, 3)  # col C
        fn = cell_value(ws, row_num, 4)  # col D
        if str(ln).strip():
            last_name = str(ln).strip()
        if str(fn).strip():
            first_name = str(fn).strip()

        amount = cell_value(ws, row_num, 51)  # col AY
        if str(amount).strip() == "":
            continue

        rows.append({
            "source_file": "RESP",
            "row_number": row_num,
            "last_name": last_name,
            "first_name": first_name,
            "account_type": str(cell_value(ws, row_num, 36)).strip(),       # AJ
            "financial_institution": str(cell_value(ws, row_num, 48)).strip(),  # AV
            "transit_number": str(cell_value(ws, row_num, 49)).strip(),     # AW
            "account_number": str(cell_value(ws, row_num, 50)).strip(),     # AX
            "amount": str(amount).strip(),
            "frequency_weekly": str(cell_value(ws, row_num, 52)).strip(),        # AZ
            "frequency_semi_monthly": str(cell_value(ws, row_num, 53)).strip(),  # BA
            "frequency_bi_weekly": str(cell_value(ws, row_num, 54)).strip(),     # BB
            "frequency_monthly": str(cell_value(ws, row_num, 55)).strip(),       # BC
            "day_1st": "",
            "day_15th": "",
            "day_22nd": "",
            "catch_up": str(cell_value(ws, row_num, 56)).strip(),  # BD
        })

    wb.close()
    return rows


def write_csv(rows, path):
    """Write unified PAC rows to CSV."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=CSV_COLUMNS)
        writer.writeheader()
        writer.writerows(rows)


def find_file(directory, prefix):
    """Find a file in directory matching the given prefix."""
    for f in sorted(directory.iterdir()):
        if f.is_file() and f.name.startswith(prefix) and f.suffix == ".xlsx":
            return f
    return None


def main():
    parser = argparse.ArgumentParser(description="Extract PAC data from onboarding Excel files")
    parser.add_argument(
        "--input1",
        type=Path,
        default=None,
        help="Path to A & B Clients onboarding file (default: auto-detect in temp/)",
    )
    parser.add_argument(
        "--input2",
        type=Path,
        default=None,
        help="Path to RESP onboarding file (default: auto-detect in temp/)",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=PROJECT_ROOT / "output" / "pacs_raw.csv",
        help="Output CSV path (default: output/pacs_raw.csv)",
    )
    args = parser.parse_args()

    # Resolve input files
    file1 = args.input1 or find_file(TEMP_DIR, FILE1_PREFIX)
    file2 = args.input2 or find_file(TEMP_DIR, FILE2_PREFIX)

    if not file1 or not file1.is_file():
        print(f"Error: A & B Clients file not found (looked for '{FILE1_PREFIX}*' in {TEMP_DIR})")
        sys.exit(1)
    if not file2 or not file2.is_file():
        print(f"Error: RESP file not found (looked for '{FILE2_PREFIX}*' in {TEMP_DIR})")
        sys.exit(1)

    print(f"File 1: {file1.name}")
    print(f"File 2: {file2.name}")
    print()

    # Extract
    rows1 = extract_file1(file1)
    print(f"  File 1 (AB): {len(rows1)} PAC rows extracted")

    rows2 = extract_file2(file2)
    print(f"  File 2 (RESP): {len(rows2)} PAC rows extracted")

    all_rows = rows1 + rows2
    print(f"  Total: {len(all_rows)} rows")

    # Write
    write_csv(all_rows, args.output)
    print(f"\nOutput written to {args.output}")


if __name__ == "__main__":
    main()
