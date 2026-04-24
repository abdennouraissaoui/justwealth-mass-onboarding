"""Generate MySQL INSERT statements from a CSV file.

The CSV filename (without extension) is used as the table name.
Column headers become column names. Each row becomes an INSERT statement.

Usage:
  uv run scripts/generate_sql.py data/void_checks.csv
  uv run scripts/generate_sql.py data/void_checks.csv -o output/void_checks.sql
  uv run scripts/generate_sql.py data/void_checks.csv --batch
"""

import argparse
import csv
import sys
from pathlib import Path


def escape_value(value):
    """Escape a string value for MySQL. Returns NULL for empty strings."""
    if value is None or value == "":
        return "NULL"
    escaped = value.replace("\\", "\\\\").replace("'", "\\'")
    return f"'{escaped}'"


def generate_inserts(csv_path, batch=False):
    """Read a CSV and yield MySQL INSERT statements.

    If batch=True, yields a single multi-row INSERT instead of one per row.
    """
    table = Path(csv_path).stem

    with open(csv_path, newline="", encoding="utf-8") as f:
        reader = csv.DictReader(f)
        columns = reader.fieldnames

        if not columns:
            print(f"Error: No columns found in {csv_path}", file=sys.stderr)
            sys.exit(1)

        cols_str = ", ".join(f"`{c}`" for c in columns)

        if batch:
            values_list = []
            for row in reader:
                vals = ", ".join(escape_value(row[c]) for c in columns)
                values_list.append(f"  ({vals})")
            if values_list:
                yield f"INSERT INTO `{table}` ({cols_str})\nVALUES\n" + ",\n".join(values_list) + ";"
        else:
            for row in reader:
                vals = ", ".join(escape_value(row[c]) for c in columns)
                yield f"INSERT INTO `{table}` ({cols_str}) VALUES ({vals});"


def main():
    # ex: uv run scripts/generate_sql.py output/banktransactionaddfund.csv
    parser = argparse.ArgumentParser(description="Generate MySQL INSERT statements from a CSV file")
    parser.add_argument("csv", help="Path to the input CSV file (filename = table name)")
    parser.add_argument("-o", "--output", help="Output .sql file (default: print to stdout)")
    parser.add_argument("--batch", action="store_true", help="Generate a single multi-row INSERT instead of one per row")
    args = parser.parse_args()

    if not Path(args.csv).is_file():
        print(f"Error: File not found: {args.csv}", file=sys.stderr)
        sys.exit(1)

    statements = list(generate_inserts(args.csv, batch=args.batch))

    if not statements:
        print("No data rows found in CSV.", file=sys.stderr)
        sys.exit(1)

    output_text = "START TRANSACTION;\n\n" + "\n".join(statements) + "\n\nCOMMIT;\n"

    if args.output:
        Path(args.output).parent.mkdir(parents=True, exist_ok=True)
        Path(args.output).write_text(output_text, encoding="utf-8")
        row_count = sum(line.count("(") for line in statements) if args.batch else len(statements)
        print(f"Wrote {row_count} row(s) to {args.output}")
    else:
        print(output_text, end="")


if __name__ == "__main__":
    main()
