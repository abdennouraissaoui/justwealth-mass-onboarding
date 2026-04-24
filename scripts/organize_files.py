"""
Organize mass onboarding documents from a flat folder into categorized subfolders.

Categories:
  - void_checks        : void cheques, PAD forms, banking info
  - statements_pdf     : investment statements in PDF format
  - statements_screenshot : screenshot images of account statements
  - drivers_license    : driver's licenses, IDs, passports
  - other              : anything that doesn't match above

Usage:
  python organize_files.py                    # copy files (default)
  python organize_files.py --move             # move files instead of copying
  python organize_files.py --dry-run          # preview without copying/moving
  python organize_files.py --source <path>    # custom source folder
"""

import argparse
import re
import shutil
import sys
from pathlib import Path

# ── Classification patterns (checked in order, first match wins) ─────────────

VOID_CHECK_PATTERNS = [
    r"void\s*che(?:ck|que)",   # "void check", "void cheque", "Void Chq" partial
    r"void\s*chq",
    r"PAD\s*form",
    r"checking",               # "checking account", "Prospera checking"
    r"EFT\s*doc",
    r"bank\s*info",
]

STATEMENT_SCREENSHOT_PATTERNS = [
    r"screenshot",
]

STATEMENT_PDF_PATTERNS = [
    r"stmt",
]

DRIVERS_LICENSE_PATTERNS = [
    r"\bDL\b",                 # "DL" as a standalone word
    r"Drivers?\s*Licen[sc]e",  # "Drivers License", "Driver's Licence"
    r"passport",
    r"\bID\b",                 # "ID" as a standalone word (e.g. "Dave ID")
]

# ── Classifier ───────────────────────────────────────────────────────────────

def classify(filename: str) -> str:
    """Return the category string for a given filename."""
    name = filename  # keep original case for patterns that need it

    for pattern in VOID_CHECK_PATTERNS:
        if re.search(pattern, name, re.IGNORECASE):
            return "void_checks"

    for pattern in STATEMENT_SCREENSHOT_PATTERNS:
        if re.search(pattern, name, re.IGNORECASE):
            return "statements_screenshot"

    for pattern in STATEMENT_PDF_PATTERNS:
        if re.search(pattern, name, re.IGNORECASE):
            return "statements_pdf"

    for pattern in DRIVERS_LICENSE_PATTERNS:
        if re.search(pattern, name):
            # Case-sensitive for DL and ID to avoid false positives
            return "drivers_license"

    # Fallback: check DL/ID case-insensitive as last resort
    for pattern in DRIVERS_LICENSE_PATTERNS:
        if re.search(pattern, name, re.IGNORECASE):
            return "drivers_license"

    return "other"


# ── Main ─────────────────────────────────────────────────────────────────────

CATEGORIES = [
    "void_checks",
    "statements_pdf",
    "statements_screenshot",
    "drivers_license",
    "other",
]


def organize(source_dir: Path, output_dir: Path, move: bool, dry_run: bool):
    if not source_dir.is_dir():
        print(f"Error: source directory not found: {source_dir}")
        sys.exit(1)

    # Collect all files (non-recursive — everything is flat)
    files = sorted(f for f in source_dir.iterdir() if f.is_file())

    if not files:
        print("No files found in source directory.")
        return

    # Create output subdirectories
    if not dry_run:
        for cat in CATEGORIES:
            (output_dir / cat).mkdir(parents=True, exist_ok=True)

    # Classify and organize
    counts = {cat: 0 for cat in CATEGORIES}
    action = "MOVE" if move else "COPY"

    print(f"{'[DRY RUN] ' if dry_run else ''}Organizing {len(files)} files from:")
    print(f"  {source_dir}")
    print(f"  -> {output_dir}")
    print(f"  Action: {action}")
    print()

    for f in files:
        category = classify(f.name)
        dest = output_dir / category / f.name
        counts[category] += 1

        print(f"  [{category:<24}] {f.name}")

        if not dry_run:
            if move:
                shutil.move(str(f), str(dest))
            else:
                shutil.copy2(str(f), str(dest))

    # Summary
    print()
    print("-- Summary --")
    for cat in CATEGORIES:
        print(f"  {cat:<24} {counts[cat]:>4} files")
    print(f"  {'TOTAL':<24} {sum(counts.values()):>4} files")


def main():
    parser = argparse.ArgumentParser(description="Organize mass onboarding documents")
    parser.add_argument(
        "--source",
        type=Path,
        default=Path(__file__).resolve().parent.parent / "Mass Onboarding Documents",
        help="Source folder containing raw documents",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path(__file__).resolve().parent.parent / "organized",
        help="Output folder for organized documents (default: ./organized/)",
    )
    parser.add_argument(
        "--move",
        action="store_true",
        help="Move files instead of copying (default: copy)",
    )
    parser.add_argument(
        "--dry-run",
        action="store_true",
        help="Preview classification without copying or moving",
    )
    args = parser.parse_args()

    organize(args.source, args.output, args.move, args.dry_run)


if __name__ == "__main__":
    main()
