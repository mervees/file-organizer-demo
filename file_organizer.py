#!/usr/bin/env python3
"""
File Organizer
==============
Reads an Excel (.xlsx) or CSV file that maps file names to categories, then:

  1. Renames each file using a clean, consistent naming format
     (lowercase, underscores instead of spaces, no special characters)
  2. Moves it into a folder named after its category
  3. Writes a CSV report showing what was renamed, moved, skipped,
     or failed with an error

Nothing is ever deleted or overwritten. Use --dry-run to preview safely.

Quick start:
    pip install -r requirements.txt
    python file_organizer.py --mapping sample_data/file_list.xlsx \
                             --source sample_data/input_files \
                             --dest organized --dry-run

Requires Python 3.8+. Works on Windows, macOS and Linux.
"""

from __future__ import annotations

import argparse
import csv
import re
import shutil
import sys
import unicodedata
from collections import Counter
from datetime import datetime
from pathlib import Path

# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------

REQUIRED_COLUMNS = {"filename", "category"}   # must exist in the mapping file
OPTIONAL_COLUMNS = {"new_name"}               # custom target name (optional)

ST_RENAMED_MOVED = "RENAMED & MOVED"
ST_MOVED = "MOVED"            # moved, name was already clean
ST_SKIPPED = "SKIPPED"
ST_ERROR = "ERROR"
ST_UNLISTED = "UNLISTED"      # file sits in the source folder but is not in the mapping

SUMMARY_ORDER = [ST_RENAMED_MOVED, "RENAMED & COPIED", ST_MOVED, "COPIED",
                 ST_SKIPPED, ST_ERROR, ST_UNLISTED]


def fatal(message: str) -> None:
    """Print a fatal error and stop the program."""
    print(f"\nERROR: {message}", file=sys.stderr)
    sys.exit(1)


# --------------------------------------------------------------------------
# Reading the mapping file (.xlsx / .csv / .tsv)
# --------------------------------------------------------------------------

def _read_xlsx(path: Path) -> list[list[str]]:
    try:
        from openpyxl import load_workbook
    except ImportError:
        fatal("openpyxl is required to read Excel files.\n"
              "Install it with:  pip install openpyxl")
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        fatal(f"Could not open the Excel file '{path}': {exc}")
    sheet = workbook.active
    rows = [
        ["" if cell is None else str(cell).strip() for cell in row]
        for row in sheet.iter_rows(values_only=True)
    ]
    workbook.close()
    return rows


def _read_csv(path: Path) -> list[list[str]]:
    delimiter = "\t" if path.suffix.lower() == ".tsv" else ","
    try:
        # utf-8-sig transparently handles the BOM that Excel adds to CSV exports
        with open(path, newline="", encoding="utf-8-sig") as handle:
            return [[cell.strip() for cell in row]
                    for row in csv.reader(handle, delimiter=delimiter)]
    except UnicodeDecodeError:
        with open(path, newline="", encoding="latin-1") as handle:
            return [[cell.strip() for cell in row]
                    for row in csv.reader(handle, delimiter=delimiter)]
    except OSError as exc:
        fatal(f"Could not open the mapping file '{path}': {exc}")


def read_mapping(path: Path) -> list[dict]:
    """Return the mapping as a list of dicts: filename / category / new_name."""
    if not path.is_file():
        fatal(f"Mapping file not found: {path}")

    ext = path.suffix.lower()
    if ext in {".xlsx", ".xlsm"}:
        raw = _read_xlsx(path)
    elif ext in {".csv", ".tsv"}:
        raw = _read_csv(path)
    else:
        fatal(f"Unsupported mapping file type '{ext}'. "
              "Please use .xlsx, .csv or .tsv")

    raw = [row for row in raw if any(cell for cell in row)]  # drop blank rows
    if len(raw) < 2:
        fatal("The mapping file has no data rows (only a header or nothing).")

    headers = [h.lower() for h in raw[0]]
    missing = REQUIRED_COLUMNS - set(headers)
    if missing:
        fatal(f"The mapping file is missing required column(s): "
              f"{', '.join(sorted(missing))}\n"
              f"Columns found: {', '.join(headers) or '(none)'}\n"
              f"Expected headers: filename, category"
              f"{' (optional: new_name)'}")

    index = {name: pos for pos, name in enumerate(headers)}

    def cell(row: list[str], column: str) -> str:
        pos = index.get(column)
        return row[pos] if pos is not None and pos < len(row) else ""

    return [
        {
            "row": row_number,
            "filename": cell(row, "filename"),
            "category": cell(row, "category"),
            "new_name": cell(row, "new_name"),
        }
        for row_number, row in enumerate(raw[1:], start=2)
    ]


# --------------------------------------------------------------------------
# Clean naming
# --------------------------------------------------------------------------

def clean_name(filename: str) -> str:
    """
    Convert any file name to a clean, portable format.

    'Invoice 2024 - Final (1).PDF'  ->  'invoice_2024_final_1.pdf'
    """
    stem, ext = Path(filename).stem, Path(filename).suffix
    stem = stem.translate(str.maketrans("ıİ", "iI"))          # Turkish dotless i
    stem = unicodedata.normalize("NFKD", stem)                # é -> e, ü -> u ...
    stem = stem.encode("ascii", "ignore").decode("ascii")
    stem = re.sub(r"[^A-Za-z0-9]+", "_", stem).strip("_").lower()
    return (stem or "file") + ext.lower()


def clean_category(category: str) -> str:
    """Turn the category cell into a safe folder name ('' if unusable)."""
    category = category.translate(str.maketrans("ıİ", "iI"))
    category = unicodedata.normalize("NFKD", category)
    category = category.encode("ascii", "ignore").decode("ascii")
    category = re.sub(r"[^A-Za-z0-9 _-]+", "", category)
    category = re.sub(r"\s+", " ", category).strip()
    return category


def unique_path(folder: Path, name: str, reserved: set) -> Path:
    """Return folder/name, adding _1, _2 ... if that name is already taken."""
    stem, ext = Path(name).stem, Path(name).suffix
    candidate = folder / name
    counter = 1
    while candidate.exists() or str(candidate).lower() in reserved:
        candidate = folder / f"{stem}_{counter}{ext}"
        counter += 1
    return candidate


# --------------------------------------------------------------------------
# Core logic
# --------------------------------------------------------------------------

def organize(entries: list[dict], source: Path, dest: Path,
             on_conflict: str, dry_run: bool, copy_mode: bool) -> list[dict]:
    """Process every mapping row and return one result record per row."""
    results: list[dict] = []
    processed: set = set()   # filenames already handled (duplicate detection)
    reserved: set = set()    # target paths claimed during this run

    # Index the source folder once, so files can be matched ignoring
    # upper/lower case (helps when the spreadsheet says Report.PDF
    # but the file on disk is report.pdf).
    source_files = {p.name.lower(): p for p in source.iterdir() if p.is_file()}

    verb = "COPIED" if copy_mode else "MOVED"

    for entry in entries:
        original = entry["filename"]
        record = {
            "row": entry["row"],
            "original_name": original,
            "moved_to": "",
            "category": entry["category"],
            "status": "",
            "details": "",
        }

        # --- validation ---------------------------------------------------
        if not original:
            record.update(status=ST_SKIPPED, details="Empty 'filename' cell")
            results.append(record)
            continue

        if original.lower() in processed:
            record.update(status=ST_SKIPPED,
                          details="Duplicate row — this file was already "
                                  "handled by an earlier row")
            results.append(record)
            continue
        processed.add(original.lower())

        source_path = source_files.get(original.lower())
        if source_path is None:
            record.update(status=ST_SKIPPED,
                          details="File not found in the source folder")
            results.append(record)
            continue

        category = clean_category(entry["category"])
        if not category:
            record.update(status=ST_SKIPPED,
                          details="Missing or invalid 'category' cell")
            results.append(record)
            continue

        # --- decide the target name ---------------------------------------
        custom = entry["new_name"].strip()
        if custom:
            if not Path(custom).suffix:                 # keep the extension
                custom += source_path.suffix
            target_name = clean_name(custom)
        else:
            target_name = clean_name(source_path.name)

        category_dir = dest / category
        target_path = category_dir / target_name

        conflict_note = ""
        if target_path.exists() or str(target_path).lower() in reserved:
            if on_conflict == "skip":
                record.update(status=ST_SKIPPED,
                              details=f"A file named '{target_name}' already "
                                      f"exists in '{category}/'")
                results.append(record)
                continue
            target_path = unique_path(category_dir, target_name, reserved)
            conflict_note = (f"Name was taken — saved as "
                             f"'{target_path.name}' instead")
        reserved.add(str(target_path).lower())

        # --- act ------------------------------------------------------------
        try:
            if not dry_run:
                category_dir.mkdir(parents=True, exist_ok=True)
                if copy_mode:
                    shutil.copy2(source_path, target_path)
                else:
                    shutil.move(str(source_path), str(target_path))
            record["moved_to"] = str(Path(category) / target_path.name)
            renamed = target_path.name != source_path.name
            record["status"] = f"RENAMED & {verb}" if renamed else verb
            record["details"] = conflict_note or (
                "Renamed to clean format" if renamed else "Name was already clean")
        except OSError as exc:
            record.update(status=ST_ERROR, details=str(exc))

        results.append(record)

    # --- files present on disk but absent from the spreadsheet -------------
    listed = {e["filename"].lower() for e in entries if e["filename"]}
    for path in sorted(source.iterdir()):
        if path.is_file() and path.name.lower() not in listed:
            results.append({
                "row": "", "original_name": path.name, "moved_to": "",
                "category": "", "status": ST_UNLISTED,
                "details": "In the source folder but not in the mapping "
                           "file — left untouched",
            })

    return results


# --------------------------------------------------------------------------
# Report + console output
# --------------------------------------------------------------------------

def write_report(results: list[dict], report_path: Path) -> None:
    with open(report_path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["row_in_mapping", "original_name", "moved_to",
                         "category", "status", "details"])
        for r in results:
            writer.writerow([r["row"], r["original_name"], r["moved_to"],
                             r["category"], r["status"], r["details"]])


def print_results(results: list[dict]) -> None:
    for r in results:
        line = f"  [{r['status']:^15}] {r['original_name']}"
        if r["moved_to"]:
            line += f"  ->  {r['moved_to']}"
        if r["status"] in (ST_SKIPPED, ST_ERROR) or "taken" in r["details"]:
            line += f"   ({r['details']})"
        print(line)


def print_summary(results: list[dict], report_path: Path, dry_run: bool) -> None:
    counts = Counter(r["status"] for r in results)
    print("\n" + "-" * 46)
    print(" Summary" + ("  (DRY RUN — nothing was changed)" if dry_run else ""))
    print("-" * 46)
    for status in SUMMARY_ORDER:
        if counts.get(status):
            print(f"   {status:<16}: {counts[status]}")
    for status, n in counts.items():           # any non-standard statuses
        if status not in SUMMARY_ORDER:
            print(f"   {status:<16}: {n}")
    print("-" * 46)
    print(f" Report saved to: {report_path}\n")


# --------------------------------------------------------------------------
# Entry point
# --------------------------------------------------------------------------

def main() -> int:
    parser = argparse.ArgumentParser(
        prog="file_organizer.py",
        description="Rename files and sort them into category folders "
                    "based on an Excel/CSV mapping file.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "examples:\n"
            "  python file_organizer.py --mapping file_list.xlsx "
            "--source ./inbox --dest ./organized --dry-run\n"
            "  python file_organizer.py --mapping file_list.csv "
            "--source ./inbox --dest ./organized\n"
        ),
    )
    parser.add_argument("--mapping", required=True,
                        help="Excel (.xlsx) or CSV file with columns: "
                             "filename, category [, new_name]")
    parser.add_argument("--source", required=True,
                        help="Folder that currently contains the files")
    parser.add_argument("--dest", required=True,
                        help="Folder where the category sub-folders will be created")
    parser.add_argument("--dry-run", action="store_true",
                        help="Preview every action without touching any files")
    parser.add_argument("--copy", action="store_true",
                        help="Copy instead of move (originals stay in place)")
    parser.add_argument("--on-conflict", choices=["suffix", "skip"],
                        default="suffix",
                        help="If the target name already exists: add _1, _2 ... "
                             "(suffix, default) or skip the file (skip)")
    parser.add_argument("--report", default=None,
                        help="Where to save the CSV report "
                             "(default: report_<timestamp>.csv in the current folder)")
    args = parser.parse_args()

    source = Path(args.source)
    if not source.is_dir():
        fatal(f"Source folder not found: {source}")
    dest = Path(args.dest)

    entries = read_mapping(Path(args.mapping))

    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    default_name = f"{'dryrun_report' if args.dry_run else 'report'}_{stamp}.csv"
    report_path = Path(args.report) if args.report else Path(default_name)

    print("=" * 46)
    print(" File Organizer")
    print("=" * 46)
    print(f" Mapping : {args.mapping}   ({len(entries)} data rows)")
    print(f" Source  : {source}")
    print(f" Dest    : {dest}")
    mode = "DRY RUN (preview only)" if args.dry_run else (
        "COPY" if args.copy else "MOVE")
    print(f" Mode    : {mode}\n")

    results = organize(entries, source, dest,
                       on_conflict=args.on_conflict,
                       dry_run=args.dry_run,
                       copy_mode=args.copy)

    print_results(results)

    try:
        write_report(results, report_path)
    except OSError as exc:
        fatal(f"Could not write the report file: {exc}")

    print_summary(results, report_path, args.dry_run)
    return 1 if any(r["status"] == ST_ERROR for r in results) else 0


if __name__ == "__main__":
    sys.exit(main())
