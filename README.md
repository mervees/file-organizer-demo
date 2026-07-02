# File Organizer — Python File & Excel Automation Tool

A small, practical command-line utility that organizes messy folders using a spreadsheet as the single source of truth.

**What it does**

1. Reads an Excel (`.xlsx`) or CSV file that lists file names and their categories
2. Renames each file into a clean, consistent format — `Invoice 2024 - Final (1).PDF` becomes `invoice_2024_final_1.pdf`
3. Moves every file into a folder named after its category
4. Writes a CSV report showing exactly which files were **renamed**, **moved**, **skipped**, or hit an **error**

The tool never deletes or overwrites anything, and a `--dry-run` mode lets you preview every action before touching a single file.

---

## 1. Requirements

- Python 3.8 or newer (Windows, macOS or Linux)
- One small library for reading Excel files:

```
pip install -r requirements.txt
```

(If your mapping file is a CSV, no libraries are needed at all.)

## 2. Prepare your spreadsheet

The first row must be a header row. Column order doesn't matter and extra columns are ignored.

| Column     | Required | Description                                                                 |
|------------|----------|-----------------------------------------------------------------------------|
| `filename` | yes      | The file's current name, including extension (e.g. `Report (copy).PDF`)     |
| `category` | yes      | Target folder name (e.g. `Invoices`). Created automatically if missing      |
| `new_name` | no       | Optional custom name. If empty, the tool auto-generates a clean name        |

A ready-made example is included in `sample_data/file_list.xlsx` (and the same data as `file_list.csv`).

## 3. Run it

Always preview first:

```
python file_organizer.py --mapping sample_data/file_list.xlsx --source sample_data/input_files --dest organized --dry-run
```

Happy with the preview? Run it for real:

```
python file_organizer.py --mapping sample_data/file_list.xlsx --source sample_data/input_files --dest organized
```

### All options

| Option          | Meaning                                                                          |
|-----------------|----------------------------------------------------------------------------------|
| `--mapping`     | Path to the `.xlsx` / `.csv` / `.tsv` mapping file                                |
| `--source`      | Folder that currently holds the files                                             |
| `--dest`        | Folder where category sub-folders are created                                    |
| `--dry-run`     | Preview only — nothing is renamed or moved                                       |
| `--copy`        | Copy instead of move (originals stay where they are)                             |
| `--on-conflict` | `suffix` (default): save as `name_1.pdf` if the name is taken · `skip`: leave it |
| `--report`      | Custom path for the CSV report (default: `report_<timestamp>.csv`)               |

## 4. Reading the report

After every run a CSV report is saved (openable in Excel). Each mapping row gets a status:

| Status            | Meaning                                                              |
|-------------------|----------------------------------------------------------------------|
| `RENAMED & MOVED` | File was renamed to the clean format and moved into its category     |
| `MOVED`           | File name was already clean, so it was only moved                    |
| `SKIPPED`         | Nothing done — the `details` column tells you why (file not found, empty category, duplicate row, name conflict with `--on-conflict skip`) |
| `ERROR`           | Something went wrong (e.g. permission denied) — see `details`        |
| `UNLISTED`        | File exists in the source folder but isn't in the spreadsheet — left untouched |

An example report from a real run is included as `example_report.csv`.

## 5. Example output

```
==============================================
 File Organizer
==============================================
 Mapping : sample_data/file_list.xlsx   (13 data rows)
 Source  : sample_data/input_files
 Dest    : organized
 Mode    : MOVE

  [RENAMED & MOVED] Invoice 2024 - Final (1).PDF  ->  Invoices/invoice_2024_final_1.pdf
  [RENAMED & MOVED] old contract DRAFT.docx  ->  Documents/contract_acme_2026.docx
  [    SKIPPED    ] missing_file.pdf   (File not found in the source folder)
  ...

----------------------------------------------
 Summary
----------------------------------------------
   RENAMED & MOVED : 9
   MOVED           : 1
   SKIPPED         : 3
   UNLISTED        : 1
----------------------------------------------
 Report saved to: report_20260702_144500.csv
```

## 6. Notes & safety

- **Nothing is ever overwritten or deleted.** Name conflicts get a `_1`, `_2`, ... suffix by default.
- Only files directly inside the source folder are processed (sub-folders are ignored).
- File names in the spreadsheet are matched ignoring upper/lower case, so `Report.PDF` matches `report.pdf` on disk.
- The files in `sample_data/input_files/` are small placeholders — their names are what matters for the demo.
- The report CSV is UTF-8 with BOM, so it opens correctly in Excel with accented characters.
