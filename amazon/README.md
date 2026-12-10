# so_builder: quantities per style / colour / size / delivery date from an Amazon Order Commit file

Reads an Amazon **Order Commit** workbook and the **ASIN master data**, and writes JSON with one line
per delivery date + style + colour + size, plus a PASS / CHECK FAILED check that every unit is in the orders.

| Field           | Comes from                                                                  |
|-----------------|-----------------------------------------------------------------------------|
| `style`         | master data `Model number`, looked up by the commit row's `C-ASIN`          |
| `colour`        | master data `Color Name`                                                    |
| `size`          | master data `Size`, as text (`31`, `32W x 30L`, `X-Large`)                  |
| `delivery_date` | commit file `Ex-Factory Date`, date only (`2027-01-27`)                     |
| `quantity`      | commit file `Requested Quantity`, added up over rows with the same style / colour / size / delivery date |

This is the backend only; an API can call `build_sales_orders()` (see below).

## Setup

```
python -m venv ../.venv                                          # once, if the shared venv is missing
../.venv/Scripts/python -m pip install -r requirements-dev.txt   # pinned versions
../.venv/Scripts/python -m pip install -e .                      # installs so_builder + the so-builder command
```

Python 3.11+. Dependency: `python-calamine` (fast Excel reader); `pytest` and `openpyxl` for tests.
The commands work in PowerShell and Git Bash.

## Run

From this folder:

```
../.venv/Scripts/so-builder data/input/EPJ56-Nov_25_2026_1_2_1.xlsx
```

This reads the master data in `data/masters/`, writes `output/EPJ56-Nov_25_2026_1_2_1_orders.json`
(about 5 seconds for this 15 MB file) and prints:

```
File    : EPJ56-Nov_25_2026_1_2_1.xlsx  (sheet 'Vendor Central Excel Output', 75,656 rows, 65,422 with quantity 0)
Master  : Amazon ASIN Master Data 12-10.xlsx  (11,675 C-ASINs)
Orders  : 10,234 lines  849,163 units  55 styles  21 delivery dates
Check   : commit file 849,163 units = orders 849,163 units  PASS
Status  : PASS - 10,234 order lines, 849,163 units, 55 styles, 21 delivery dates (2027-01-27 to 2027-10-12). All checks passed.
Output  : D:\Projects\SO-input-epicom-from-excel\amazon\output\EPJ56-Nov_25_2026_1_2_1_orders.json
```

Errors and warnings, if any, are listed under `Status` (the first 20 of each; all of them are in the JSON).

| Option | Meaning |
|---|---|
| `-o FILE.json` | output file (default `output/<file name>_orders.json`) |
| `--master PATH` | master file or folder to use instead of `data/masters` (can be given more than once) |
| `--stdout` | print the JSON instead of writing a file (summary goes to stderr) |
| `--compact` | JSON without indentation |
| `--fail-on-check` | exit code 2 when the status is `CHECK FAILED` |
| `-q` | no summary |
| `--debug` | show the Python traceback of an error |

Exit codes: `0` = done; `1` = a file cannot be used or the command is wrong (the message says why); `2` = written but
`CHECK FAILED` (only with `--fail-on-check`).

## How the files are read

**Commit file**
- **Sheet**: `Vendor Central Excel Output`. `Vendor Central Feedback` (Amazon's reply template, same
  headers) is never read. If there is no `Vendor Central Excel Output` sheet, the visible sheet with
  the columns below and the most rows is read, with a `COMMIT_SHEET` warning.
- **Header row**: found by its text in the first 30 rows (row 2 in Amazon's file; row 1 has group
  titles). Case, spaces and punctuation are ignored, so column order and `Ex-Factory Date ` with a
  trailing space do not matter. Needed: `C-ASIN`, `Requested Quantity`, `Ex-Factory Date`; a missing
  one stops the run. Used when there: `Model number` (named in `C_ASIN_NOT_FOUND`) and
  `Commitment_ID` (for `DUPLICATE_COMMITMENT`).
- C-ASINs are trimmed and upper-cased. Rows with no C-ASIN and no quantity are skipped.
- **Total rows** are skipped and not counted (`TOTAL_ROW_SKIPPED`): a C-ASIN with the word `Total` or
  `Sum` (`Grand Total`, `AEMN00001M25 Total`), or an empty C-ASIN with such a word in any cell. A sum
  row without such a word is reported as `MISSING_C_ASIN`.
- **Quantity**: a whole number, 0 or more. Text numbers are read (`1,152`); empty = 0.
- **Rows with quantity 0** are skipped without checking their C-ASIN or date.
- **Date**: an Excel date (the time is dropped), a date serial number, or year-first text
  (`2027-01-27`, `2027/01/27`). Text like `02/03/2027` is refused (`INVALID_DELIVERY_DATE`) rather
  than guessed as day/month or month/day.
- Rows with the same delivery date, style, colour and size are added up into one line. Lines are
  sorted by delivery date, style, colour, then size (`X-Small`, `Small`, `Medium` ... `XX-Large`;
  `30W x 30L` before `30W x 32L`; `6 Slim`, `6`, `6 Plus`; `2T` after the `Months` sizes).

**Master data**
- Every Excel file directly in `data/masters/` is read (not subfolders), or the files / folders given
  with `--master`.
- In each file, every visible sheet with `C-ASIN`, `Model number`, `Color Name` and `Size` columns is
  used: here `ASIN Data`. `Sheet1` (a pivot summary) has no such columns and is skipped. Hidden sheets
  are ignored. A file with no such sheet gives `MASTER_FILE_NOT_USED`; if no file can be used, the run stops.
- Values are used as they are (`30.0` -> `30`). The commit file's own Model number / Color Name / Size
  are not compared.
- A C-ASIN in several files: the newest file (latest Date modified) wins. Within a file, the last row
  wins. Other values are reported as `MASTER_CONFLICT` (only for C-ASINs in the orders).
- A master row with an empty Model number, Color Name or Size, or a value Excel turned into a date
  (e.g. size `6-7`), is not used. If a C-ASIN has only such rows, its order rows get `MASTER_INCOMPLETE`.

**To update the master, replace the file in `data/masters/`.** If old and new files are both there, the
newest wins for C-ASINs in both, and C-ASINs that are only in the old file still come from it.

If Amazon renames a column, add the new header in lower case without spaces or punctuation
(`Qty Requested` -> `"qtyrequested"`) to `COMMIT_FIELDS` in `src/so_builder/builder.py`
(master columns: `MASTER_FIELDS` in `src/so_builder/master.py`).

## Output JSON

Start of the file:

```json
{
  "status": "PASS",
  "message": "10,234 order lines, 849,163 units, 55 styles, 21 delivery dates (2027-01-27 to 2027-10-12). All checks passed.",
  "file": "EPJ56-Nov_25_2026_1_2_1.xlsx",
  "orders": [
    {
      "style": "AE1916102_S",
      "colour": "Khaki",
      "size": "31",
      "delivery_date": "2027-01-27",
      "quantity": 804
    },
    ...
```

Top-level keys:

```
status              "PASS" | "CHECK FAILED"   (first key, so a failure is seen at once)
message             one sentence
file                the commit file name
orders[]            {style, colour, size, delivery_date, quantity}   <- the table
totals              lines, quantity, styles, delivery_dates
validation          status (PASS | FAIL), check, expected, found, sheet, header_row, commit_rows,
                    rows_used, zero_quantity_rows, rows_with_errors, total_rows_skipped
errors[]            rows that are not in the orders (status is CHECK FAILED when there is one)
warnings[]          things to look at that do not change the numbers
master              c_asins, files[] {file, sheets, rows, c_asins, modified}
schema_version, tool, generated_at
```

**The check**: `expected` = sum of `Requested Quantity` over the rows counted (total rows and unreadable
quantities are not in it), `found` = sum of `orders`. `PASS` needs no error and `found` = `expected`.
Every counted row is used, has quantity 0, or is in an error:
`commit_rows = rows_used + zero_quantity_rows + rows_with_errors` (75,656 = 10,234 + 65,422 + 0 above).
When there is an error, the order lines of the other rows are still output.

Each error and warning is `{code, c_asin, rows[], quantity, message}`; `rows` are Excel row numbers of
the commit sheet.

### Error codes (`errors[]`)

| Code | Meaning |
|---|---|
| `C_ASIN_NOT_FOUND` | C-ASIN not in the master: one error per C-ASIN with all its rows and units (and the commit file's Model number, if any) |
| `MASTER_INCOMPLETE` | C-ASIN in the master only on rows with an empty or date-like Model number / Color Name / Size; the message names the file, sheet and row |
| `MISSING_C_ASIN` | a quantity but no C-ASIN |
| `INVALID_QUANTITY` | `Requested Quantity` is not a whole number of 0 or more (`12.5`, `-3`, `abc`) |
| `MISSING_DELIVERY_DATE` | no `Ex-Factory Date` |
| `INVALID_DELIVERY_DATE` | `Ex-Factory Date` is not a date, or is text that is not year-first |
| `NO_DATA_ROWS` | the sheet has a header row but no order rows |

### Warning codes (`warnings[]`)

| Code | Meaning |
|---|---|
| `MASTER_FILE_NOT_USED` | a master file has no visible sheet with the four master columns |
| `COMMIT_SHEET` | no `Vendor Central Excel Output` sheet; names the sheet that was read |
| `MASTER_CONFLICT` | an ordered C-ASIN has other values on another master row or in another file; the message shows what was used and the others |
| `DUPLICATE_COMMITMENT` | a `Commitment_ID` is on more than one row in the orders; all of them are counted, check they are not a copy |
| `TOTAL_ROW_SKIPPED` | the total rows that were skipped |

## Python use (for the API later)

```python
from so_builder import load_master, build_sales_orders, to_json

master = load_master()   # data/masters (or a file, folder or list of them); load once, reuse for every file
report = build_sales_orders(uploaded_bytes, master=master, name="upload.xlsx")   # or a file path
json_text = to_json(report)
```

`so_builder.InputFileError` and `MasterDataError` (both `SOBuilderError`) are raised only when a file
cannot be used at all; every other problem is in `report["errors"]`.

## Folders

```
data/input/      Order Commit files (any location works)
data/masters/    the ASIN master data (every Excel file directly in it is read)
output/          JSON results
```

## Tests

```
../.venv/Scripts/python -m pytest -q
```
