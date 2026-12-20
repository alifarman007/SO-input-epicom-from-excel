# dockers_so: order lines from a Dockers order file

Dockers styles are ordered by several accounts. Only **Liverpool** can be read now; IAC, RETRO,
ORBICO, KARMA, BR and MODALUX are coming (they are listed, but they give an error).

The Liverpool file is the "Order Commit" workbook (`Liverpool Size Breakdown Qty rework for CIMS
Update.xlsx`, sheet **EPIC**). One JSON line is written per row of the sheet (PO + style + colour + size):

| Field           | Comes from (header in the file)                                         |
|-----------------|--------------------------------------------------------------------------|
| `po`            | `PO` (null when the file has no PO column or the cell is empty)         |
| `style`         | `Style`                                                                  |
| `upc`           | `UPC` (null when the cell is empty)                                      |
| `colour`        | `Color`                                                                  |
| `size`          | `SIZE`, as text (`3030` = waist 30, inseam 30); not `Size 1`             |
| `delivery_date` | `Dalivery Date` (the file's own spelling; `Delivery Date` also works)    |
| `quantity`      | `Final QTY` (not `Booking Qty`, which is Final QTY + 3 % + 5)            |

```json
{"po": "EPICH1270001", "style": "0032D", "upc": "198627125845", "colour": "193923 NAVY BLAZER", "size": "3030", "delivery_date": "2026-09-30", "quantity": 2}
```

Texts are trimmed and have single spaces; whole numbers have no `.0` (`59409.0` is `"59409"`).
Lines are in file order.

## Setup

```powershell
..\.venv\Scripts\python -m pip install -r requirements-dev.txt
..\.venv\Scripts\python -m pip install -e .          # installs dockers_so + the dockers-so command
```

Python 3.11+. Dependency: `python-calamine`; `pytest` and `openpyxl` for the tests.

## Run

```powershell
..\.venv\Scripts\dockers-so "liverpool\Liverpool Size Breakdown Qty rework for CIMS Update.xlsx"
```

| Option               | Meaning                                                              |
|----------------------|----------------------------------------------------------------------|
| `--account NAME`     | the Dockers account (default `liverpool`; a coming account is an error) |
| `-o FILE`            | JSON file to write (default `output/<file name>_orders.json`)        |
| `--stdout`           | print the JSON instead of writing a file                             |
| `--compact`          | JSON without indentation                                             |
| `--fail-on-check`    | exit code 2 when the status is `CHECK FAILED`                        |
| `-q`, `--debug`, `--version` | no summary; show a traceback; show the version              |

Exit codes: 0 done, 1 error (`ERROR: ...` on stderr: the file cannot be read, the account cannot be
used, the JSON cannot be written), 2 `CHECK FAILED` with `--fail-on-check`. The account is an id or a
name (`liverpool`, `Liverpool`); case and spaces are ignored.

## The JSON

Keys in this order: `status` (`PASS` or `CHECK FAILED`), `message`, `file`, `account`, `account_name`,
`orders`, `totals`, `validation`, `errors`, `warnings`, `source`, `schema_version`, `tool`,
`generated_at`.

- `totals`: `lines`, `quantity`, `styles`, `pos`, `delivery_dates`, `undated_quantity`.
- `validation`: `file_quantity` (the quantity column of the file), `order_quantity` (the lines),
  `not_used_quantity` (rows with a quantity that could not be used), `failures`.
- `source`: the sheet, the header row, the data rows, `hidden_rows` (null when it cannot be told: an
  .xls file), the columns found (header + column letter) and `not_used` (`Size 1`, `Booking Qty` with
  its total).
- An issue: `code`, `sheet`, `row`, `cell`, `message`.

## Rules

- **The sheet.** `EPIC`: its header row (in the first 30 rows) must have Style, Color, SIZE, a delivery
  date and a quantity column. When the workbook has a sheet `EPIC`, no other sheet is read (the others
  may be old copies, such as `EPIC (2)`): an `EPIC` without these columns is an error. Only a workbook
  with no sheet `EPIC` is searched for the first sheet that has them. Headers are compared without
  case, spaces and punctuation. The error names the sheets and the missing columns.
- **Rows.** A row with no style, colour, size and quantity is skipped. So is a total row: one of its
  cells is a total label (`Total`, `Grand Total`, `Sub Total`, `Total Qty`, or a text that ends with
  the word Total, as Excel names a subtotal row: `0032D-0001 Total`) and it has no style, colour or
  size of its own. A total row is not counted. A text that only has the word in it (`Total Comfort
  Chino`) is no label.
- **Quantity.** Blank: no line (warning `BLANK_QUANTITY`). 0: no line, no message. Not a whole number of
  0 or more: error `INVALID_NUMBER`; a comma is read only as a thousands separator (`1,152`, also
  `1,22,764`), so `1,5` is an error. A quantity without style, colour or size: error `MISSING_VALUE`
  (also a sum without a label: write `Total` in that row, or remove it).
- **Delivery date.** Date cell, Excel date number or text (`30/09/2026` day first, `2026-09-30`,
  `30 Sep 2026`, `30-Sep-26`). Blank: error `MISSING_DELIVERY_DATE`; not a date: error `INVALID_DATE`
  (the line is kept, with a null date). A text read month first: warning `DATE_READ_MONTH_FIRST`.
- **Excel errors.** A quantity or delivery date that shows `#N/A`, `#DIV/0!` and the like is an error
  (`INVALID_NUMBER`, `INVALID_DATE`), not a blank cell (.xlsx only; an .xls gives a blank cell).
- **Warnings.** `HIDDEN_ROWS` (a filter hides rows; they are read all the same), `MISSING_UPC`,
  `DUPLICATE_ROWS` (equal rows are one line, quantities added), `UPC_CONFLICT` (one UPC on different
  style / colour / size).
- **Check.** `FILE_TOTAL`: the quantity column is added up on its own (every number below the header,
  without the total rows); the lines plus the unused rows must equal it. Error `NO_ORDER_LINES` when
  nothing can be used.

## Python

```python
from dockers_so import extract_orders, to_json, AccountError, InputFileError

report = extract_orders("file.xlsx")                       # a path, bytes or a binary file
report = extract_orders(data, name="upload.xlsx", account="liverpool")
print(report["status"], report["totals"])
```

New accounts: write a reader like `liverpool.py` and add it to `READERS` in `builder.py` and to
`ACCOUNTS` in `accounts.py`.

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```

`test_real_file.py` uses the sample in `liverpool\` (read only; skipped when missing),
`test_edge_cases.py` builds small workbooks in memory, `test_cli.py` runs the command line.
