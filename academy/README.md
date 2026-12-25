# academy_so: order lines from an Academy Order Commit file

The file is Academy's PO export (`EPIC GARMENTS DWC LLC_MAG W_F27_....xlsx`). The data is in the sheet **Complex Pack
Item Details**, headings in row 1: a row for every item that a PO orders on its own, and one for every pack the item
comes in. The sheet **Pivot** holds pivot tables of these rows, with a few remarks, and is never read.

One JSON line is written per PO + style + colour + size + delivery date:

| Field           | Comes from (heading in the file)                                                          |
|-----------------|-------------------------------------------------------------------------------------------|
| `po`            | `PURCHASE ORDER`                                                                          |
| `style`         | `VPN (Component)`; never `VPN`: in a pack row that is the pack's number                   |
| `colour`        | `SUPP DIFF 1`                                                                             |
| `size`          | `DIFF 2`, as written (`XSMALL`, `XXLARGE`)                                                |
| `delivery_date` | `NOT BEFORE`                                                                              |
| `quantity`      | `Total Item Eaches`, added up; never `UOP QTY`: in a pack row that is the number of packs |

```json
{"po": "13356579", "style": "190512", "colour": "WINDSOR WINE RUSTIC PLAID", "size": "MEDIUM", "delivery_date": "2027-06-09", "quantity": 464}
```

## Pack rows and non-pack rows

An item can be ordered on its own and in packs, in the same PO. Both are real units, so every row is added and none is
taken for a duplicate. The line above is made of two rows:

| Row | PACK INDICATOR | VPN               | PACK QTY BREAKOUT | UOP QTY   | Total Item Eaches |
|-----|----------------|-------------------|-------------------|-----------|-------------------|
| 3   | PACK ITEM      | 190512DKRED01P001 | 2                 | 160 packs | 320               |
| 8   | NON PACK ITEM  | 190512            |                   | 144       | 144               |

The sample file has 514 rows (357 non-pack with 23,700 units, 157 pack with 13,536) and gives 360 lines, 37,236 units,
4 styles, 60 POs and 6 delivery dates: `PASS` without warnings. UOP QTY would give 33,124.

The POs, styles and colours stay in file order. The letter sizes of each go from the smallest to the largest (the file
lists the pack rows first, and a pack need not have every size); any other size (`32X30`) comes after them, in file order.

## Setup

```powershell
..\.venv\Scripts\python -m pip install -r requirements-dev.txt
..\.venv\Scripts\python -m pip install -e .          # installs academy_so + the academy-so command
```

Python 3.11+. Dependency: `python-calamine`; `pytest` and `openpyxl` for the tests.

## Run

```powershell
..\.venv\Scripts\academy-so "EPIC GARMENTS DWC LLC_MAG W_F27_12-22-27 (to central team 12-23-26) 1_Stage1-Initial.xlsx"
```

| Option                       | Meaning                                                                  |
|------------------------------|--------------------------------------------------------------------------|
| `-o FILE`                    | JSON file to write (default `output/<file name>_orders.json`, see below) |
| `--stdout`                   | print the JSON instead of writing a file                                 |
| `--compact`                  | JSON without indentation                                                 |
| `--fail-on-check`            | exit code 2 when the status is `CHECK FAILED`                            |
| `-q`, `--debug`, `--version` | no summary; show a traceback; show the version                           |

Without `-o`, the folder `output` is the one in the current folder, or the one in `academy/` when only that one exists.

Exit codes: 0 done, 1 error (the file cannot be read, the JSON cannot be written, or the command is wrong, such as a file
name with spaces and no quotes), 2 `CHECK FAILED` with `--fail-on-check`.

## The JSON

Keys in this order: `status` (`PASS` or `CHECK FAILED`), `message`, `file`, `orders`, `totals`, `validation`, `errors`,
`warnings`, `source`, `schema_version`, `tool`, `generated_at`.

- `totals`: `lines`, `quantity`, `styles`, `pos`, `delivery_dates`, `undated_quantity`.
- `validation`: `note` (what is compared), `file_quantity` (the column Total Item Eaches), `order_quantity` (the lines),
  `not_used_quantity` (rows with a quantity that could not be used), `failures`.
- `source`: the sheet, the header row, the data rows, `hidden_rows` (null when it cannot be told: an .xls file),
  `pack_rows` and `pack_quantity`, the columns found (heading + column letter) and `not_used` (`VPN`, `UOP QTY`).
- An issue: `code`, `sheet`, `row`, `cell`, `message`.

## Rules

- **The sheet.** `Complex Pack Item Details`: its header row (in the first 30 rows) must have the six columns of the table
  above, in any place. When the workbook has this sheet no other is read, so one without these columns is an error that
  names the missing ones. In a workbook without it (it was renamed) the only sheet with the six columns is read, but
  never `Pivot`; the warning `OTHER_SHEET` names it when it is hidden, or when there are more sheets that are not read.
  When several sheets have the six columns, the file is refused with their names: the order may be split over them, or
  some are old copies. Headings and sheet names are compared without case, spaces and punctuation.
- **The table** ends at the first column without a heading after the six columns. What stands beside it (a note, a pivot
  table) is not read, and `Grand Total` there does not make a row a total row.
- **A heading twice.** Two columns with the same one of the six headings, also beside the table (a column copied to
  revise it): the left one is read. When they do not say the same in a data row, that is the error `HEADING_TWICE`; so is
  a second table with all six headings.
- **Rows.** A row with no style, colour, size and quantity is skipped.
- **Total rows** are not counted. A row is one when its PO or its size has the word total, TTL or sum in it (`TOTAL`,
  `Total 6 sizes`), or when any other cell is a total label (`Grand Total`, `13356579 Total`, `Total Qty`; but `Total
  Eclipse Plaid` is a colour). In a row without PO, style, colour and size the word is enough in any cell. A total row
  with a style, colour or size of its own gives the warning `TOTAL_ROWS`, with the rows and the units.
- **Quantity.** Blank: no units (warning `BLANK_QUANTITY` when the row has a style, colour and size). 0: not ordered, no
  message. Not a whole number of 0 or more: error `INVALID_NUMBER`; a comma is read only as a thousands separator
  (`1,152`). A quantity without PO, style, colour or size: error `MISSING_VALUE`, and the row is not used.
- **Size.** As written. A date or the Excel number of one (Excel makes a date of a size like 10-12): error `INVALID_SIZE`,
  and the row is not used.
- **Delivery date.** Date cell, Excel date number or text. A text with numbers only is read month first, as in the US:
  `6/9/2027` is 9 June 2027, with the warning `DATE_READ_MONTH_FIRST` when it could also be read day first. `25/6/2027`
  has no month-first reading: error `INVALID_DATE`; so is a date that is not from 1970 to 2099 (1927 typed for 2027).
  Blank: error `MISSING_DELIVERY_DATE`. In all three cases the line is kept, with a null date.
- **Excel errors.** In a row with a quantity, a cell of the six columns that shows `#N/A`, `#DIV/0!` and the like is an
  error, not a blank cell (.xlsx only; an .xls gives a blank cell). In any other column it counts as blank.
- **Warnings** (the status stays `PASS`; every row is counted all the same). `HIDDEN_ROWS`: a filter hides rows.
  `DUPLICATE_ROWS`: the same PO, location, pack, item and date twice; rows pasted twice look like this (needs the columns
  ITEM, LOCATION and PACK ITEM). `PACK_QUANTITY`: a pack row whose Total Item Eaches is not PACK QTY BREAKOUT x Pack Order
  Packs (needs these two and PACK INDICATOR). A file without the columns that a check needs is read without that check.
- **Check.** `FILE_TOTAL`: the column Total Item Eaches is added up on its own (every whole number of 0 or more below the
  header, without the total rows); the lines plus the unused rows must equal it. Error `NO_ORDER_LINES` when no row has a
  quantity and there is no other error.
- **Big sheets.** A stray value far outside the table (`XFD1048576`) would make the Excel reader ask for 550 GB and stop
  the process. The cells are measured first (.xlsx): a sheet that reaches over 5,000,000 cells is an error that names the
  last column and row.

## Python

```python
from academy_so import extract_orders, to_json, InputFileError

report = extract_orders("file.xlsx")                       # a path, bytes or a binary file
report = extract_orders(data, name="upload.xlsx")
print(report["status"], report["totals"])
```

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```

`test_real_file.py` uses the sample in this folder (read only; skipped when missing): every line is compared with the
sheet read by openpyxl, and the units with the totals of `Pivot`. `test_edge_cases.py` builds small workbooks in memory,
`test_cli.py` runs the command line.
