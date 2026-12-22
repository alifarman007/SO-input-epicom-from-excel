# kiabi_so: order lines from a Kiabi order file

A Kiabi Order Commit file is the order of **one style** (an export with one sheet): one row per shipment and colour.
One JSON line is written per shipment + colour + size:

| Field           | Comes from (heading in the file)                                                        |
|-----------------|-----------------------------------------------------------------------------------------|
| `shipment`      | `Shipment` ("005"): the same colour, size and date can be in two shipments (EBA and EDO) |
| `style`         | **not in the sheet**: given by the user, or in the file name (see below)                |
| `colour`        | `Colorway`                                                                              |
| `size`, `quantity` | `Purchase Plan Size Breakdown Qty`: `34:190; 40:278` is size 34, 190 units and size 40, 278 units |
| `delivery_date` | `FCR Negotiated Date (*)` (one date per shipment, for all its colours)                  |

```json
{"shipment": "005", "style": "FKS27SDBROD", "colour": "DBL DAISY", "size": "3A", "delivery_date": "2027-02-02", "quantity": 349}
```

**The quantity that counts is `Supplier Confirmed Qty`.** The size breakdown gives the quantity of each size, and the sizes of
a row must add up to its `Supplier Confirmed Qty`. The Supply Plan columns are never read. Of the two sample files,
`FSW26PBAGGY.xlsx` fits in every row (125,162 units, `PASS`). In `FKS27SDBROD@EA1601.xlsx` 30 of the 34 rows are marked
"Pending For Supplier Accept": the sizes there go with a change that is not accepted yet, so the file is `CHECK FAILED`.

The columns are found by their headings, because their place changes from file to file (the size breakdown is column
AC in `FSW26PBAGGY.xlsx` and AI in `FKS27SDBROD@EA1601.xlsx`). Lines are in file order, the sizes of a row in size order.

**The style number.** The one given (`--style`, `style=`) counts, in capitals and without what comes after an `@`:
`FKS27SDBROD@EA1601` is `FKS27SDBROD`. Without it the file name is used, when it has one: the only word that looks like a
Kiabi style number (2 letters, S or W and the year, then the name: `FSW26PBAGGY`), else the part before an `@` when that is
one word of letters and digits. When there is neither, or the name has two, it is an error. When a style is given and the
file name has another one: the warning `STYLE_NOT_AS_FILE_NAME`.

## Setup and run

```powershell
..\.venv\Scripts\python -m pip install -r requirements-dev.txt
..\.venv\Scripts\python -m pip install -e .          # installs kiabi_so + the kiabi-so command
..\.venv\Scripts\kiabi-so "FKS27SDBROD@EA1601.xlsx"
..\.venv\Scripts\kiabi-so "order.xlsx" --style FSW26PBAGGY
```

Options: `--style STYLE`, `-o FILE` (default `output/<file name>_orders.json`), `--stdout`, `--compact`, `--fail-on-check`
(exit code 2 when the status is `CHECK FAILED`), `-q`, `--debug`, `--version`. Exit code 1 is an error (`ERROR: ...`).

## The JSON

Keys: `status` (`PASS` or `CHECK FAILED`), `message`, `file`, `style`, `style_in_file_name` (or null), `orders`, `totals`
(`lines`, `quantity`, `confirmed_quantity`, `shipments`, `colours`, `delivery_dates`, `undated_quantity`), `validation`, `errors`, `warnings`,
`source` (sheet, heading row, columns, `hidden_rows`, `checked_with`), `schema_version`, `tool`, `generated_at`. An issue has
`code`, `sheet`, `row`, `cell`, `message`.

## Rules

- **Shipments.** The shipment's cells are merged over its colour rows, so only the first row has the number, the date and
  the total; the rows below get them. A shipment without a date never takes the date of the one above: error
  `MISSING_DELIVERY_DATE`. A colour row with a date of its own keeps it.
- **Changed in Excel.** When the first row of a shipment was deleted, or the cells were unmerged and sorted, the rows left
  would fall under the shipment above. So a row belongs to the shipment above only when something says so:
  - where the shipment cells are merged, a row without a number that no merged cell joins to the row above is a shipment
    without number and date (`MISSING_DELIVERY_DATE`);
  - the rows of a shipment, in all the places where it is in the file, must not add up to more than its `Supplier Confirmed
    Total Qty` (`SHIPMENT_TOTAL`). They may add up to less (rows were deleted), but not when rows without a number are under
    it in a file whose cells are not merged any more: `SHIPMENT_TOTAL` too, as nobody can tell whose rows they are.

  Without these totals: the warning `NOT_CHECKED`. The same row twice (shipment, colour, date and sizes): `ROW_TWICE`.
- **Dates.** Date cells, plain Excel numbers, or texts (`02-Feb-2027`, `2027-02-02`, `2/2/2027`). Texts with numbers only are
  day first, unless one of the column can only be month first: then the whole column is (warning `DATE_READ_MONTH_FIRST`).
  When both kinds are there: `DATE_ORDER`. No date: `INVALID_DATE`. Only the dates that order lines use matter.
- **Quantities.** For every row with a confirmed quantity:
  - the sizes must add up to it: `ROW_TOTAL` (the lines keep the quantities of the file);
  - no sizes at all: `MISSING_SIZES`, no lines;
  - sizes but an empty `Supplier Confirmed Qty`, or units without a colour: `MISSING_VALUE`, no lines.

  Each of these is `CHECK FAILED`. A row with **0 confirmed is no order**, whatever its sizes say (warning `NOT_CONFIRMED`;
  the same for a row with neither a confirmed quantity nor sizes). When rows that do not fit are marked `Pending For Supplier Accept`, the warning `PENDING_ACCEPT` names them.
- **Rows without an order.** Blank rows and total rows are skipped: a row without colour and sizes that has a total label
  (`Report`, `Total`, `Grand Total`, `007 Total`) or is the bare sum of the rows above (not inside a shipment's merged cells).
- **Sizes.** `size:quantity`, separated by `;` or a line break. Anything else is an error (`INVALID_SIZES`) and the row is not used.
- **Excel errors.** A cell that shows `#N/A` and the like is an error, not a value: `INVALID_VALUE` (shipment, colour),
  `INVALID_DATE`, `INVALID_SIZES`, `INVALID_NUMBER` (also a `Supplier Confirmed Qty` that is no whole number).
- **The whole file.** The order lines plus the rows that could not be used must add up to the whole `Supplier Confirmed Qty`
  column, apart from the differences of the rows in `ROW_TOTAL` (`FILE_TOTAL`). A file without any line: `NO_ORDER_LINES`.
- **Other warnings.** `REPORT_TOTAL_DIFFERS`: the total row is not the sum of the rows (rows were removed, or are there twice).
  `HIDDEN_ROWS`: a filter hides rows; they are read like the others (`XLS_FILE`: an old .xls file does not tell).
  `OTHER_SHEETS`: another sheet has the order headings too (the first visible one is read). `HEADING_TWICE`: two columns have
  the same heading (the left one is read). Also `STYLE_NOT_AS_FILE_NAME`, `MISSING_SHIPMENT`, `DUPLICATE_SIZE`,
  `DUPLICATE_ROWS`.

## Python

```python
from kiabi_so import extract_orders, to_json, InputFileError, StyleMissingError

report = extract_orders("FKS27SDBROD@EA1601.xlsx")                          # the style is in the file name
report = extract_orders(data, name="order.xlsx", style="FKS27SDBROD")       # bytes, the style typed by the user
```

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```

`test_real_files.py` uses the two sample files in this folder (read only; skipped when missing).
