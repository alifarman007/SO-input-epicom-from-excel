# uniqlo_so: quantities per order plan / style / colour / size from two Uniqlo (GU) exports

Uniqlo (GU) sends two files. They are joined on **Order Plan Number**, and one JSON line is written
per order plan + style + colour + size:

| Field               | Comes from                                                                         |
|---------------------|------------------------------------------------------------------------------------|
| `order_plan_number` | `Order Plan Number` (the link between the two files)                               |
| `style`             | Raw Material Order List Report, sheet `ExcelOut(Color)`, `Sample Code`             |
| `colour`            | same sheet, `Color`                                                                |
| `size`              | Finished Goods Order List, sheet `ExcelOut(PO)`, `Size`                            |
| `delivery_date`     | Raw Material sheet `ExcelOut(Color)`, `Contracted ETD` (the one in the Color Order Detail section) |
| `quantity`          | Finished Goods sheet `ExcelOut(PO)`, `Order Qty(pcs)` of that size                 |

The Raw Material file has only one quantity per colour. Its `Order Qty(pcs)` is compared with the
sum of the FG sizes; a difference is a warning, and the FG quantities are used (decided 2026-12-10).

This is the backend only; an API can call `extract_orders()` (see below).

## Setup

```powershell
..\.venv\Scripts\python -m pip install -r requirements-dev.txt   # pinned versions
..\.venv\Scripts\python -m pip install -e .                      # installs uniqlo_so + the uniqlo-so command
```

Python 3.11+. Dependency: `python-calamine` (reads `.xlsx` and the old `.xls`); `pytest` and `openpyxl` for tests.

## Run

From this folder, Raw Material file first, Finished Goods file second:

```powershell
..\.venv\Scripts\uniqlo-so "data\input\RawMaterialOrderListReport - 2026-12-10T132345.195 1.xlsx" "data\input\FinishedGoodsOrderList (97) 1.xls"
```

This writes `output/<raw material file name>_orders.json` and prints:

```
RM file : RawMaterialOrderListReport - 2026-12-10T132345.195 1.xlsx  (ExcelOut(Color): 463 rows, 38 cancelled)
FG file : FinishedGoodsOrderList (97) 1.xls  (ExcelOut(PO): 2,376 rows, 103 cancelled)
Orders  : 1,821 lines, 1,178,502 units, 127 order plans, 73 styles, 52 delivery dates
Compare : RM colour qty = FG sizes for 130 of 314 colours; ETD differs for 23 order plans (RM ETD used)
Left out: 38 RM order plans without a FG PO (431,107 pcs in RM)
Left out: 39 FG order plans not in the RM file (191,952 pcs in FG)
Status  : PASS - 1,821 order lines, 1,178,502 units from 127 order plan(s), ...
  WARNING ...
```

| Option | Meaning |
|---|---|
| `-o FILE.json` | output file |
| `--stdout` | print the JSON instead of writing a file (summary goes to stderr) |
| `--compact` | JSON without indentation |
| `--fail-on-check` | exit code 2 when the status is `CHECK FAILED` |
| `-q` | no summary |

Exit codes: `0` = JSON written; `1` = a file cannot be read or is not the expected export;
`2` = written but `CHECK FAILED` (only with `--fail-on-check`).

## How the files are read

- The sheets are found by name (`ExcelOut(Color)`, `ExcelOut(PO)`; case and spaces ignored), the
  columns by header text in the first 10 rows, so the column order does not matter. A file is read
  by its content, so an `.xlsx` saved with an `.xls` name still works. If the two files are given
  the other way round, they are swapped (`FILES_SWAPPED` warning).
- **Cancelled rows** (`Document Status` = `Cancel`) are skipped in both files. Uniqlo re-issues an
  order under a new Order No. and cancels the old one, so the cancelled row would count twice.
  `New`, `Change` and `Finalized` rows are used.
- `Order Plan Number` is matched as text (`103184788.0` = `103184788`); colours are matched by
  name, ignoring case and extra spaces. The colour in the output is the RM spelling.
- Numbers stored as text are read (`"1,200"`). A quantity must be a whole number. Sizes with
  quantity 0 are left out.
- **Order**: delivery date, style, order plan, colour (by Color Code), size (by Size Code: XS, S,
  M, L, XL, XXL, 3XL).

### Order plans in only one file

These are not in `orders[]`, are listed in `unmatched`, and give one warning each kind. They do
not change the status:

- `unmatched.no_fg_po`: in the RM file but not in the FG file (no PO yet, so no sizes).
- `unmatched.not_in_rm`: in the FG file but not in the RM file (no RM style / delivery date).

## Output JSON

```
status              "PASS" | "CHECK FAILED"   (first key, so a failure is seen at once)
message             one sentence
file, files         the two file names (files.raw_material, files.finished_goods)
orders[]            {order_plan_number, style, colour, size, delivery_date, quantity}   <- the table
totals              lines, quantity, order_plans, styles, delivery_dates
comparison          RM colour quantity vs FG sizes, and how many order plans have another FG ETD
errors[]            problems that make the status CHECK FAILED
warnings[]          things to look at that do not change the numbers
order_plans[]       per order plan: style, item, business unit, delivery date, FG ETD(s), RM / FG
                    order numbers, quantity, rm_quantity, colours[] with rm_quantity, difference, sizes[]
unmatched           no_fg_po[], not_in_rm[]
sources             per file: sheet, header row, rows, cancelled rows
schema_version, tool, generated_at
```

Each error / warning: `{code, file, sheet, row, cell, order_plan_number, message}`.

### Error codes (status `CHECK FAILED`; the other lines are still output)

| Code | Meaning |
|---|---|
| `MISSING_VALUE` | an active row has no Order Plan Number / Sample Code / Color (RM) or Order Plan Number / Color / Size (FG); the row is not used |
| `INVALID_NUMBER` | `Order Qty(pcs)` is not a whole, non-negative number (FG: the row is not used; RM: the colour is not compared) |
| `INVALID_SIZE` | a size that Excel turned into a date |
| `MISSING_DELIVERY_DATE`, `INVALID_DATE` | no readable RM `Contracted ETD`; the lines get `delivery_date` null |
| `COLOUR_NOT_IN_RM` | a colour of a FG PO is not in the RM file for that order plan; it is not output |
| `DUPLICATE_SIZE_ROW` | the same order plan + colour + size on two active FG rows (added up; check one is not a copy) |
| `CONFLICTING_COLOUR_ORDERS` | the same order plan + colour on two active RM rows with a different style or ETD |

### Warning codes

| Code | Meaning |
|---|---|
| `QTY_DIFFERS` | per order plan: colours whose RM quantity differs from the FG sizes (FG used) |
| `ETD_DIFFERS` | per order plan: the FG PO has another Contracted ETD (RM used) |
| `STYLE_DIFFERS`, `COLOUR_CODE_DIFFERS` | the FG PO has another Sample Code / Color Code (RM used) |
| `COLOUR_NOT_IN_FG` | a colour of the RM file is not on the FG PO (no lines for it) |
| `PO_NOT_ANSWERED` | the FG PO is `Not Answered` (not accepted yet); its lines are included |
| `NO_FG_PO`, `NOT_IN_RM` | order plans in only one file (see above) |
| `SEVERAL_COLOUR_ORDERS` | the same order plan + colour on two active RM rows (quantities added for the check) |
| `ETD_COLUMNS_DIFFER` | the two RM `Contracted ETD` columns differ on a row (the detail one is used) |
| `FILES_SWAPPED` | the files were given the other way round |

## Python use (for the API later)

```python
from uniqlo_so import extract_orders, to_json

report = extract_orders(rm_bytes, fg_bytes, raw_material_name="rm.xlsx", finished_goods_name="fg.xls")
json_text = to_json(report)
```

`uniqlo_so.InputFileError` (a `UniqloError`) is raised only when a file cannot be read or is not
the expected export (missing sheet or columns).

## Folders

```
data/input/   the sample exports (any location works)
output/       JSON results
```

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```
