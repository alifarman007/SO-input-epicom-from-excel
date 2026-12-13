# walmart_so: order lines per source / style / colour / size / delivery date from a Walmart AEX file

Reads a Walmart **AEX** workbook (the order commit, e.g. `FL 3250-WN CORE DENIM SHORT ... Final.xlsx`)
and writes JSON with one line per source + delivery date + style + colour + size, plus a PASS /
CHECK FAILED check of the result against the file's own totals.

| Field           | Comes from                                                                  |
|-----------------|-----------------------------------------------------------------------------|
| `source`        | `STORE_IS` (Pack Details - IS), `STORE_REPL` (Pack Details - Store REPL), `ONLINE_REPL` (Pack Details - Online REPL) |
| `style`         | `Supplier Stock` of the pack / REPL line (plus sizes have their own, e.g. `HQ272801AP`) |
| `colour`        | `Color`, upper case                                                         |
| `size`          | `Size`, upper case; written as on **Item Info** when the AEX spells it another way (`LP(10/12) Plus` -> `L(10/12) PLUS`, warning `SIZE_RENAMED`) |
| `delivery_date` | the **in-store date**: Initial Set = the Store Summary `In-Store date` the pack is given to; REPL = the table's `REPL Date`. The real delivery date (in-store date minus a days gap, 80 by default) is set in the [portal](../portal/) |
| `quantity`      | Initial Set = `Ratio` x packs on that date; REPL = `Repl Quantity`; added up per line |

This is the backend only; an API can call `extract_orders()` (see below). No third-party package is
needed: the `.xlsx` is read with the Python standard library.

## Setup

```powershell
..\.venv\Scripts\python -m pip install -r requirements-dev.txt   # pytest + openpyxl, for the tests
..\.venv\Scripts\python -m pip install -e .                      # installs walmart_so + the walmart-so command
```

## Run

From this folder:

```powershell
..\.venv\Scripts\walmart-so "input\FL 3250-WN CORE DENIM SHORT - 10105330 - EPIC DESIGNERS LTD 10 27 2026 Final.xlsx"
```

This writes `output/<file name>_orders.json` and prints:

```
  Store IS    : 2027-03-15        256 units
  Store IS    : 2027-03-29     81,792 units
  Store REPL  : 2027-03-29    127,464 units
  Store REPL  : 2027-04-26     55,488 units
  Store REPL  : 2027-05-24     45,672 units
  Online REPL : 2027-03-29      2,400 units
  Total       : 283 lines, 313,072 units, 16 styles, 4 in-store dates
Checks  : a PASS  b PASS  c PASS  d PASS  e PASS  f PASS  g PASS
Status  : PASS - 283 order lines, 313,072 units, ... All checks passed.
```

Options: `-o FILE.json`, `--stdout` (JSON to the screen, summary to stderr), `--compact`,
`--fail-on-check` (exit code 2 when CHECK FAILED), `-q`, `--debug`.
Exit codes: `0` = JSON written; `1` = the file cannot be read; `2` = CHECK FAILED (with `--fail-on-check`).

## How the Initial Set gets its dates

The Store List says how many packs of each pack every cluster gets; the Store Summary plan says, per
cluster / item / in-store date, the Total Qty. Whole packs are given to the dates so that every
date's Total Qty is met exactly (a pack is never split). A pack belongs to the Store Summary item of
its lines; the plus sizes in the same pack (`HQ272801AP` with `HQ272801A`) go with it. What cannot be
matched is kept **without a delivery date** (`null`) and reported as an error.

## Output JSON

```
status              "PASS" | "CHECK FAILED"
message             one sentence
file, fineline, fineline_description
orders[]            {source, style, colour, size, delivery_date, quantity}   <- the table
totals              lines, quantity, styles, delivery_dates, undated_quantity
validation          status, checks[] (a-g), failures[]
errors[]            {code, sheet, quantity, message}: units without a date or not in the orders
warnings[]          things to look at that do not change the numbers
sources[]           per source: lines, quantity, units per delivery date
styles[]            per style: description, colours, quantity
aex                 season, department, fineline, supplier, supplier_id, factory_id, sheets
schema_version, tool, generated_at
```

`PASS` needs no error and no failed check. A check that cannot run (its sheet is missing) is `NOT CHECKED`.

| Check | Rule |
|---|---|
| `a` | Initial Set order units = sum of `Total Units` on Pack Details - IS |
| `b` | every IS pack: `Ratio` adds up to `Pack Qty`, `Pack Qty` x `Total Packs` = `Total Units`, Store List packs = `Total Packs` |
| `c` | REPL order units = `Repl Quantity` of the Store / Online REPL tables |
| `d` | every REPL line: `Vendor Pack` x `# Of Vendor Packs` = `Repl Quantity`; every table adds up to its `Total for` row |
| `e` | units per type and in-store date = the `Type / Units / In-Store date` table of the Store Summary (and the Online Summary total) |
| `f` | Online Summary `Total Units` = Pack Details - Online REPL, per item (plus sizes count with their item) |
| `g` | every style / colour / size of the orders is on Item Info |

Error codes: `PLAN_MISMATCH`, `NOT_ASSIGNABLE`, `NO_PLAN` (Initial Set units that get no in-store
date), `PLAN_WITHOUT_PACKS`, `MIXED_PACK`, `UNKNOWN_PACK`, `NO_PACK_NAME`, `DUPLICATE_PACK`,
`NO_SIZES`, `MISSING_VALUE`, `MISSING_REPL_DATE`, `STORE_LIST_MISSING`, `STORE_SUMMARY_HEADER`,
`NO_ORDER_LINES`. Warnings: `SIZE_RENAMED`, `SIZE_SPELLING`, `ESTIMATED_SIZE_SPLIT`,
`STORE_SUMMARY_PLAN`, `STORE_LIST_HEADER`, `ITEM_INFO_HEADER`, `MISSING_SHEET`, `NO_TOTAL_ROW`, `UNKNOWN_TYPE`.

## Python use (for the API later)

```python
from walmart_so import extract_orders, to_json

report = extract_orders(uploaded_bytes, name="upload.xlsx")   # or a file path
json_text = to_json(report)
```

`walmart_so.InputFileError` (a `WalmartError`) is raised only when the file cannot be read at all.

## Folders

```
input/     AEX files (any location works)
output/    JSON results
```

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```
