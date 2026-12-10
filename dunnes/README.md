# dunnes_so: quantities per PO / style / colour / size from a Dunnes Order Commit file

Reads a Dunnes Stores **Order Commit** workbook and writes JSON with one line per
PO + Style + Colour + Size, plus a PASS / FAIL check of every PO against the file's own totals.

| Field           | Comes from                                                                  |
|-----------------|-----------------------------------------------------------------------------|
| `po`            | first number in the PO sheet name (`87804- GRP` -> `87804`)                 |
| `style`         | SKU sheet, the cell right of `Style` (B2); if it is empty: `STYLE_NOT_FOUND` |
| `colour`        | PO sheet `Colour` (the name, e.g. `DENIM`), trimmed, upper case             |
| `size`          | PO sheet `Size`, as text (`8`, `10R`, `XL`)                                 |
| `delivery_date` | a `Delivery Date` / `Delivery` / `Ship Date` / `FOB Date` / `Ex-Factory` / `Due Date` label on the PO sheet, else on the SKU sheet; `null` when there is none |
| `quantity`      | No in Pack x No of Packs, added up over the ratio and solid packs of the PO |

This is the backend only; an API can call `extract_orders()` (see below).

## Setup

```powershell
..\.venv\Scripts\python -m pip install -r requirements-dev.txt   # pinned versions
..\.venv\Scripts\python -m pip install -e .                      # installs dunnes_so + the dunnes-so command
```

Python 3.11+. Dependency: `openpyxl`; `pytest` for tests.

## Run

From this folder:

```powershell
..\.venv\Scripts\dunnes-so data\input\Dunnes_order_commit_file.xlsx
```

This writes `output/Dunnes_order_commit_file_orders.json` and prints:

```
File    : Dunnes_order_commit_file.xlsx  (style 2517200 SNAFFLE TRIM JEAN)
  PO 87804 GRP    :  12 lines     5,334 units   1,967 packs   delivery -            checks PASS
  PO 87808 ONL    :  12 lines       775 units     155 packs   delivery -            checks PASS
  Total           :  24 lines     6,109 units
Status  : PASS - 24 order lines, 6,109 units from 2 PO(s) (87804 GRP, 87808 ONL). All checks passed.
```

| Option | Meaning |
|---|---|
| `-o FILE.json` | output file |
| `--stdout` | print the JSON instead of writing a file (summary goes to stderr) |
| `--compact` | JSON without indentation |
| `--fail-on-check` | exit code 2 when the status is `CHECK FAILED` |
| `-q` | no summary |

Exit codes: `0` = JSON written; `1` = the file cannot be read; `2` = written but `CHECK FAILED`
(only with `--fail-on-check`).

## How the file is read

- **PO sheets**: every sheet except SKU, hidden ones too, with a `Packing Details` header row
  (`Packs`, `EAN`, `Colour`, `Size`, `No in Pack`, `Pack Qty`, `No of Packs`, `Total Units`).
  Columns are found by header text (case, spaces and dots ignored), so their order does not
  matter. The text after the PO number in the sheet name (`GRP`, `ONL`) is kept as `po_type`,
  for reference only. A hidden PO sheet is read and a `HIDDEN_PO_SHEET` warning says so.
- **Packs**: a row with a pack code (e.g. `AA`) starts a pack. Rows below it with a Size and
  no pack code belong to that pack (a **ratio** pack), up to the next pack code or empty row;
  they take its Colour and No of Packs. Only a different Colour or No of Packs on such a row is
  an error (`CONFLICTING_ROW`); its own EAN, Pack Qty or Total Units do not matter. A pack with
  one size row is a **solid** pack. Every size row:
  `quantity = No in Pack x No of Packs of its pack`.
- **Totals**: the row with `Totals` in column A (or the Packs column) ends the data. Without
  one, the last `Total` / `Grand Total` row does. Other `Total` rows above it are subtotals:
  skipped, with a `SUBTOTAL_ROW` warning. Cells after the Totals row are ignored and listed in
  `validation.pos[].ignored_cells` (e.g. the stray `310`). Pack rows (a pack code and a size)
  after it are an error (`DATA_AFTER_TOTALS`).
- Numbers stored as text are read (`"100"`, `"1,967"`). Nothing is rounded: `5.5` packs is an error.
- **Order**: by PO (numeric), then colour in the order it first appears on the PO's sheet,
  then size in the order the PO sheets list sizes (packs and runs of solid packs are merged,
  so a ratio pack that starts at 10 does not push size 8 to the end). The SKU sheet is not
  used for the order.
- Lines with quantity 0 are left out.
- **Skipped sheets** (`skipped_sheets`): sheets without a `Packing Details` title, header row
  or Totals row (e.g. a size breakdown or a summary). A sheet that looks like a PO sheet (that
  title, `Totals` in column A, a Packs column, or a name starting with a number) but cannot be
  read is an error, not a silent skip.
- **Delivery date**: the label's date is taken from the cell to its right, else below it,
  or after a colon in the same cell (`Delivery Date: 01/10/2027`). Text dates are read
  day-first (01/10/2027 = 1 Oct 2027). If several labels give different dates, the first
  in the list above wins and a warning names the others.

## Output JSON

```
status              "PASS" | "CHECK FAILED"   (first key, so a failure is seen at once)
message             one sentence
file, style, style_description
orders[]            {po, style, colour, size, delivery_date, quantity}   <- the table
totals              lines, quantity, pos
validation          status, pos[] (checks a-e per PO sheet + every pack), failures[]
errors[]            rows that could not be used (status is CHECK FAILED when there is one)
warnings[]          things to look at that do not change the numbers
skipped_sheets[]    {sheet, reason}
pos[]               per PO: po_type, sheets, delivery_date (+ where it was found), lines,
                    quantity, packs, colours[] with the size breakdown
sku                 style, supplier, colours and sizes listed on the SKU sheet
schema_version, tool, generated_at
```

### Checks (`validation.pos[].checks`, one set per PO sheet)

| Check | Rule |
|---|---|
| `a` | sum of the PO's quantities = Totals `Total Units` |
| `b` | sum of `No of Packs` over the pack header rows = Totals `No of Packs` |
| `c` | each ratio pack: sum of `No in Pack` = `Pack Qty`, and `Pack Qty` x `No of Packs` = `Total Units` |
| `d` | each solid pack: `No in Pack` x `No of Packs` = `Total Units`, and `No in Pack` = `Pack Qty` |
| `e` | every colour / size pair of the PO is on the SKU sheet: the colour by its name (a SKU code such as `DENM` fails), the size exactly as written (`xl` is not `XL`) |

A failed check gives `expected` (what the file says), `found` (what the rows add up to),
the sheet and the row. The order lines are still output.

### Error codes (`errors[]`)

| Code | Meaning |
|---|---|
| `MISSING_NO_IN_PACK`, `MISSING_NO_OF_PACKS`, `MISSING_COLOUR`, `MISSING_SIZE` | a value needed for the quantity is empty; that row (or pack) is not counted |
| `INVALID_NUMBER`, `INVALID_SIZE` | not a whole, non-negative number; a size that Excel turned into a date |
| `NO_PACK_HEADER` | a size row with no pack code and no pack above it (an empty row is in between) |
| `CONFLICTING_ROW` | a row without a pack code whose colour / packs / EAN differ from the pack above |
| `UNEXPECTED_ROW` | values but no pack code and no size |
| `DATA_AFTER_TOTALS` | pack rows after the Totals row (not counted) |
| `NO_SIZES` | a pack code with no size rows |
| `NO_TOTALS_ROW`, `MISSING_TOTAL` | no `Totals` row, or it has no total packs / units |
| `MISSING_COLUMNS`, `HEADER_NOT_FOUND`, `NO_PO_NUMBER` | a sheet that looks like a PO sheet but cannot be read |
| `DUPLICATE_PO` | the same PO number on two sheets (they are added together; check it is not a copy) |
| `SKU_SHEET_NOT_FOUND`, `STYLE_NOT_FOUND`, `SKU_LIST_NOT_FOUND` | style or colour / size list unknown |
| `NO_PO_SHEETS` | no PO sheet in the file |

An empty cell that holds a formula without a saved result is reported with a note to
open the file in Excel and save it.

Warnings (`warnings[]`) do not change the status: `HIDDEN_PO_SHEET`, `SUBTOTAL_ROW`,
`SUB_ROW_VALUE` (a sub-row's own Pack Qty / Total Units disagree; it is still counted),
`DUPLICATE_PACK_CODE`, `REPEATED_HEADER`, `EXTRA_SKU_SHEET`, `DELIVERY_DATE_UNREADABLE`,
`DELIVERY_DATE_CONFLICT`, `DELIVERY_DATE_DAY_FIRST`.

## Python use (for the API later)

```python
from dunnes_so import extract_orders, to_json

report = extract_orders(uploaded_bytes, name="upload.xlsx")   # or a file path
json_text = to_json(report)
```

`dunnes_so.InputFileError` (a `DunnesError`) is raised only when the file cannot be read at all.

## Folders

```
data/input/        Order Commit files (any location works)
data/reference/    the hand-made size breakdown (not read by the tool)
output/            JSON results
```

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```
