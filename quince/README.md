# quince_so: quantities per style / colour / size from a Quince forecast file and a size ratio

Quince sends a forecast export ("F1-- Forecast Epic 1202.xlsx", sheet **Detail**). It has the units
of each style and colour per month, but **no sizes**: the size ratio (% per size) comes by mail.
One JSON line is written per style + colour + size:

| Field           | Comes from                                                                                   |
|-----------------|----------------------------------------------------------------------------------------------|
| `style`         | `Style`                                                                                      |
| `colour`        | `Product Color`                                                                              |
| `size`          | the size ratio (XS, S, M, L, XL, XXL, XXXL on the portal page)                               |
| `delivery_date` | the **Export Date** at the top of the sheet (B3, "1/12/2026" = 1 December 2026, day first)  |
| `quantity`      | the units of the **last month column** (e.g. `May 27 (Units)`), Open POs + Req Receipts of the colour, split by the style's size ratio |

**The split.** Each colour's units are split by its style's percentages into whole units per size,
and the colour's total stays the same (largest remainder: each size gets the whole part of its
share; the units left over go one each to the sizes with the largest remainders). Example, W-LKT-54
White, 2,157 units, ratio XS 10.3 / S 29.5 / M 32.2 / L 19.5 / XL 8.5: shares 222.2 / 636.3 / 694.6 /
420.6 / 183.3 give **222 / 636 / 695 / 421 / 183** (= 2,157). Sizes with 0 units get no line. The
percentages of a style must add up to 100 (± 0.5, for figures rounded in a mail).

Without a size ratio for a style, its units get no order lines: the status is `CHECK FAILED` with
the error `SIZE_RATIO_MISSING` (also when no ratio is given at all: then `orders` is empty).

## Setup

```powershell
..\.venv\Scripts\python -m pip install -r requirements-dev.txt   # pinned versions
..\.venv\Scripts\python -m pip install -e .                      # installs quince_so + the quince-so command
```

Python 3.11+. Dependency: `python-calamine` (reads `.xlsx` and `.xls`); `pytest` and `openpyxl` for tests.

## Run

```powershell
..\.venv\Scripts\quince-so "data\input\F1-- Forecast Epic 1202.xlsx" --ratio "XS=10.3,S=29.5,M=32.2,L=19.5,XL=8.5,XXL=0,XXXL=0"
```

```
File    : F1-- Forecast Epic 1202.xlsx  (Detail: 176 rows, header row 7)
Units   : May 27 (Units) (column L): 90,388  [not used: Apr 27 (Units) 36,918]
Date    : Export Date 1/12/2026 -> 2026-12-01 (day/month/year)
Orders  : 330 lines, 90,388 of 90,388 units, 13 styles
Status  : PASS - 330 order lines, 90,388 units: 13 style(s) (66 colours) split into sizes by the size ratio; ...
```

| Option | Meaning |
|---|---|
| `--ratio "XS=10,S=30,..."` | the size ratio of every style (`"*"`) |
| `--ratio-file FILE.json` | ratios per style: `{"W-LKT-54": {"XS": 10.3, ...}, "*": {...}}`; `--ratio` sets `"*"` |
| `-o FILE.json` | output file (default `output/<file name>_orders.json`) |
| `--stdout` | print the JSON instead of writing a file (summary goes to stderr) |
| `--compact` | JSON without indentation |
| `--fail-on-check` | exit code 2 when the status is `CHECK FAILED` |
| `-q` | no summary |

Exit codes: `0` = JSON written; `1` = the file or the ratio cannot be used; `2` = written but
`CHECK FAILED` (only with `--fail-on-check`).

## From Python (the portal uses this)

```python
from quince_so import extract_orders, to_json

report = extract_orders(data, name="F1 Forecast.xlsx",              # a path, bytes or a binary file
                        size_ratios={"*": {"XS": 10.3, "S": 29.5, "M": 32.2, "L": 19.5, "XL": 8.5},
                                     "W-PNT-236": {"S": 30, "M": 40, "L": 30}})
```

`size_ratios`: `{"<style>" or "*": {"<size>": percent}}`. `"*"` is the ratio of every style that has
none of its own; styles match ignoring case and extra spaces; sizes come out in the order given. A
percent is a number or a text (`"10.3"`, `"10.3%"`, `"10,3"`) from 0 to 100. `SizeRatioError` when the
ratio cannot be used (not a percentage, not 100 in all, a size twice, text that is not valid Unicode, ...; for
JSON text use `json.loads(text, object_pairs_hook=quince_so.unique_keys)`, which refuses a key given twice);
`InputFileError` when the
file cannot be read or has no sheet with Style, Product Color and a month column `<Mon YY> (Units)`.

## The report

`status`, `message`, `file`, `orders[]` ({style, colour, size, delivery_date, quantity}), `totals`
(lines, quantity, styles, delivery_dates, **file_quantity** = the units in the file), `size_ratio` (as
given, `null` when none), `validation` (each colour's sizes add up to the colour; lines + units without a
ratio = the file), `errors[]`, `warnings[]`, `styles[]` (per style: product name, units, ratio, colours
with their units per attribute, Excel rows and sizes), `source` (sheet, header row, the month column used
and the ones not used, the Export Date as read), `schema_version`, `tool`, `generated_at`.

| Code | Kind | When |
|---|---|---|
| `SIZE_RATIO_MISSING` | error | styles with units but no size ratio (their units are not in the lines) |
| `NO_UNITS_IN_LAST_MONTH` | error | the last month column (the one used) has no units while an earlier one has: which month is to be ordered? |
| `MISSING_DELIVERY_DATE` / `INVALID_DATE` | error | no Export Date, or it is not a date (lines get `delivery_date: null`) |
| `INVALID_NUMBER` | error | units that are not a whole number (the row is not used) |
| `MISSING_VALUE` | error | units without a Style or Product Color |
| `UNKNOWN_ATTRIBUTE` | error | an Attribute other than Open POs / Req Receipts, with units (not used) |
| `CONFLICTING_ROWS` | error | the same style + colour + attribute twice with other units (the first row is used) |
| `DUPLICATE_ROW` | warning | the same with the same units, e.g. on two fabrics (counted once) |
| `BLANK_UNITS` | warning | rows with a style and colour but an empty units cell, counted as 0 (an Excel error such as #N/A, or a formula without a saved result, also reads as empty) |
| `DATE_READ_MONTH_FIRST` | warning | the Export Date is no date day first (12/15/2026), so it is read month first |
| `SIZE_RATIO_UNUSED` | warning | the ratio names a style that is not in the file |

## Choices not confirmed yet

- Units = Open POs + Req Receipts of the last month column (one sample row has Open POs: W-HKT-40 Dark Taupe 233).
- "1/12/2026" is read day first (1 December 2026), like the file name "…1202".
- The sizes of the page (XS … XXXL, from the buyer's mail) and one ratio per style (all its colours).
- Zero-unit colours and sizes get no lines; lines are in the file's order of styles and colours.

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```
