# kontoor_so: a Kontoor sales order in two steps

Kontoor's order commit file has everything a sales order needs, except the sizes. Those come 30 to 60 days later, in the
PO files. So the sales order is made twice:

1. **The master file** (`(Epic) Carryover master file fm SU27.xlsx`, one tab per buying month): style, colour, delivery
   date and total quantity of every style. `size` is null.
2. **The PO files** (`PODetail_....xls`, one PO per tab), one by one, as they arrive: each fills in the sizes of its own
   styles. The other styles stay as they are.

A month tab is a sales order of its own: "Sep Buy" and "Oct Buy" share styles, with other dates.

| Field           | Step 1: master file                                          | Step 2: PO file                                             |
|-----------------|--------------------------------------------------------------|-------------------------------------------------------------|
| `po`            | null                                                         | the number after `PO : ` ("A, B" when a size is in two POs) |
| `style`         | `Style`, without a `10` in front (`10201WAAL` → `201WAAL`)   | the same; the text after `Style : ` must match it           |
| `master_style`  | `Style` as the file has it                                   | the same                                                    |
| `colour`        | the style; null for an exception style (typed by hand)       | the same: a typed colour is never overwritten               |
| `size`          | null                                                         | `Size` or `Dimension`, see [Sizes](#sizes)                  |
| `size_group`    | null                                                         | `REG`, `TAL` or `BIG`, else null                            |
| `delivery_date` | `Target CRD`                                                 | the same; `Del. Date Exception`, or `CRD Date`, must match it |
| `quantity`      | `Buy Request Qty`                                            | `Current Quantity`; never `Original Quantity`               |

```json
{"po": null, "style": "70127MW", "master_style": "1070127MW", "colour": "70127MW", "size": null, "size_group": null, "delivery_date": "2027-02-25", "quantity": 2600}
{"po": "450224501200100", "style": "70127MW", "master_style": "1070127MW", "colour": "70127MW", "size": "14.5/32", "size_group": null, "delivery_date": "2027-02-25", "quantity": 40}
```

The sample files, tab "Oct Buy":

| After                      | Lines | Styles with sizes | Units                                                              |
|----------------------------|-------|-------------------|--------------------------------------------------------------------|
| the master file            | 36    | 0 of 36           | 209,400                                                            |
| PO file 2507 (13 POs)      | 110   | 13 of 36          | 215,000 (112,900 of them in these POs)                             |
| PO file 2506 (23 POs)      | 262   | 36 of 36          | 215,000 (102,100 in these POs): +5,600 against the master          |

The +5,600 is two styles whose PO has twice the master quantity: 206WAAL (1,500 → 3,000) and 76932PP (4,100 → 8,200).

## Matching and updating

- A PO is matched on **style + CRD**. Never on the style alone (the same style is in two months), never on the In-DC date
  (it differs between the files).
- The lines are kept per PO number. The same PO again **replaces** its lines, it does not add to them.
- The quantity of a size is the sum over the POs of its style and CRD. That total takes the place of the master quantity;
  the difference is shown (`difference`), never refused.
- A PO that cannot be used is left out and listed in `not_used` with the reason. Nothing is guessed, and the other POs of
  the file are used.
- The master file again (a new version of it) keeps the sizes and the typed colours that were there.

| `reason` in `not_used`                                  | Meaning                                                                 |
|---------------------------------------------------------|-------------------------------------------------------------------------|
| `NO_MATCH`                                              | the order has no such style with this CRD                               |
| `CRD_CHANGED`                                           | the PO was used before with another CRD; the sizes used before are kept |
| `TOTAL_DIFFERS`                                         | the sizes do not add up to "Total for PO"                               |
| `SIZE_UNKNOWN`                                          | a size and dimension that are not a known combination                   |
| `NO_QUANTITY`                                           | a size whose Current Quantity is not a whole number                     |
| `NO_TOTAL`, `NO_STYLE`, `NO_CRD`, `NO_SIZES`, `NO_SIZE_TABLE` | that part is missing in the tab                                   |
| `PO_TWICE`                                              | two tabs have this PO with other quantities                             |
| `OTHER_ORDER`                                           | nothing to do: the PO is in the order of another month already          |

## Sizes

| Size             | Dimension             | `size`                | `size_group` |
|------------------|-----------------------|-----------------------|--------------|
| XXS, M, LT, 1X … | blank                 | the Size              | null         |
| REG, TAL, BIG    | S, M, XLT, 4X …       | the Dimension         | the Size     |
| 32 to 36         | 145, 15, 155 … 18     | both: `14.5/32`       | null         |

The last one is style 70127MW: neck (145 = 14.5) and sleeve length. Any other combination: `SIZE_UNKNOWN`, the PO is not
used. Every PO's sizes are listed from the smallest to the largest.

## Colours: the exception styles

The colour is the style number, except for 18 styles whose fabric / colour pattern is typed by hand. 13 are known:

- CVC: 201WAAL, 203WAAL, 206WAAL, 75201AA, 75204PP, 75932PP, 75951PP, 76201AA, 76204PP, 76932PP, 76951PP
- Sport Flannel: 75098AA, 75098AS

The list is `DEFAULT_EXCEPTIONS` in `rules.py`; in the portal it can be edited. The PO's own colour code (`A1367`) is given
as a reference in `styles[].colour_codes`, never as the colour. A style of the programs CVC or Sport Flannel that is not in
the list gives the warning `EXCEPTION_STYLE`; it is not added by itself. The fabric code is not used: 71105BK has a CVC
fabric, but its program is Broadcloth.

## Setup

```powershell
..\.venv\Scripts\python -m pip install -r requirements-dev.txt
..\.venv\Scripts\python -m pip install -e .          # installs kontoor_so + the kontoor-so command
```

Python 3.11+. Dependency: `python-calamine`; `pytest` and `openpyxl` for the tests.

## Run

The master file alone gives step 1. With the PO files after it, they are put in one after the other:

```powershell
..\.venv\Scripts\kontoor-so "(Epic) Carryover master file fm SU27.xlsx" --tab "Oct Buy"
..\.venv\Scripts\kontoor-so "(Epic) Carryover master file fm SU27.xlsx" "PODetail_12-03-053331 - 2507.xls" "PODetail_11-22-070250 - 2506.xls" --tab "Oct Buy"
```

| Option                       | Meaning                                                                               |
|------------------------------|---------------------------------------------------------------------------------------|
| `-t TAB`, `--tab TAB`        | the month tab; without it, a file with several tabs is an error that lists them       |
| `-o FILE`                    | JSON file to write (default `output/<file name>_orders.json`)                         |
| `--stdout`                   | print the JSON instead of writing a file                                              |
| `--compact`                  | JSON without indentation                                                              |
| `--fail-on-check`            | exit code 2 when a status is `CHECK FAILED`                                           |
| `-q`, `--debug`, `--version` | no summary; show a traceback; show the version                                        |

Exit codes: 0 done, 1 error (`ERROR: ...` on stderr), 2 `CHECK FAILED` with `--fail-on-check`. The command line does not
type colours: that is done in the portal.

## The JSON

Keys in this order: `status` (`PASS` or `CHECK FAILED`), `message`, `file`, `kind` (`master` or `po`), `tab`, `title`,
`based_on` (the order the PO file was put into), `orders`, `totals`, `styles`, `pos`, `not_used`, `validation`, `errors`,
`warnings`, `source`, `schema_version`, `tool`, `generated_at`.

- `orders`: the whole sales order, also after a PO file: the styles without sizes are in it with their master quantity.
- `totals`: `lines`, `quantity`, `styles`, `sized_styles`, `unsized_styles`, `pos`, `delivery_dates`, `master_quantity`,
  `difference`.
- `styles`: one entry per style and CRD: `style`, `master_style`, `program`, `delivery_date`, `colour`, `needs_colour`,
  `colour_codes`, `sizes` (how many), `pos`, `master_quantity`, `quantity`, `difference`.
- `pos`: the size lines of every PO used so far, per PO number. With `styles` they are the whole state of the order: the
  next PO file is put into this report.
- `not_used`: `po`, `sheet`, `style`, `delivery_date`, `quantity`, `reason`, `message`.

## Rules

**Master file**

- **The tab.** Every sheet with the headings Style, Buy Request Qty and Target CRD in one of its first 15 rows is a month
  tab. The columns are found by their heading; case and spaces do not count.
- **Rows.** A row without a style is left out: the last one is the grand total, and the styles must add up to it (warning
  `TOTAL_DIFFERS`). Any other such row with a quantity gives the warning `NO_STYLE`.
- **The same style and CRD twice:** added up, warning `STYLE_TWICE`. A style without a quantity: no line, warning
  `NO_QUANTITY`. Hidden rows are read, warning `HIDDEN_ROWS`.
- **Errors.** `MISSING_DELIVERY_DATE`, `INVALID_DATE`, `INVALID_NUMBER`, `NO_ORDER_LINES`.

**PO file**

- **The tabs.** Only tabs with a `PO : ` line are read; "Summary" and pivot tabs are listed in `source.skipped_sheets`.
  Everything in a tab is found by its label, because the rows differ from tab to tab.
- **Sizes** are the rows between `Color : ` and `Total for Color`, for every colour block of the tab.
- **Quantity.** A number, or a text with commas (`1,025`). 0: no line.
- **Dates** are read month first (`03/11/2027` is 11 March).
- **The same PO in two tabs:** used once when both are the same (warning `PO_COPY`), else not at all (`PO_TWICE`).
- **The export names its POs** in its filter line. One without a tab gives the warning `PO_WITHOUT_TAB`.
- **Errors.** `NO_MASTER`: no order was given that fits the file. `NO_PO_USED`: none of its POs could be used.

## Python

```python
from kontoor_so import extract_orders, month_tabs, TabError, InputFileError

month_tabs("master.xlsx")                                          # [{"name": "Oct Buy", "title": ..., "styles": 36, ...}]
first = extract_orders("master.xlsx", tab="Oct Buy")               # step 1; TabError without a tab when there are several
second = extract_orders("po.xls", saved={"SO-1": first})           # step 2: put into the order it fits
print(second["based_on"], second["totals"], second["not_used"])    # "SO-1" ...
```

`saved` holds the last report of every sales order (id → report, the one sent last at the end). `exceptions` is the list of
exception styles.

## To be confirmed by the business

1. Delivery date = CRD (used here), or In-DC?
2. Epicoms gets the style without the `10` (`201WAAL`)?
3. The size of 70127MW as neck/sleeve (`14.5/32`)?
4. The 5 exception styles that are not known: 2 Sport Flannel, 3 Core / Cold Ladies.
5. The two doubled quantities, 206WAAL and 76932PP. In both POs every size has the same quantity (5 × 600 and 8 × 1,025),
   as if the size split was not decided yet.

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```

`test_sample_files.py` uses the three files in this folder (read only; skipped when missing) and the numbers above. The
other tests build small workbooks in memory: `test_master.py`, `test_po_file.py`, `test_update.py` (POs again, changed CRDs,
two months, typed colours) and `test_cli.py`.
