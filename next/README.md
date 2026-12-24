# next_so: order lines from a Next Contract Confirmation Report

A Next **Contract Confirmation Report** is the order of one booking (`Booking Ref: NXTB1373244`). Its sheet is named after
the supplier (`D05273 NSL Bangladesh`, so the name differs per supplier). It lists the items one below the other. An
item has an `Item Number` and an `Item Description`, then its deliveries. A delivery is a block of rows:

```
Item / Option   355-889-101  355-889-129  ...        the option code of each size
Type  Destination  Transport Mode  Contract No  Delivery  Ex-Factory Date  Total  Size       26 S   28 S  ...
Online  NEXT UK    Sea             KG8545774    1         02-Mar           1575   Quantity   39.9  121.8  ...
Item / Option   355-889-231 ...                       sizes 11 to 20 of the same delivery
Size            36 R   30 L  ...
Quantity        89.25  81.9  ...
```

One JSON line is written per delivery and size:

| Field           | Comes from                                                                                   |
|-----------------|----------------------------------------------------------------------------------------------|
| `po`            | `Contract No` (`KG8545774`)                                                                  |
| `type`          | `Type`, as written (`Online`, `Retail`)                                                      |
| `delivery_no`   | `Delivery` (`1`; null when blank)                                                            |
| `style`         | `Item Number` + `-` + `Item Description`: `355889-PULL ON BROWN BG`                          |
| `colour`        | taken from the `Item Description`: `PULL ON BROWN BG` is `Brown` (see below)                 |
| `size`          | the `Size` row (`26 S`)                                                                      |
| `item_option`   | the `Item / Option` code above the size (`355-889-101`; null when there is none)             |
| `delivery_date` | `Ex-Factory Date`                                                                            |
| `quantity`      | the `Quantity` row, as a whole number (see the rounding)                                     |

```json
{"po": "KG8545774", "type": "Online", "delivery_no": "1", "style": "355889-PULL ON BROWN BG", "colour": "Brown", "size": "26 S", "item_option": "355-889-101", "delivery_date": "2026-03-02", "quantity": 40}
```

Lines are in file order: the deliveries top down, the sizes of a delivery left to right (its first row, then the rows
below it). The sample `D05273_NSL Bangladesh_NXTB1373244 1.xlsx` gives 165 lines, 23,625 units, 7 styles, 9 POs and 11
deliveries: `PASS` with one warning, `QUANTITY_ROUNDED`.

**The unit is the delivery, not the item.** One item can have several deliveries, each with its own Type, Contract No,
Delivery, Ex-Factory Date and Total: item 355909 of the sample has Online KG8545787, then Retail KG8545790 delivery 1 and
delivery 2. A later page of the same item repeats the notes ("IMPORTANT POINTS ...") but not the Item Number: its
deliveries belong to the last Item Number above them.

**The other sheet.** The sample has a second sheet, `Sheet1`, a summary made by hand (with mistakes). It is never read:
only a sheet with the report's heading row is.

## The rounding

Next writes every quantity with decimals: the pieces ordered plus 5% (`39.9` is 38 x 1.05). The cells have the number
format `0`, so Excel shows them rounded (40), and the decimals of a delivery add up exactly to its Total (1,575).
Rounding each size on its own would miss the Total by 1 to 3 in 8 of the 11 deliveries of the sample. So the quantities
are rounded **per delivery**:

- each quantity is first read to 6 decimals (Excel keeps 121.8 as `121.80000000000001`);
- when the sizes add up to the Total as written (within 0.01), they are rounded with the largest remainder method: every
  size is rounded down, then the sizes with the largest decimals get one more until they add up to the Total. Of two
  with the same decimals the earlier one (in file order) gets it first; a size without decimals never gets one more, so
  whole numbers stay as they are. A Total with decimals is the target rounded half up (sizes adding up to 60.4 with a
  Total of 60.4 give 60), but the sizes are compared with it as written (sizes adding up to 1,575 do not fit a Total of
  1,575.4: `DELIVERY_TOTAL`);
- a delivery without a Total is rounded to its sum, rounded half up (warning `NOT_CHECKED`);
- when the sizes do not add up to the Total, each size is rounded half up on its own (`DELIVERY_TOTAL`).

"Half up" is how Excel shows a number: 136.5 is 137 (Python's `round()` would give 136). In the sample 14 of the 165
quantities are 1 off that, e.g. T19 (34 R) is 136.5 -> 136, so that the delivery adds up to 1,575. The warning
`QUANTITY_ROUNDED` says how many quantities had decimals, which deliveries were not rounded to their Total (no Total, or
`DELIVERY_TOTAL`), and names the cells that differ (10 of them, then "and N more").

## The colour

The report has no colour column: the colour is taken from the `Item Description` (`colour.py`).

- A colour word (BLACK, BROWN, KHAKI, STONE, NAVY, ECRU, INK, ... about 130 of them), with the words that go with it:
  modifiers right before it (LIGHT, DARK, MID, OFF, HEATHER ...: `Light Blue`, `Off White`; OXFORD before BLUE only:
  `Oxford Blue`, with a warning, as it may be blue Oxford cloth; `SHIRT OXFORD WHITE` is `White`),
  endings right after it (MARL, WASH, MIX: `Grey Marl`), and a second colour joined by `/`, `-`, `&`, `+` or AND
  (`Black/White`, `Navy & White`). A denim wash is a colour too: WASH right after a modifier (`Mid Wash`, `Dark Wash`,
  `Acid Wash`; `JEAN GREY ACID WASH` -> `Grey Acid Wash`). Such a run of words is one colour.
- Two colour words side by side (only a space between them) are one colour only when they are a known pair: `Navy
  Blue`, `Olive Green`, `Slate Blue`, `Charcoal Grey`, `Cherry Red`, `Stone Beige`, `Blue Black`, `Rose Gold` ... (about
  60 pairs, `ONE_COLOUR` in `colour.py`; also with an ending: `Navy Blue Marl`), a colour and a denim finish (`Dark Blue
  Rinse`), a colour and its wash (`Grey Acid Wash`), or a wash and a colour at the end of the description (`JEAN STONE
  WASH BLUE RX` is `Stone Wash Blue`). Else they are two colours, and the first is the garment's: `NAVY WHITE STRIPE TEE`
  is navy with white stripes, `TEE MUSTARD BLACK STRIPE` is mustard, `JEAN MID WASH ORANGE STITCH` is mid wash,
  `CARDIGAN NAVY PEARL BUTTON` is navy with pearl buttons.
- DENIM and CHAMBRAY are the fabric when a colour of the garment goes with them, side by side or at the end of the
  description: `BLACK DENIM JEAN`, `JACKET DENIM BLUE` and `DENIM JACKET BLACK` are `Black`, `Blue` and `Black`; alone
  they are the colour (`JEAN DENIM`); with a trim's colour they stay named (`DENIM JACKET CREAM BORG`: check it).
- A colour right before a trim word may be the colour of that trim:
  - a pattern or design (PRINT, STRIPE, CHECK, SPOT, FLORAL, LOGO, BADGE, POCKET, WAIST, LACE, SEQUIN, SKIN ...) or a
    fastening (ZIP, BUTTON, BUCKLE): the colour before it is mostly the garment's (`NAVY STRIPE TEE` is `Navy`, `BLUE ZIP
    HOODIE` is `Blue`); but a metal or pearl (GOLD, SILVER, PEARL, ROSE GOLD ...) before a fastening is the fastening's;
  - a part (COLLAR, CUFF, SLEEVE, HOOD, BELT, STRAP): the colour before it is the part's (`BLUE CHECK SHIRT NAVY
    COLLAR` is `Blue`); when it is the only colour, it is taken as the garment's (`JACKET KHAKI HOOD` is `Khaki`);
  - a trimming (PIPING, TAPE, STITCH, TOPSTITCH, BINDING, TIPPING, TRIM, TAB, LINING, FOIL ...): the colour before it is
    mostly the trimming's (in `NAVY PIPING PYJAMA` the pyjama may not be navy);
  - CONTRAST, CONTRASTING or TIPPED right after the colour make the trim after them a trimming (`POLO NAVY CONTRAST
    COLLAR`: the collar is navy, the polo may not be), and so are they with no trim word after them (`POLO NAVY TIPPED`);
    with another colour after them, that one is the trim's (`POLO NAVY CONTRAST WHITE COLLAR` is `Navy`).
- The colour is the last colour that is the garment's (no trim word after it, not the second of two colours side by
  side); when there is none, the last one before a pattern, design or fastening, then before a part, else the last
  one. Whole words only: BLACKOUT is not BLACK. Accents do not count when the words are looked up (ÉCRU is ECRU), and
  the colour keeps them (`Écru`).
- Warning `COLOUR_UNCLEAR` (check it) when the description names other colours too (`WHITE SPOT DRESS NAVY` is `Navy`,
  `TEE MUSTARD BLACK STRIPE` is `Mustard`), or when the colour may be a trimming's or a metal fastening's (`NAVY PIPING
  PYJAMA`, `GOLD BUTTON BLAZER`). A metal or pearl fastening or trimming leaves no doubt about the other colours
  (`GOLD BUCKLE BELT TAN` is `Tan`, `CARDIGAN NAVY PEARL BUTTON` is `Navy`: no warning).
- None: the last word, after the codes at the end are left out (a word of at most 2 characters, one with a digit, or a
  fit or size code: `BG`, `RX`, `2PK`, `TAL`, `REG`, `PET`, `XXL`; `PULL ON CLOUD BG 2PK` -> `Cloud`, `PULL ON CLOUD
  TAL` -> `Cloud`; `TEE BLK` -> `Blk`), warning `COLOUR_GUESSED`. A description without any word (`---`) gives no colour
  (null), with the same warning.
- Written in title case, also after `/` or `-`: `Brown`, `Light Blue`, `Black/White`, `Off-White`; AND between two
  colours is written `&` (`NAVY AND WHITE` -> `Navy & White`).

## Finding things in the sheet

Nothing is read from fixed cells: rows are found by their labels, columns by the heading row of each delivery (a later
heading row may have other columns).

- The report sheet is the first sheet (visible sheets first) with a heading row: `Type`, `Contract No`,
  `Ex-Factory Date` and `Size` in one row. The column of `Size` is the label column; the sizes are the cells right of it.
- `Supplier:` and `Booking Ref:` above the first item give `supplier` and `booking_ref` (null when missing).
- `Item Number` starts an item; `Item Description` gives its description (the value is the first cell right of the
  label). `Manufacturer Style No` and `Fabric Contract No` are not used.
- `Item / Option` rows give the codes for the next `Size` row or heading row; `Size` rows give the sizes for the next
  `Quantity` row, by column.
- A `Quantity` row with something in the Type, Contract No, Delivery, Ex-Factory Date or Total column starts a delivery
  of the current item; so does the first `Quantity` row below a heading row, even when those cells are blank. Any other
  `Quantity` row adds the sizes of the `Size` row right above it to the current delivery.
- Nothing may be lost unseen: a row that is not read although it may be a `Quantity` row (its label is not `Quantity`,
  or no heading row is above it), a heading row or `Size` row whose sizes no `Quantity` row takes, `Item / Option` codes
  without sizes below them, a delivery read against the sizes of another one, and an `Item Number` without any delivery
  are errors (see the checks). Where no `Quantity` row is due, a row with numbers right of the label column is such a
  lost row only when it also holds two of a Total (a number), an Ex-Factory Date (a date), and a Type with a Contract
  No: the first row of a delivery holds all three. Other rows below a delivery (a page number, a totals row with the
  sizes added up and the Total, a print date, a signature line, notes) do not matter; their numbers right of the label
  column give a warning (`STRAY_NUMBERS`).

**Big sheets.** A sheet is read as one block from its first to its last cell with a value, and python-calamine
allocates that block in one piece: a value in A1 and a stray one in XFD1048576 would ask for 550 GB, and the process
dies (no Python error is raised). So every sheet of an .xlsx is measured from its XML before python-calamine reads it
(`excel.py`), and a sheet of more than 2,000,000 cells (rows x columns from A1 up to its last value; a Next report is
some 200 x 21) is not read: the error names the cell that reaches that far. A sheet with more than 32 MB of data is not
read either (the error gives its size). The measure follows python-calamine (calamine 0.38):

- the sheet's part is found as calamine finds it: `_rels/.rels` names the workbook part, whose relationships name the
  part of each sheet (ids and targets as written, any `*:id` attribute, ZIP entries in any case);
- the part is inflated here and its bytes counted and checked against the ZIP's headers (size, CRC): a header that lies
  about the size is not trusted;
- it is read with expat, a real XML parser (one pass, however the file is written), and its cells are placed as calamine
  places them (a tab or a line break inside a tag, `>` in an attribute, `r="A1048576"` on a row: calamine reads them
  all). Only a cell with a `<v>` or an `<is>` counts: a format alone or a formula without its value does not.

What cannot be measured is not read at all (the error says "cannot be read safely"): a damaged or odd part, a ZIP with
other data in front of it (calamine finds it anyway), the parts of an .xlsb or .ods in the same ZIP, XML nested more
than 100 deep, more than 64 MB of sheet data in one workbook. An old .xls is measured once calamine has read it, before
it becomes Python lists; an .xls with a workbook's ZIP archive inside is not read (calamine reads that archive when the
.xls itself cannot be read), but the theme that Excel 2007 and later keep in an .xls as a small ZIP is no such archive.

The measure covers the files of Excel and of other programs, and its error says what to do. It is no proof against a
file built on purpose: a ZIP archive in which Python's zipfile and calamine's ZIP reader find different parts (round 3
of the checks built one with 3 KB), or text that calamine copies into many cells. So the portal never reads an upload
with next_so in its own process: `next_so.isolated` runs `is_order_file` and `extract_orders` in a child Python process
(some 0.3 s to start). The child may commit at most 256 MB (the check) or 512 MB (the reading: a report of 69,300 lines
needs 185 MB), 1.5 GB for an old .xls (calamine reads its sheets whole before they can be measured; Excel's largest .xls
sheet takes some 1.2 GB, and the portal itself opens an .xls so too, as before Next), and must answer within 5 s (the
check) or 120 s (the reading); it ends itself when its time is up (faulthandler's watchdog), so it also ends when the
portal stops waiting for it. The check passes over a sheet of more than 8 MB of XML, or 16 MB in all, at once (a Next
report has some 0.2 MB; a file built to keep the check busy costs it nothing); the reading takes up to 32 / 64 MB. At most 3 children run at the same time; a caller waits at most 60 s for one (then `Busy`: the
portal answers BUSY, try again). A child sends at most 64 MB of report (a 22 KB file with a description of 5,000,000
characters made a report of 225 MB; 99,000 order lines with long descriptions make 34 MB). When the child dies,
runs out of memory or of time, or the Excel reader fails in it, the check says "no Next report" (as before Next was
added) and the reading raises `ReaderStopped` ("... is not read: the reader stopped while reading it (it ran out of
memory)."); the portal goes on. Every child without an answer is logged (logger `next_so.isolated`: exit code, seconds,
the end of its stderr), and so is a child that runs without its memory limit. A child that cannot be started, or fails
before it has the file (it cannot import next_so), is a fault of the setup, not of the file: `ChildError` (the reading:
the portal answers INTERNAL_ERROR; the check: no Next report, as for any failure, and the log says why). `is_order_file`
looks at .xlsx and .xls files only (the sheets of an .xlsb or .ods cannot be measured first), passes over a sheet that
cannot be read, and reads a sheet whole only when its first 80 rows have the `Item Number` label. `extract_orders`
passes over such a sheet too (the merchandiser's own sheet may be damaged) and says so (`SHEET_NOT_READ`: an error when
that sheet comes before the sheet that is read, which may then be an older copy of the report; else a warning); the
error names it when no sheet is a report.

## Setup and run

```powershell
..\.venv\Scripts\python -m pip install -r requirements-dev.txt
..\.venv\Scripts\python -m pip install -e .          # installs next_so + the next-so command
..\.venv\Scripts\next-so "D05273_NSL Bangladesh_NXTB1373244 1.xlsx"
```

Options: `-o FILE` (default `output/<file name>_orders.json`), `--stdout`, `--compact`, `--fail-on-check` (exit code 2
when the status is `CHECK FAILED`), `-q`, `--debug`, `--version`. Exit code 1 is an error (`ERROR: ...`). Also
`python -m next_so FILE`.

## The JSON

Keys: `status` (`PASS` or `CHECK FAILED`), `message`, `file`, `supplier`, `booking_ref`, `orders`, `totals` (`lines`,
`quantity`, `styles`, `pos`, `deliveries`, `colours`, `delivery_dates`, `undated_quantity`, `file_quantity`: the Totals
added up), `validation` (`note`, `file_quantity`, `order_quantity`, `not_used_quantity`, `failures`), `errors`, `warnings`,
`source` (`sheet`, `header_row`: the first heading row, `rows`: the Quantity rows read, `deliveries`, `hidden_rows`,
`columns`, `checked_with`: the Total column and the Totals added up), `schema_version`, `tool`, `generated_at`. An issue
has `code`, `sheet`, `row`, `cell`, `message`.

## Checks

Errors (`CHECK FAILED`; the lines are still made where they can be, with null for what is missing):

- `UNREAD_ROW`: a row that is not read although it may be a `Quantity` row whose label is blank or another word (`Qty`),
  or that has no heading row above it (a deleted heading row): where a `Quantity` row is due (the sizes of the heading
  row or `Size` row above it are not taken yet), a row with numbers right of the label column or a Contract No,
  Delivery, Ex-Factory Date or Total in the heading row's columns; anywhere else, only a row with quantities and two
  of: a Total (a number), an Ex-Factory Date (a date), a Type with a Contract No (the first row of a delivery has all
  three; a totals row or a dated footer has one). Its units are not used; the `Quantity` rows that go on with that
  delivery are not read either. (A label that shows an Excel error is `INVALID_VALUE`.)
- `SHEET_NOT_READ`: a sheet before the one that is read could not be read (a stray value far out, a damaged sheet): it
  may be the report, and the sheet read an older copy of it. (When the sheet comes after the one read: a warning.)
- `MISSING_QUANTITY_ROW`: a heading row or `Size` row whose sizes no `Quantity` row takes (a deleted `Quantity` row).
- `MISSING_HEADING`: `Item / Option` codes with no heading row or `Size` row below them (deleted rows), or a delivery
  without a heading row of its own that would be read against sizes that are not a heading row's (the `Size` row of the
  delivery above) or below such codes, or against the heading row of a delivery that is not right above it (rows that
  are not blank, such as the `Fabric Contract No` row, lie between them). Two deliveries under one heading row are still
  read (the second one, right below the first, takes the heading row's sizes).
- `MISSING_DELIVERY`: an `Item Number` without any delivery below it (unless one of the errors above already points into
  its rows).
- `MISSING_ITEM`: a delivery without an Item Number above it (or a blank one): no lines, its units are not used.
- `MISSING_DESCRIPTION`: an item without an Item Description: its lines have no style and no colour.
- `ITEM_MISMATCH`: the Item / Option codes of a delivery are of another item (`355-909-102` is of item 355909), as when the
  Item Number rows of a page were deleted; said once per delivery. The lines are made with the item above. Leading zeros
  do not count (`055-889-101` is of item 55889, whose 0 Excel drops in a number cell), and codes that are not digit
  groups joined by `-` are not checked.
- `OPTION_CONFLICT`: one Item / Option code with two sizes in an item. `SIZE_TWICE`: one size twice in a delivery.
- `LINE_TWICE`: the same line (every field but the quantity) more than once in the file, e.g. a delivery copied.
- `MISSING_PO`, `MISSING_TYPE`, `MISSING_DELIVERY_DATE`: a blank Contract No, Type or Ex-Factory Date.
- Dates: date cells, Excel date numbers, or texts (`02-Mar-2026`, `2026-03-02`, `2/3/2026`). Texts with numbers only are
  day first, unless one of the file can only be month first: then all of them are (warning `DATE_READ_MONTH_FIRST`). Both
  kinds in one file: a date that can be read either way (`3/4/2026`) is `DATE_ORDER`. No date: `INVALID_DATE`.
- `INVALID_NUMBER`: a quantity or a Total that is not a number from 0 to 1,000,000,000 (`1,200` and `12.5` are numbers;
  a bigger one is no quantity, and would not round); that size is not used. A delivery whose Total is no number gets
  this error only (not `NOT_CHECKED` as well): its sizes are rounded to their sum, rounded.
- `MISSING_SIZE`: a quantity without a size in its column (also a second Quantity row under one Size row); its units are
  not used. A size with a blank or 0 quantity gives no line.
- `INVALID_VALUE`: a used cell (also the Supplier and the Booking Ref) shows an Excel error (`#N/A`, `#REF!`): it counts
  as missing, without a second error.
- `NO_ORDER_LINES`: no delivery has a quantity.

Check failures (`validation.failures`, also `CHECK FAILED`):

- `DELIVERY_TOTAL`: the sizes of a delivery do not add up to its Total (each one is listed with its row, contract,
  delivery, the sizes added up and the Total).
- `FILE_TOTAL`: the order lines plus the units that could not be used do not add up to the Totals of the deliveries
  (apart from the differences in `DELIVERY_TOTAL` and the deliveries without a Total). It checks the reader's own
  bookkeeping, over the deliveries it read; a delivery that is not read at all is caught by the errors above
  (`UNREAD_ROW`, `MISSING_QUANTITY_ROW`, ...), not by this check.

The message shows `(Totals: N)` next to the units only when the lines of the deliveries that have a Total do not add up
to them (a delivery without a Total is not compared: `NOT_CHECKED`).

Warnings (`PASS` stays `PASS`): `QUANTITY_ROUNDED`, `COLOUR_GUESSED`, `COLOUR_UNCLEAR`, `MISSING_OPTION` (sizes without an
Item / Option code), `NOT_CHECKED` (a delivery without a Total), `MISSING_DELIVERY_NO` (a delivery without a Delivery
number while other deliveries of its contract have one: they may be told apart by it only; its lines have no delivery
number), `STRAY_NUMBERS` (numbers right of the label column in a row that is no `Quantity` row, below a delivery whose
sizes are taken: a page number, a totals row, a dated footer; a lost `Quantity` row there would also give
`DELIVERY_TOTAL`), `HIDDEN_ROWS` (hidden Quantity rows are read like the
others), `OTHER_SHEETS` (another sheet is a report too; the first one is read), `SHEET_NOT_READ` (a sheet after the
one that is read could not be read), `XLS_FILE` (an old .xls file does not tell hidden rows), `DATE_READ_MONTH_FIRST`.

## Python

```python
from next_so import extract_orders, is_order_file, isolated, to_json, InputFileError, NextError, UnreadableFile

report = extract_orders("D05273_NSL Bangladesh_NXTB1373244 1.xlsx")
report = extract_orders(data, name="upload.xlsx")      # bytes or a binary file; name: the file name in the report
is_order_file(data)                                    # True for a Next report; never raises
report = isolated.extract_orders(data, name="upload.xlsx")   # the same, in a process of its own (for uploads)
isolated.is_order_file(data, name="upload.xlsx")             # the same, in a process of its own; False for any
                                                             # failure but Busy (no child free within 60 s)
```

`extract_orders` raises `InputFileError` (a `NextError`) when the file cannot be read or is no Next report, and its
subclass `UnreadableFile` when no sheet can be read safely (a value far out, a damaged file: deleting it and saving the
file again in Excel helps); every other problem is in the report. `isolated.extract_orders` raises the same errors,
`isolated.ReaderStopped` (an `UnreadableFile`) when the file could not be read in the child process, `isolated.Busy` (a
`NextError`) when no child could be started within 60 s, and `isolated.ChildError` (a `RuntimeError`) for a fault of the
setup. `isolated.is_order_file` answers False for any failure but `Busy`. Read uploads from other people with
`isolated` (see Big sheets). `colour_from_description("PULL ON BROWN BG")` gives `("Brown", "found")`.

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```

`test_real_file.py` uses the sample file in this folder (read only; skipped when missing) and compares every line with
a second reading of the sheet. `helpers.py` writes small reports in the sample's layout (checked cell for cell against
the sample) for the other tests. `test_layout.py` deletes and renames rows (no delivery may vanish with `PASS`);
`test_limits.py` has the values far out in a sheet, also spelled otherwise or in a damaged ZIP (run in a process of their
own), numbers too big and codes of thousands of digits. `test_isolated.py` reads in a child process: the same report,
the same errors, a file whose ZIP makes calamine read another part than the one measured (it would stop pytest if it
were read in-process), a child that dies, takes too long, runs out of memory, panics, sends a report too big, cannot
start or cannot import next_so, and no child free (Busy).
