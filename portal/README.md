# so_portal: web page + API over the ten extractors

A light local web portal and HTTP API. Upload a customer order Excel file and get the order lines
(style, colour, size, delivery date, quantity) as JSON, ready to be put into the ERP:

| Customer | File | Extractor |
|---|---|---|
| `amazon` | Order Commit file (sheet 'Vendor Central Excel Output'); .xlsx .xlsm .xlsb .xls .ods | [amazon/](../amazon/) `so_builder` + the ASIN master data |
| `dunnes` | Order Commit file (PO sheets + SKU sheet); .xlsx .xlsm | [dunnes/](../dunnes/) `dunnes_so` |
| `walmart` | AEX file (Store Summary + Pack Details sheets); .xlsx .xlsm | [walmart/](../walmart/) `walmart_so` |
| `uniqlo` | **two files**: Raw Material Order List Report (sheet 'ExcelOut(Color)') + Finished Goods Order List (sheet 'ExcelOut(PO)'); .xlsx .xlsm .xls | [uniqlo/](../uniqlo/) `uniqlo_so` |
| `quince` | Forecast file (sheet 'Detail'), **no sizes**: + the size ratio (% per size, field `size_ratio`); .xlsx .xlsm .xls | [quince/](../quince/) `quince_so` |
| `dockers` | Liverpool Order Commit file (sheet 'EPIC'), account `liverpool` (field `account`); .xlsx .xlsm .xls | [dockers/](../dockers/) `dockers_so` |
| `kiabi` | Order Commit file of one style, **no style number**: + the style no. (field `style`, or in the file name); .xlsx .xlsm .xls | [kiabi/](../kiabi/) `kiabi_so` |
| `next` | Contract Confirmation Report of one booking (sheet named after the supplier); .xlsx .xlsm .xls | [next/](../next/) `next_so` |
| `academy` | Order Commit file (sheet 'Complex Pack Item Details'); .xlsx .xlsm .xls | [academy/](../academy/) `academy_so` |
| `kontoor` | **in two steps**: the master file (a tab per month, field `tab`; no sizes), later the PO files with the sizes; .xlsx .xlsm .xls | [kontoor/](../kontoor/) `kontoor_so` |

On the page the user chooses the customer (there is no Auto-detect button); the API can still recognise
it from the sheet names (Kiabi, Next and Kontoor: from the headings; `customer=auto`). For Uniqlo the page takes both files, dropped together or one
after the other, and asks for the second one until it has it. The page shows the result and the JSON;
the API returns the same JSON. **Files are processed in memory and never saved**: nothing is kept
after the answer is sent. (While an upload over 1 MB is being received, the web framework buffers it
in a temporary file, which is deleted as soon as the request ends.) Only **Send to Epicoms** keeps something:
the order lines sent (not the file), see below.

**File numbers.** Every order line must belong to one of the buyer's file numbers (e.g. `EPVN-01867`).
This is done by hand on the page: the card "File numbers" above the order lines loads the buyer's
active file numbers from CIMS (through the portal server, see `GET /api/file-numbers`). The user selects
lines (click a line; Shift+click a range; the box in the table header selects every line the filter
shows, also the ones not on screen yet), chooses a file number (type a part of it, ↑ ↓ Enter) and
presses **Assign** (or Enter again). **Remove file no** takes it away; **Undo** reverses the last step.
The switch *All / Without file no / With file no* and the filter (it also searches the file numbers)
help to find the lines still open; a bar shows how many lines have one. The JSON tab, **Copy JSON** and
**Download JSON** give the report with `"file_no"` on every order line (`null` = not assigned yet).
Assignments live only in the page: the page asks before a new file, another customer, Run again or
closing the page would lose file numbers that were not copied or downloaded as JSON (Download Excel does not
count).

**Column filters.** Every column of the order lines (PO / Type / Delivery no. / Order plan / Source / Shipment, Style, Master style,
UPC, Colour, Size, Size group, Item / Option, dates, Quantity, File no) has a filter button in its heading, as in Excel: it lists the column's values with their
number of lines; **type** in its search box to find values (the values found are ticked), or **tick** the ones
to show. The table follows at once; **OK** (Enter, or a click outside) keeps the filter, **Cancel** (Escape)
puts back the one before. Each list only shows the values left by the other filters, the filter box and the
switch, so filters narrow down step by step. Numbers and dates are listed in order, sizes in size order
(XS, S, M, L, XL…), empty cells as "(Blanks)". The filters in use are listed above the table: × removes one,
**Clear all** removes all; a filtered column's heading is blue. "File numbers in use" shows the lines of one
file number through the File no filter. Filters only change what is shown: the JSON always has every line.
Keyboard: ↓ ↑ (Home, End, Page Up/Down) move through the values, Space ticks, Enter is OK, Escape is
Cancel. A click on a line while a filter is open only closes the filter (the line is not selected). While a
filter is open the table shows its first 100 lines (so each tick is quick on big files), the columns keep
their widths, and the list of filters in use is updated when it closes.

**Download Excel.** The button right of the line count, above the table, downloads the lines the table shows
as an Excel workbook (`{file}_orders.xlsx`), for every customer: all the lines that the filter box, the switch
and the column filters leave (with none, every line of the file), not only the rows drawn on screen; text
typed in the filter box just before counts too. One sheet "Order lines" with the table's columns (PO / Type / Delivery
no. / Order plan / Source / Shipment, Style, Master style, UPC, Colour, Size, Size group, Item / Option, In-store date,
Delivery date, Quantity, File no). An empty field is an
empty cell. Texts stay texts, exactly as in the file (a size "8", a PO "87804" or a UPC "198627125845" is not
turned into a number; Excel's green "number stored as text" marks are switched off), quantities are numbers
(1,260), dates are real Excel dates shown as yyyy-mm-dd; Source is written as the table writes it ("Store IS").
The heading row is frozen and has Excel's filter buttons. The file is made in the page itself (no server call,
no library; the browser packs it), so it comes at once: about 35 ms for Amazon's 10,234 lines. A very big
sheet (from 20,000 lines) is made 5,000 rows at a time and the button shows how far it is ("Preparing…
40%") while the page goes on answering. One press gives one file (a held Enter or a double-click gives no
second copy). It does not count as saving the file numbers: only the JSON (Copy JSON / Download JSON) is
for the ERP.

**Send to Epicoms: versions and changes.** When the order lines are on screen, the card **Epicoms** above them
says which version of the order this upload is and has the button **Send to Epicoms** (it sends the page's JSON:
the order lines with their file numbers). An order is known again by its customer (Dockers: and its account) and
its styles and orders: a style with its PO (Dunnes, Dockers, Next, Academy) or order plan number (Uniqlo), the style alone for
the others (Kontoor: see below). So when a customer revises an order (other quantities, a size more or less) and its file is uploaded
again, the card says **Version 2** (3, 4, …), names the version sent last (when, which file) and sums up what
changed: "2 quantity changed · 1 added · 1 removed · Units 6,109 → 6,139 (+30)". The tab **Changes since v1**
lists the lines that differ: Changed (the quantity of version 1, now, the difference), Added (a line that was
not there: a new size, colour, PO…) and Removed (a line of version 1 that is not in the file any more); the
switch shows one kind. A line is the same line when every field but the quantity is the same (PO / order plan /
source / shipment, style, UPC, colour, size, delivery date; Walmart: its in-store date, as its delivery date is worked
out on the page); case and spaces do not count. In the order lines a changed line has an amber bar at its
start, an added line a green one. The lines that are the same as in the version sent last get back the file
number they had then (Walmart: also the delivery date worked out then); only lines without one are filled,
and the File numbers card says how many. Lines without a file number can be sent (Send asks first), and so can
a version with no change (Send asks first too). Only a **PASS** result can be sent. After sending, the card
says "Sent to Epicoms as version 2 on …" and the page does not ask before a new file (nothing is lost);
file numbers changed after that can be sent once more (**Send again**, the next version). If another person
sent the same order meanwhile, Send answers that (VERSION_CONFLICT) and **Check again** compares the lines
with that newest version.

*Test mode.* Epicoms is not connected yet: its APIs (send a sales order; tell whether a style and order are
already in Epicoms) will be given later. Until then the portal server keeps what is sent, in its **test store**
(the folder `portal/data/epicoms-test`, setting `SO_PORTAL_EPICOMS_STORE`): one folder per sales order
(`<customer>/TEST-DUNNES-0001/`) with `so.json` (its styles and orders, one entry per version) and `v1.json`,
`v2.json`, … (each version as sent). The card shows "Test mode". Deleting the folder starts again from nothing.
When the APIs come, only the test store (`TestStore` in `epicoms.py`) is replaced; the page and the comparison
stay. (Kontoor's sizes are put into the version sent last, so the portal must still be able to read that version back.)

*To try it:* upload `dunnes/data/input/Dunnes_order_commit_file.xlsx` → Send to Epicoms (version 1) → upload
the same file again: Version 2, "No changes", every file number given back → upload a changed copy (change a
quantity in the Excel file and save it): Version 2 and its changes. Two changed copies are ready in
`portal/data/epicoms-demo/` (not in git): `Dunnes_order_commit_file (revised).xlsx` (2 quantities more) and
`Liverpool Size Breakdown Qty rework for CIMS Update (revised).xlsx` for Dockers (1 quantity changed, 1 size
added, 1 removed).

**Quince: the size ratio.** A Quince forecast file has the units of each style and colour (its last month
column, e.g. "May 27 (Units)"; Open POs + Req Receipts) and the Export Date (the delivery date), but no
sizes: Quince mails the size ratio (% per size). After the upload the page shows "Enter the size ratio"
and a card **Size ratio %**: one row per style with units (the style, its product name and units), a box
per size (XS, S, M, L, XL, XXL, XXXL: `ratio_sizes` of GET /api/customers) and the Total, which must be
100% (± 0.5, counted exactly on the decimals typed, as the server does). A row turns red when the cursor
leaves it with a wrong Total; the status line names the style and the reason. The row **All styles** fills a
column for every style. A row copied from the mail (or Excel) can be **pasted** into the first box: the
cells fill the boxes to the right, and several rows fill the styles below, as in Excel; a heading row of
size names (XS S M …) puts the values under those sizes, and blank lines or titles are skipped. ↑ ↓ move
between rows; Enter is Calculate. **Calculate** sends the file again with the ratio (`size_ratio`; the
result stays on screen, greyed out, meanwhile): the server splits each colour's units by its style's ratio
into whole units per size (the colour's total stays the same), and the order lines, file numbers and JSON
then work as for the other customers; the card stays above them with what was typed ("Calculate again"
after a change). A style left empty gets no lines (the result is CHECK FAILED with SIZE_RATIO_MISSING).
Run again sends the same ratio; a cancelled or failed Calculate goes back to the ratio before it. Another
Quince file keeps the percentages typed for its styles (a note asks to check them) but gets no lines until
Calculate; **Clear** empties every box. Calculate asks first when file numbers given on the page were not
copied or downloaded yet. On a narrow window the Style and Total columns stay in sight while the boxes scroll.

**Walmart: days gap and delivery date.** The date in a Walmart AEX file is the **in-store date**, so the
page shows it as "In-store date" and the delivery date is empty at first. **Assign** opens a pop-up with
one row per in-store date of the selected lines: In store (read only), Days gap (80 to begin with; ▲ ▼,
the arrow keys, the mouse wheel or typing; 0 to 365) and Delivery date (= in-store date minus the days;
choosing it in the calendar sets the days). OK gives the lines the file number and the delivery date,
Cancel changes nothing. Lines that already have a delivery date open with their own days. **Remove file
no** takes the delivery date away too. In the page's JSON every Walmart line then has `"delivery_date"`
(`null` until it is assigned) with `"in_store_date"` right below it, and so have `totals` and `sources`.
The other customers have no pop-up. The 80 days are `DAYS_GAP` in `static/app.js`.

**Dockers: the accounts.** Dockers styles are ordered by several accounts, and each account sends its own file.
Only **Liverpool** can be read now. When Dockers is chosen, a line under the customer row shows its accounts
(`accounts` of GET /api/customers; Liverpool is chosen at once) and, in a very small font, the ones that
are coming: IAC, RETRO, ORBICO, KARMA, BR and MODALUX (`accounts_coming`). The upload sends the field `account`
(`liverpool`). The order lines have PO, Style, UPC, Colour, Size, Delivery date and Quantity. A coming or
unknown account is refused (BAD_REQUEST).

**Kiabi: the style number.** A Kiabi file is the order of one style, but the style number is not in it.
When Kiabi is chosen, the upload card has the box **Style no.**: what is typed there is the style of every line of the
file. It can be typed before the file is chosen, or after it. Left empty, the style number in the file name is used, when
there is one (`FKS27SDBROD@EA1601.xlsx` → `FKS27SDBROD`: what comes after the @ is left out), and the box then shows it. A
file name without one: the page says "Type the style no." and reads the file on Enter (or **Read file**). Typing another
style while lines are on screen reads the file again with it, also on Enter or Read file; until then the lines keep the
style they have, and Send to Epicoms says so. The next file never gets the style of the file before it, nor one typed for a
file that was not read in the end (only the same file chosen again keeps its style); a style typed before the next file is
chosen is for that file. When the style typed is not the one in the file name, a warning says so (STYLE_NOT_AS_FILE_NAME). The
order lines have Shipment, Style, Colour, Size, Delivery date (FCR Negotiated Date) and Quantity.

*Kiabi's quantities.* The quantity of each size is the one in Purchase Plan Size Breakdown Qty; the quantity that counts is
**Supplier Confirmed Qty**, which the sizes of a row must add up to (CHECK FAILED when they do not, or when there are no
sizes). When the units of the lines and the confirmed units differ, the box "Supplier confirmed" shows the latter. A row with 0
confirmed is no order. The Supply Plan columns are not read. A file that was sorted, lost the first row of a shipment, or has
rows twice in Excel is CHECK FAILED too. See [kiabi/](../kiabi/) for the rules.

**Next: one booking, one line per size.** A Next file is the Contract Confirmation Report of one booking. Its style is
the Item Number and the Item Description side by side, e.g. `355889-PULL ON BROWN BG`, and the colour is taken from the
description (`Brown`). `po` is the Contract No, `type` is the Type (Online or Retail), `delivery_no` is the Delivery,
`size` comes from the Size rows, `item_option` is the Item / Option code of that size and `delivery_date` is the
Ex-Factory Date. One item can have several deliveries, each with its own type, Contract No and date. The file's
quantities have decimals (Excel shows them as whole numbers), so they are rounded to whole pieces in a way that makes
each delivery add up to its Total. The order lines have one line per delivery and size. On the page the table has the
columns Type and Delivery no. (after PO) and Item / Option (after Size), and the facts show the Booking ref, and
**Totals** (the deliveries' Totals added up) when the lines do not add up to them; when a delivery has no Total, neither
Totals nor "Checked with Total" is shown (the warning NOT_CHECKED says so). A row of a delivery that cannot be read (its
label changed, a heading row deleted) is an error, never a delivery lost in silence. See [next/](../next/) for the rules.

**Academy: pack and non-pack units together.** An Academy file has a row for every item that a PO orders on its own, and
one for every pack the item comes in. Both are real units, so an order line is the sum of all the rows of one PO, style, colour, size and
delivery date. The style is `VPN (Component)` (in a pack row, `VPN` is the number of the pack) and the quantity is
`Total Item Eaches` (in a pack row, `UOP QTY` is the number of packs). The sheet "Pivot" is never read. See
[academy/](../academy/) for the rules.

**Kontoor: one order in two steps.** Kontoor's master file has the style, the quantity and the delivery date (Target CRD),
but no sizes; those come 30 to 60 days later, in PO files. So the order is sent to Epicoms twice or more:

1. *The master file.* The page asks for the month (each month tab, e.g. "Oct Buy", is a sales order of its own; without it
   the API answers TAB_MISSING with the tabs) and shows one line per style with an empty size. **Send to Epicoms** sends it
   as version 1.
2. *The PO files, one by one.* Upload a PO file as it arrives: the portal finds its order (by style and CRD) in the version
   sent last, fills in the sizes of its styles and shows the whole order again. Send makes it version 2, 3, … The styles
   that are not in the file stay as they are. The same file again changes nothing; a PO that was revised replaces its lines.

The version sent last is the only place where the order is kept, so **each step must be sent before the next file is
uploaded**. The page asks when it was not. A PO file without a sent order is CHECK FAILED with NO_MASTER. When someone else
sent a version after a file was read, Send answers VERSION_CONFLICT and the button **Run again** reads the file on top of it.

The card above Epicoms says how many styles have their sizes ("13 of 36 styles have sizes · 23 to go", **Show them** filters
the table to the others) and has:

- **Colours to type in**: a box for each exception style (its colour is not the style number), with the PO's colour code as
  a reference. A typed colour is on all lines of the style and is kept by every later file. Send asks first when one is
  empty. Under **Exception styles** the list itself can be changed: a style that is added needs a colour, one that is taken
  out has its style number as colour. The list is kept on the server (`SO_PORTAL_KONTOOR_EXCEPTIONS`) and counts for every
  Kontoor file read after that.
- **Different from the master**: the styles whose PO quantity is not the master quantity. The PO quantity is used.
- **POs not used**: a PO with no matching style and CRD, a changed CRD, sizes that do not add up to its total, … with the
  reason. The other POs of the file are used.

In "Changes since v1" a style that got its sizes is one row ("Sizes filled in", "6 sizes"), and so is one with another colour
("Colour changed", "NAVY → RED"). A file number given to a style in step 1 goes to all its size lines in step 2. See
[kontoor/](../kontoor/) for the rules.

## Setup

From this folder (`portal/`), with the shared virtual environment one level up:

```powershell
..\.venv\Scripts\python -m pip install -r requirements.txt       # fastapi, uvicorn, python-multipart + the 10 extractors
..\.venv\Scripts\python -m pip install -r requirements-dev.txt   # + pytest, httpx, openpyxl (for the tests)
```

## Run

```powershell
..\.venv\Scripts\so-portal                  # http://127.0.0.1:8000 (this computer only)
..\.venv\Scripts\so-portal --port 8080      # another port
..\.venv\Scripts\so-portal --host 0.0.0.0   # reachable from the network
```

Open the printed address. Interactive API docs: `/docs` (and `/redoc`; they load their scripts
from the internet). `python -m so_portal` works too. Stop with Ctrl+C.

## API

| Method | Path | Answer |
|---|---|---|
| GET | `/api/health` | 200 always: `status` "ok", or "degraded" when the Amazon master data cannot be loaded |
| GET | `/api/customers` | 200: the customers, the file each sends, accepted extensions, `ratio_sizes` (Quince: the sizes of its size ratio, else null), `accounts` and `accounts_coming` (Dockers, else null), `needs_style` (true for Kiabi: send `style`), `two_steps` (true for Kontoor), `max_upload_mb` |
| POST | `/api/extract` | multipart/form-data: `file` (the workbook) + `file2` (Uniqlo only) + `size_ratio` (Quince only) + `account` (Dockers only) + `style` (Kiabi only) + `tab` (Kontoor only) + `customer` (optional) |
| GET | `/api/file-numbers` | `?customer=amazon` (or `?buyer=...`): 200 `{customer, buyer, count, file_numbers}`, the buyer's active file numbers from CIMS |
| POST | `/api/epicoms/check` | JSON `{customer, account, orders}`: 200 `{mode, found, so_id, version, previous, summary, changes, carry}`: the version this upload becomes and what changed since the version sent last |
| POST | `/api/epicoms/send` | JSON `{so_id, version, report}`: 200 `{status: "SENT", so_id, version, sent_at, …}`: Send to Epicoms (test mode: kept on the server) |
| GET, POST | `/api/kontoor/exceptions` | the Kontoor styles whose colour is typed by hand: 200 `{styles, expected, default}`; POST `{"styles": [...]}` keeps the whole list |

`customer`: `auto` (default; empty is auto too), `amazon`, `dunnes`, `walmart`, `uniqlo`, `quince`, `dockers`, `kiabi`, `next`, `academy` or `kontoor`;
case and spaces are ignored. It may also be a query parameter (`/api/extract?customer=walmart`); the form field wins.

`file2`: **Uniqlo only**, its second file. Uniqlo sends the Raw Material Order List Report and the
Finished Goods Order List; either one may be `file` (they are told apart by their sheets). The
customer is chosen or recognised from `file`, and `file2` must not belong to another customer.
A second file for a one-file customer is refused (BAD_REQUEST).

`size_ratio`: **Quince only** (its file has no sizes), the size ratio as JSON:
`{"*": {"XS": 10.3, "S": 29.5, "M": 32.2, "L": 19.5, "XL": 8.5, "XXL": 0, "XXXL": 0}}`. Keys are styles
(case and extra spaces ignored) or `"*"` for every style without its own; values are `{size: percent}`
(a number, or a text such as `"10.3%"`), adding up to 100 (± 0.5). Without it the answer has no order
lines (`CHECK FAILED`, error `SIZE_RATIO_MISSING`, the units per style in `styles`). A ratio that cannot be
used (not JSON, not a percentage, not 100 in all, a size twice) or a `size_ratio` sent for another
customer is refused (BAD_REQUEST). Ratios for styles not in the file are a warning (SIZE_RATIO_UNUSED).

`account`: **Dockers only**, whose file account to read. Empty or not sent: the default account, `liverpool`.
An id or a name (`liverpool`, `Liverpool`; case and spaces ignored) is used. An account that is coming (IAC,
RETRO, ORBICO, KARMA, BR, MODALUX) or unknown is refused (BAD_REQUEST, "account: ..."), and so is a
non-empty `account` sent for another customer.

`style`: **Kiabi only**, the style number of the file, e.g. `FKS27SDBROD` (used in capitals; what comes after an @ is left
out). Empty or not sent: the one in the file name; when that has none either, STYLE_MISSING. The answer has `style` (the one
used) and `style_in_file_name` (or null). A text that cannot be a style number (over 40 characters, no letter or digit), or a
`style` sent for another customer, is refused (BAD_REQUEST).

`tab`: **Kontoor only**, the month tab of its master file, e.g. `Oct Buy` (case and spaces ignored). A master file with one
month tab does not need it, a PO file has none (it is ignored there). Empty, not sent or not in the file: TAB_MISSING, and
the error answer has the month tabs in `tabs`: `[{"name": "Oct Buy", "title": "Carryover Buy - Oct (Season: Sum 27)",
"styles": 36, "quantity": 209400}, …]`. A `tab` sent for another customer is refused (BAD_REQUEST). A PO file is read on top
of the version sent last (`/api/epicoms/send`), so send the master's order first.

```powershell
curl.exe -F "file=@Dunnes_order_commit_file.xlsx" -F "customer=auto" http://127.0.0.1:8000/api/extract
curl.exe -F "file=@RawMaterialOrderListReport.xlsx" -F "file2=@FinishedGoodsOrderList.xls" -F "customer=uniqlo" http://127.0.0.1:8000/api/extract
curl.exe -F "file=@F1-- Forecast Epic 1202.xlsx" -F "customer=quince" -F "size_ratio={\"*\": {\"XS\": 10.3, \"S\": 29.5, \"M\": 32.2, \"L\": 19.5, \"XL\": 8.5}}" http://127.0.0.1:8000/api/extract
curl.exe -F "file=@order.xlsx" -F "customer=kiabi" -F "style=FKS27SDBROD" http://127.0.0.1:8000/api/extract
curl.exe -F "file=@master.xlsx" -F "customer=kontoor" -F "tab=Oct Buy" http://127.0.0.1:8000/api/extract
```

```python
import httpx

with open("Dunnes_order_commit_file.xlsx", "rb") as f:
    r = httpx.post("http://127.0.0.1:8000/api/extract", files={"file": ("Dunnes_order_commit_file.xlsx", f)},
                   data={"customer": "auto"}, timeout=600)
body = r.json()
if r.status_code == 200 and body["status"] == "PASS":
    for line in body["orders"]:      # style, colour, size, delivery_date, quantity (+ po / source / upc ...)
        print(line)
elif r.status_code == 200:           # CHECK FAILED: see body["errors"], body["validation"], body["warnings"]
    print("Do not import:", body["message"])
else:                                # the error envelope
    print(body["error"]["code"], body["error"]["message"], body["error"]["hint"])
```

### 200: the extraction ran

Three keys first, then every key of the extractor's report, unchanged and in its order:

```
customer           "amazon" | "dunnes" | "walmart" | "uniqlo" | "quince" | "dockers" | "kiabi" | "next" |
                   "academy" | "kontoor"
customer_name      "Amazon" | "Dunnes Stores" | "Walmart" | "Uniqlo" | "Quince" | "Dockers" | "Kiabi" | "Next" |
                   "Academy" | "Kontoor"
detected           true = recognised from the sheet names (Kiabi, Next, Kontoor: the headings); false = chosen by the caller
status             "PASS" | "CHECK FAILED"
message            one sentence
file               the uploaded file name (Uniqlo: "<raw material file> + <finished goods file>", and
                   files.raw_material / files.finished_goods)
account, account_name  Dockers only, right after file: "liverpool", "Liverpool"
style, style_in_file_name  Kiabi only, right after file: the style number used; the one in the file name, or null
supplier, booking_ref  Next only, right after file: the supplier and the booking ref, or null
kind, tab, title, based_on  Kontoor only, right after file: "master" or "po"; the month tab and its title; the version the
                   file was read on top of, {so_id, version}, or null
orders[]           {style, colour, size, delivery_date, quantity}  + po (Dunnes) / source (Walmart) /
                   order_plan_number (Uniqlo) / po + upc (Dockers) / shipment (Kiabi) / po + type + delivery_no +
                   item_option (Next) / po (Academy) / po + master_style + size_group (Kontoor: size and po are null until
                   a PO file fills them in, colour is null for a style whose colour is typed by hand)
totals             lines, quantity, ... (per customer; Quince also file_quantity, the units in the file; Kiabi also
                   confirmed_quantity, the Supplier Confirmed Qty; Next also deliveries, and file_quantity, the
                   Totals of its deliveries added up; Kontoor also sized_styles, unsized_styles, master_quantity and
                   difference, the units more or less than in the master file)
validation         the checks against the file's own totals
errors[], warnings[]
...                customer-specific keys (master, pos, sku, sources, styles, aex, not_used, ...)
schema_version, tool, generated_at
```

**Import into the ERP only when `status` is `"PASS"`.** "CHECK FAILED" means some lines may be
missing or wrong: see `errors`, `validation.failures` and `warnings`. `delivery_date` can be `null`
(often for Dunnes, whose file may have no date; some Walmart lines). Each extractor's README
describes its fields.

`/api/extract` itself never has file numbers: they are assigned on the page, whose JSON adds
`"file_no"` as the last key of every order line. **Walmart:** the `delivery_date` of `/api/extract` is the
in-store date of the file; only the page's JSON has the calculated delivery date (and `in_store_date`).

### GET /api/file-numbers: the buyer's active file numbers

```powershell
curl.exe "http://127.0.0.1:8000/api/file-numbers?customer=amazon"
curl.exe "http://127.0.0.1:8000/api/file-numbers?customer=uniqlo&buyer=GU"
```

```json
{"customer": "amazon", "buyer": "Amazon", "count": 2, "file_numbers": ["EPVN-01867", "EPVN-01868"]}
```

The portal server asks the CIMS service `GetBuyerWiseActiveFileList` (POST `{"buyer": "Amazon"}`,
success = `statusCode` 1002, failure = 1001 with `StatusMessage`) and returns its `fileNo` values,
each once, in the service's order. Nothing is saved. The buyer name sent for each customer:

| `customer` | buyer sent |
|---|---|
| `amazon` | Amazon |
| `dunnes` | Dunnes |
| `walmart` | Walmart |
| `uniqlo` | Uniqlo |
| `quince` | Quince |
| `dockers` | Dockers |
| `kiabi` | Kiabi |
| `next` | Next |
| `academy` | Academy |
| `kontoor` | Kontoor |

`buyer=` sends another name instead (e.g. `GU`); the page has the same field (Buyer + Reload) and
remembers it per customer until the page is closed. Errors: `BAD_REQUEST` (neither customer nor
buyer, or a buyer name over 100 characters), `INVALID_CUSTOMER`, and `FILE_LIST_ERROR` (502) when the
service cannot be reached, does not answer within 20 s, refuses the request (e.g. HTTP 401: see
`SO_PORTAL_FILE_API_AUTH`), answers `statusCode` 1001, or answers something that is not a file list.
The page shows these in the File numbers card; the rest of the page keeps working.

### POST /api/epicoms/check and /api/epicoms/send: versions of an order

Both take JSON (at most 64 MB). **check**: `{"customer": "dunnes", "account": null, "orders": [...]}`, the order
lines as the page has them (with `file_no`; Walmart with `in_store_date`; the lines of `/api/extract` work too).
Nothing is saved. The answer:

```
mode       "test" (the test store; Epicoms is not connected yet)
found      true when this order was sent before
so_id      the sales order ("TEST-DUNNES-0001") or null
version    the version this upload becomes when it is sent: 1 for a new order, else the last version sent + 1
previous   {version, sent_at, file, lines, quantity} of the version sent last, or null
summary    {lines_before, lines_after, unchanged, changed, added, removed, quantity_before, quantity_after, difference}
changes[]  {change: "changed" | "added" | "removed", key: the line's fields but the quantity, lines: its indexes in
           orders ([] when removed), quantity_before, quantity_after, difference, file_no_before}
           Kontoor also "sized" (a style got its sizes: lines = its size lines, the quantities of the whole style) and
           "coloured" (colour_before, colour_after; no quantities), with `sized` and `coloured` in the summary
carry[]    per line of orders: {file_no, delivery_date} of the same line in the version sent last (delivery_date:
           Walmart, worked out on the page), or null
```

The same order = the same customer (and Dockers account) and at least one of the same (PO or order plan number,
style) pairs as the version sent last of a sales order; when several share some, the one that shares the most
(then the one sent last). The same line = the same fields except `quantity` and `file_no` (Walmart: `in_store_date`
instead of the delivery date worked out on the page), as text: case, spaces and empty fields do not count.

**Kontoor** also sends `based_on`, `tab` and `title` of its report with the check. The order is the one in `based_on`; a
master file read before anything was sent has null, and is a new order. When another version was sent since (`based_on` is
not the version sent last, or the month was sent meanwhile), check and send answer 409 VERSION_CONFLICT: read the file again
(`/api/extract`), so that nothing sent in between is lost. After a send, `based_on` of the page's JSON is the version sent.

**send**: `{"so_id": null, "version": 1, "report": {...the page's JSON...}}`: `so_id` and `version` as the check
said (null and 1 for a new order); `report` must have `status` "PASS" and order lines. The answer:
`{"status": "SENT", "mode": "test", "customer", "account", "so_id", "version", "sent_at", "file", "lines",
"quantity", "message"}`. When the store is no longer what the check said (another upload of the order was sent
meanwhile, or the store was cleared): 409 VERSION_CONFLICT; check again.

```powershell
curl.exe -H "Content-Type: application/json" -d "{\"customer\": \"dunnes\", \"orders\": []}" http://127.0.0.1:8000/api/epicoms/check
```

### Errors

Every other answer (also 404, 405 and 500) is one envelope:

```json
{"status": "ERROR",
 "error": {"code": "WRONG_CUSTOMER", "message": "This file looks like a Walmart AEX file, but Amazon was chosen.",
           "hint": "Choose Walmart and upload it again.", "id": null},
 "customer": "amazon", "file": "FL 2517 - WA CARGO SKIRT.xlsx"}
```

`customer` / `file` are what was known when it failed, else `null`. `id` is set only for
INTERNAL_ERROR: the same id is in the server log, next to the traceback.

| Code | HTTP | When |
|---|---|---|
| `NO_FILE` | 400 | no `file` part, not a multipart request, text instead of a file, or an empty file name; Uniqlo with only one file |
| `EMPTY_FILE` | 400 | the file has 0 bytes |
| `INVALID_CUSTOMER` | 400 | `customer` is not auto / amazon / dunnes / walmart / uniqlo / quince / dockers / kiabi / next / academy / kontoor |
| `STYLE_MISSING` | 400 | Kiabi: no `style` was sent, and the file name does not have the style number either |
| `TAB_MISSING` | 400 | Kontoor: the master file has several month tabs and no `tab` was sent, or it has no such tab; `tabs` in the answer lists them |
| `BAD_REQUEST` | 400 | the request cannot be read (malformed multipart, more than one file in a field or more than two in all, ...); a `file2` for a one-file customer; a `size_ratio` that cannot be used, or sent for a customer other than Quince; an `account` that is coming or unknown, or sent for a customer other than Dockers; a `style` that cannot be a style number, or sent for a customer other than Kiabi; a `tab` sent for a customer other than Kontoor; `/api/epicoms/*` and `/api/kontoor/exceptions`: a body that is not JSON or not as described |
| `FILE_TOO_LARGE` | 413 | a file larger than `SO_PORTAL_MAX_UPLOAD_MB` (the limit is per file; checked from Content-Length before reading, and while reading) |
| `NOT_EXCEL` | 415 | the bytes are not a spreadsheet (PDF, image, CSV/text, HTML, Word, ZIP, Excel's `~$` lock file, ...) |
| `ENCRYPTED_FILE` | 415 | the workbook is protected with a password |
| `UNSUPPORTED_FORMAT` | 415 | a real .xls / .xlsb / .ods for Dunnes or Walmart (they read .xlsx only); .xlsb / .ods for Uniqlo, Quince, Dockers, Kiabi, Next, Academy or Kontoor (.xlsx and .xls) |
| `CUSTOMER_NOT_DETECTED` | 422 | auto: no customer (or more than one) matches the sheet names (Kiabi, Next, Kontoor: the headings) |
| `WRONG_CUSTOMER` | 422 | the chosen customer does not match: the sheet names (Kiabi, Next, Kontoor: the headings) belong to another customer; or Uniqlo's `file2` belongs to another customer |
| `INVALID_FILE` | 422 | the workbook is damaged, or the extractor cannot use it (its message says why) |
| `MASTER_DATA_ERROR` | 503 | the Amazon master data cannot be loaded (a server-side problem) |
| `BUSY` | 503 | no process to check whether the file is Next's (auto, Quince, Dockers, or a customer whose sheet names are not found), or to read a Next file, was free within 60 s: other uploads are being read; upload it again in a minute |
| `FILE_LIST_ERROR` | 502 | `/api/file-numbers` only: the CIMS file list service failed (see above) |
| `VERSION_CONFLICT` | 409 | `/api/epicoms/send`: the order was sent meanwhile (another version) or the test store was cleared; check again (Kontoor, also `/api/epicoms/check`: read the file again) |
| `NOT_SENDABLE` | 422 | `/api/epicoms/send`: the result is not PASS, or has no order lines |
| `REQUEST_TOO_LARGE` | 413 | `/api/epicoms/*`: a request over 64 MB |
| `EPICOMS_ERROR` | 503 | `/api/epicoms/*`: the Epicoms test store cannot be read or written (see `SO_PORTAL_EPICOMS_STORE`); for Kontoor also `/api/extract`, which reads the version sent last |
| `EXCEPTIONS_ERROR` | 503 | the list of Kontoor exception styles cannot be read or written (see `SO_PORTAL_KONTOOR_EXCEPTIONS`) |
| `INTERNAL_ERROR` | 500 | an unexpected error; send the file and the error `id` to support |
| `NOT_FOUND` | 404 | unknown address |
| `METHOD_NOT_ALLOWED` | 405 | wrong method, e.g. GET /api/extract |

The file type is sniffed from the content, not the name. Steps of POST /api/extract: customer
value, file present, size, empty, file type, sheet names, customer, format, extraction.

### How the customer is recognised (from the sheet names)

Sheet names are compared in lower case, with en/em dashes as `-` and single spaces.

- **Walmart**: a sheet "Store Summary".
- **Amazon**: a sheet "Vendor Central Excel Output" or "Vendor Central Feedback".
- **Dunnes**: a sheet whose name starts with "SKU", and at least one sheet whose name starts with a digit (a PO sheet, e.g. "87804- GRP").
- **Uniqlo**: a sheet "ExcelOut(Color)" (Raw Material Order List Report) or "ExcelOut(PO)" (Finished Goods Order List); spaces ignored.
- **Academy**: a sheet "Complex Pack Item Details". (An Academy file whose sheet was renamed is read when Academy is chosen.)
- **Quince**: a sheet "Detail" (the forecast export).
- **Dockers**: a sheet "EPIC" (the Liverpool order file; "EPIC (2)" and "EPIC (3)" are old copies and do not count).
- **Kiabi**: a sheet "Sheet" (as many exports have), but only when no other customer matches and the headings are Kiabi's
  (Shipment, Colorway, Purchase Plan Size Breakdown Qty, Supplier Confirmed Qty, FCR Negotiated Date): with Next, the only cases where cells are looked at (not
  in a file over 5 MB). A Kiabi file whose sheet was renamed is read when Kiabi is chosen.
- **Next**: its sheet is named after the supplier (e.g. "D05273 NSL Bangladesh"), so no sheet name tells it. When no other
  customer matches (and Kiabi does not either), or only Quince's "Detail" or Dockers' "EPIC" does, an .xlsx or .xls of at
  most 5 MB is opened and its headings decide: a heading row with Type, Contract No, Ex-Factory Date and Size, and an
  Item Number label in the first 80 rows of the same sheet. For auto they win over "Detail" and "EPIC": a Next report
  with such an extra sheet stays Next's. Quince or Dockers can still be chosen (a Dockers file with a copy of a Next
  report in it is read as Dockers when Dockers is chosen). A sheet is only read whole when its first 80 rows have the
  Item Number label, and not when its cells reach too far (a value in A1 and a stray one in XFD1048576 would make
  python-calamine ask for 550 GB and stop its process). Next's check and Next's reading run in a Python process of
  their own (`next_so.isolated`, some 0.3 s each): what the file holds, even a file built to get past the measure, can
  only stop that process. Then the check says "no Next file" (as before Next was added, whatever customer was chosen),
  and reading it as Next gives INVALID_FILE ("... is not read: the reader stopped while reading it ...", with the hint
  to delete stray values and save the file again in Excel, as .xlsx; a report over 64 MB: the hint to check for a far
  too long text or to send the report in parts). The check is left out when its answer cannot
  change the outcome: when the chosen customer's sheet names are found (a Quince or Dockers file with Quince or Dockers
  chosen), or when Next is chosen and no customer's sheet names are found; a Next upload then starts one process (the
  reading), a Quince or Dockers upload none. At most 3 such processes run at the same time, at most 2 of them checks (a
  check waits in the event loop, holding no worker thread): an upload waits at most 60 s, then BUSY (503). (The sheet names of every upload, and Kiabi's check, are still read in the portal's
  own process, as before Next was added.) See [next/](../next/), "Big sheets".
- **Kontoor**: when no other customer matches (or only Quince's "Detail" or Dockers' "EPIC" does) and a sheet is named after
  a month's buy ("Oct Buy") or as an export names it ("Sheet1"), a file of at most 15 MB is opened: a master file has a tab
  with the headings Style, Buy Request Qty and Target CRD, a PO file a tab with a "PO : " line and the size table. For auto
  they win over "Detail" and "EPIC", as Next's do. A Kontoor file with other sheet names is read when Kontoor is chosen.

The sheet names of Quince ("Detail") and Dockers ("EPIC") are common, so each counts only when Amazon, Dunnes, Walmart, Uniqlo and Academy do not match. When Next's or Kontoor's headings are found too, auto picks Next or Kontoor, and Quince or Dockers can still be chosen. Otherwise a workbook with both "Detail" and "EPIC" fits two customers (CUSTOMER_NOT_DETECTED: choose one).

Auto-detect needs exactly one match (or Next's or Kontoor's headings next to "Detail" / "EPIC"). A chosen customer is refused (WRONG_CUSTOMER) only when the
sheet names (Kiabi, Next, Kontoor: the headings) match another customer; when they match nobody, the chosen extractor still runs.

## Settings (environment variables)

| Variable | Default | Meaning |
|---|---|---|
| `SO_PORTAL_MAX_UPLOAD_MB` | `50` | largest file in MB (1 MB = 1,048,576 bytes); per file, so a Uniqlo upload can be twice this |
| `SO_PORTAL_AMAZON_MASTER` | `../amazon/data/masters` | the ASIN master data: a file, or a folder (every Excel file in it) |
| `SO_PORTAL_MAX_JOBS` | `2` | extractions running at the same time; other uploads wait their turn |
| `SO_PORTAL_FILE_API_URL` | the CIMS `GetBuyerWiseActiveFileList` address | where the file numbers come from |
| `SO_PORTAL_FILE_API_AUTH` | (none) | the credentials the CIMS service needs (it answers HTTP 401 without them) |
| `SO_PORTAL_EPICOMS_STORE` | `portal/data/epicoms-test` | Send to Epicoms, test mode: the folder where what is sent is kept |
| `SO_PORTAL_KONTOOR_EXCEPTIONS` | `portal/data/kontoor-exceptions.json` | the Kontoor styles whose colour is typed by hand (made when the list is changed on the page) |

`SO_PORTAL_FILE_API_AUTH` is what Postman sends in its Authorization tab. In Postman click **Code**
(top right), choose cURL, and copy the value of the `Authorization` header, e.g. `Basic dXNlcjpwYXNz`
or `Bearer eyJ…`. A whole header line works too (`Authorization: Basic …`, or `X-Api-Key: …` for a
key in another header). It stays on the server: it is never sent to the page, shown or logged.

```powershell
$env:SO_PORTAL_FILE_API_AUTH = "Basic dXNlcjpwYXNz"     # this window only; then start so-portal
setx SO_PORTAL_FILE_API_AUTH "Basic dXNlcjpwYXNz"      # kept for new windows
```

A wrong value stops the start with a message naming the variable. The Amazon master data is loaded
at start and reloaded automatically when its files change. If it cannot be loaded, the portal still
starts: the other customers work, Amazon uploads answer MASTER_DATA_ERROR and `/api/health` says
"degraded" with the reason.

## Logs

One line per upload: customer, file, bytes, result (PASS / CHECK FAILED / error code), lines,
units and time. One line per file number list: customer, buyer, result (OK / error code), count
and time. One line per Epicoms check (customer, sales order, version, changed / added / removed) and per send
(sales order, version, lines, units, result). Unexpected errors are logged with their traceback and error id.

## Folders

```
src/so_portal/   app.py (routes, errors, middleware), customers.py (registry, master cache, run),
                 detect.py (file sniffing, customer detection), file_numbers.py (the CIMS file list),
                 epicoms.py (Send to Epicoms: versions, changes, the test store), kontoor.py (Kontoor: a file read on top
                 of the version sent last; the exception styles), files.py (JSON files), config.py, cli.py,
                 static/ (the page)
data/            not in git: epicoms-test/ (the Epicoms test store), epicoms-demo/ (changed copies to try it),
                 kontoor-exceptions.json (once the list was changed)
tests/           pytest; uses the sample files of the ten customer folders (skipped when missing)
```

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```
