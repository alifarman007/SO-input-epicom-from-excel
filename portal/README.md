# so_portal: web page + API over the four extractors

A light local web portal and HTTP API. Upload a customer order Excel file and get the order lines
(style, colour, size, delivery date, quantity) as JSON, ready to be put into the ERP:

| Customer | File | Extractor |
|---|---|---|
| `amazon` | Order Commit file (sheet 'Vendor Central Excel Output'); .xlsx .xlsm .xlsb .xls .ods | [amazon/](../amazon/) `so_builder` + the ASIN master data |
| `dunnes` | Order Commit file (PO sheets + SKU sheet); .xlsx .xlsm | [dunnes/](../dunnes/) `dunnes_so` |
| `walmart` | AEX file (Store Summary + Pack Details sheets); .xlsx .xlsm | [walmart/](../walmart/) `walmart_so` |
| `uniqlo` | **two files**: Raw Material Order List Report (sheet 'ExcelOut(Color)') + Finished Goods Order List (sheet 'ExcelOut(PO)'); .xlsx .xlsm .xls | [uniqlo/](../uniqlo/) `uniqlo_so` |

On the page the user chooses the customer (there is no Auto-detect button); the API can still recognise
it from the sheet names (`customer=auto`). For Uniqlo the page takes both files, dropped together or one
after the other, and asks for the second one until it has it. The page shows the result and the JSON;
the API returns the same JSON. **Files are processed in memory and never saved**: nothing is kept
after the answer is sent. (While an upload over 1 MB is being received, the web framework buffers it
in a temporary file, which is deleted as soon as the request ends.)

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
closing the page would lose file numbers that were not copied or downloaded.

**Column filters.** Every column of the order lines (PO / Order plan / Source, Style, Colour, Size, dates,
Quantity, File no) has a filter button in its heading, as in Excel: it lists the column's values with their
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

**Walmart: days gap and delivery date.** The date in a Walmart AEX file is the **in-store date**, so the
page shows it as "In-store date" and the delivery date is empty at first. **Assign** opens a pop-up with
one row per in-store date of the selected lines: In store (read only), Days gap (80 to begin with; ▲ ▼,
the arrow keys, the mouse wheel or typing; 0 to 365) and Delivery date (= in-store date minus the days;
choosing it in the calendar sets the days). OK gives the lines the file number and the delivery date,
Cancel changes nothing. Lines that already have a delivery date open with their own days. **Remove file
no** takes the delivery date away too. In the page's JSON every Walmart line then has `"delivery_date"`
(`null` until it is assigned) with `"in_store_date"` right below it, and so have `totals` and `sources`.
The other customers have no pop-up. The 80 days are `DAYS_GAP` in `static/app.js`.

## Setup

From this folder (`portal/`), with the shared virtual environment one level up:

```powershell
..\.venv\Scripts\python -m pip install -r requirements.txt       # fastapi, uvicorn, python-multipart + the 4 extractors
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
| GET | `/api/customers` | 200: the customers, the file each sends, accepted extensions, `max_upload_mb` |
| POST | `/api/extract` | multipart/form-data: `file` (the workbook) + `file2` (Uniqlo only) + `customer` (optional) |
| GET | `/api/file-numbers` | `?customer=amazon` (or `?buyer=...`): 200 `{customer, buyer, count, file_numbers}`, the buyer's active file numbers from CIMS |

`customer`: `auto` (default; empty is auto too), `amazon`, `dunnes`, `walmart` or `uniqlo`; case and
spaces are ignored. It may also be a query parameter (`/api/extract?customer=walmart`); the form field wins.

`file2`: **Uniqlo only**, its second file. Uniqlo sends the Raw Material Order List Report and the
Finished Goods Order List; either one may be `file` (they are told apart by their sheets). The
customer is chosen or recognised from `file`, and `file2` must not belong to another customer.
A second file for a one-file customer is refused (BAD_REQUEST).

```powershell
curl.exe -F "file=@Dunnes_order_commit_file.xlsx" -F "customer=auto" http://127.0.0.1:8000/api/extract
curl.exe -F "file=@RawMaterialOrderListReport.xlsx" -F "file2=@FinishedGoodsOrderList.xls" -F "customer=uniqlo" http://127.0.0.1:8000/api/extract
```

```python
import httpx

with open("Dunnes_order_commit_file.xlsx", "rb") as f:
    r = httpx.post("http://127.0.0.1:8000/api/extract", files={"file": ("Dunnes_order_commit_file.xlsx", f)},
                   data={"customer": "auto"}, timeout=600)
body = r.json()
if r.status_code == 200 and body["status"] == "PASS":
    for line in body["orders"]:      # style, colour, size, delivery_date, quantity (+ po / source)
        print(line)
elif r.status_code == 200:           # CHECK FAILED: see body["errors"], body["validation"], body["warnings"]
    print("Do not import:", body["message"])
else:                                # the error envelope
    print(body["error"]["code"], body["error"]["message"], body["error"]["hint"])
```

### 200: the extraction ran

Three keys first, then every key of the extractor's report, unchanged and in its order:

```
customer           "amazon" | "dunnes" | "walmart" | "uniqlo"
customer_name      "Amazon" | "Dunnes Stores" | "Walmart" | "Uniqlo"
detected           true = recognised from the sheet names; false = chosen by the caller
status             "PASS" | "CHECK FAILED"
message            one sentence
file               the uploaded file name (Uniqlo: "<raw material file> + <finished goods file>", and
                   files.raw_material / files.finished_goods)
orders[]           {style, colour, size, delivery_date, quantity}  + po (Dunnes) / source (Walmart) /
                   order_plan_number (Uniqlo)
totals             lines, quantity, ... (per customer)
validation         the checks against the file's own totals
errors[], warnings[]
...                customer-specific keys (master, pos, sku, sources, styles, aex, ...)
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

`buyer=` sends another name instead (e.g. `GU`); the page has the same field (Buyer + Reload) and
remembers it per customer until the page is closed. Errors: `BAD_REQUEST` (neither customer nor
buyer, or a buyer name over 100 characters), `INVALID_CUSTOMER`, and `FILE_LIST_ERROR` (502) when the
service cannot be reached, does not answer within 20 s, refuses the request (e.g. HTTP 401: see
`SO_PORTAL_FILE_API_AUTH`), answers `statusCode` 1001, or answers something that is not a file list.
The page shows these in the File numbers card; the rest of the page keeps working.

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
| `INVALID_CUSTOMER` | 400 | `customer` is not auto / amazon / dunnes / walmart |
| `BAD_REQUEST` | 400 | the request cannot be read (malformed multipart, more than one file in a field or more than two in all, ...); a `file2` for a one-file customer |
| `FILE_TOO_LARGE` | 413 | a file larger than `SO_PORTAL_MAX_UPLOAD_MB` (the limit is per file; checked from Content-Length before reading, and while reading) |
| `NOT_EXCEL` | 415 | the bytes are not a spreadsheet (PDF, image, CSV/text, HTML, Word, ZIP, Excel's `~$` lock file, ...) |
| `ENCRYPTED_FILE` | 415 | the workbook is protected with a password |
| `UNSUPPORTED_FORMAT` | 415 | a real .xls / .xlsb / .ods for Dunnes or Walmart (they read .xlsx only); .xlsb / .ods for Uniqlo (.xlsx and .xls) |
| `CUSTOMER_NOT_DETECTED` | 422 | auto: no customer (or more than one) matches the sheet names |
| `WRONG_CUSTOMER` | 422 | the chosen customer does not match: the sheet names belong to another customer; or Uniqlo's `file2` belongs to another customer |
| `INVALID_FILE` | 422 | the workbook is damaged, or the extractor cannot use it (its message says why) |
| `MASTER_DATA_ERROR` | 503 | the Amazon master data cannot be loaded (a server-side problem) |
| `FILE_LIST_ERROR` | 502 | `/api/file-numbers` only: the CIMS file list service failed (see above) |
| `INTERNAL_ERROR` | 500 | an unexpected error; send the file and the error `id` to support |
| `NOT_FOUND` | 404 | unknown address |
| `METHOD_NOT_ALLOWED` | 405 | wrong method, e.g. GET /api/extract |

The file type is sniffed from the content, not the name. Steps of POST /api/extract: customer
value, file present, size, empty, file type, sheet names, customer, format, extraction.

### How the customer is recognised (sheet names only)

Sheet names are compared in lower case, with en/em dashes as `-` and single spaces.

- **Walmart**: a sheet "Store Summary".
- **Amazon**: a sheet "Vendor Central Excel Output" or "Vendor Central Feedback".
- **Dunnes**: a sheet whose name starts with "SKU", and at least one sheet whose name starts with a digit (a PO sheet, e.g. "87804- GRP").
- **Uniqlo**: a sheet "ExcelOut(Color)" (Raw Material Order List Report) or "ExcelOut(PO)" (Finished Goods Order List); spaces ignored.

Auto-detect needs exactly one match. A chosen customer is refused (WRONG_CUSTOMER) only when the
sheet names match another customer; when they match nobody, the chosen extractor still runs.

## Settings (environment variables)

| Variable | Default | Meaning |
|---|---|---|
| `SO_PORTAL_MAX_UPLOAD_MB` | `50` | largest file in MB (1 MB = 1,048,576 bytes); per file, so a Uniqlo upload can be twice this |
| `SO_PORTAL_AMAZON_MASTER` | `../amazon/data/masters` | the ASIN master data: a file, or a folder (every Excel file in it) |
| `SO_PORTAL_MAX_JOBS` | `2` | extractions running at the same time; other uploads wait their turn |
| `SO_PORTAL_FILE_API_URL` | the CIMS `GetBuyerWiseActiveFileList` address | where the file numbers come from |
| `SO_PORTAL_FILE_API_AUTH` | (none) | the credentials the CIMS service needs (it answers HTTP 401 without them) |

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
starts: Dunnes and Walmart work, Amazon uploads answer MASTER_DATA_ERROR and `/api/health` says
"degraded" with the reason.

## Logs

One line per upload: customer, file, bytes, result (PASS / CHECK FAILED / error code), lines,
units and time. One line per file number list: customer, buyer, result (OK / error code), count
and time. Unexpected errors are logged with their traceback and error id.

## Folders

```
src/so_portal/   app.py (routes, errors, middleware), customers.py (registry, master cache, run),
                 detect.py (file sniffing, customer detection), file_numbers.py (the CIMS file list),
                 config.py, cli.py, static/ (the page)
tests/           pytest; uses the sample files of the four customer folders (skipped when missing)
```

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```
