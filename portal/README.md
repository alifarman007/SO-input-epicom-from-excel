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

A wrong value stops the start with a message naming the variable. The Amazon master data is loaded
at start and reloaded automatically when its files change. If it cannot be loaded, the portal still
starts: Dunnes and Walmart work, Amazon uploads answer MASTER_DATA_ERROR and `/api/health` says
"degraded" with the reason.

## Logs

One line per upload: customer, file, bytes, result (PASS / CHECK FAILED / error code), lines,
units and time. Unexpected errors are logged with their traceback and error id.

## Folders

```
src/so_portal/   app.py (routes, errors, middleware), customers.py (registry, master cache, run),
                 detect.py (file sniffing, customer detection), config.py, cli.py, static/ (the page)
tests/           pytest; uses the sample files of the four customer folders (skipped when missing)
```

## Tests

```powershell
..\.venv\Scripts\python -m pytest -q
```
