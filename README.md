# SO Portal: customer order Excel → sales order lines

Every customer sends its orders in its own Excel format. **SO Portal** reads that file and gives back
clean sales order lines (style, colour, size, delivery date, quantity) as JSON or Excel, with checks
against the file's own totals. The lines are then ready to go into the ERP (Epicoms).

Supported customers: **Amazon, Dunnes Stores, Walmart, Uniqlo / GU, Quince, Dockers (Liverpool), Kiabi, Next, Academy, Kontoor**.

## Demo video

https://github.com/user-attachments/assets/1f6b31c0-a2a2-4b99-9cf1-4f7fcff2352a

▶ [Full quality (1080p)](promo/out/SO-Portal-promo.mp4) · [720p, smaller file](promo/out/SO-Portal-promo-readme.mp4) · [subtitles (.srt)](promo/out/SO-Portal-promo.srt)

---

## Contents

- [What it does](#what-it-does)
- [Requirements](#requirements)
- [Installation](#installation)
- [Running the portal](#running-the-portal)
- [Using the portal](#using-the-portal)
- [Command line (one customer, no web page)](#command-line-one-customer-no-web-page)
- [Settings](#settings)
- [Tests](#tests)
- [Project structure](#project-structure)
- [More documentation](#more-documentation)

## What it does

1. You choose the customer and drop its order Excel file on the page.
2. The portal reads the file and checks it: the lines found must add up to the totals in the file.
   The result is **PASS** (ready for the ERP) or **CHECK FAILED**, with the reasons listed.
3. You see every order line in a table with Excel-style column filters.
4. You give each line a **file number** (loaded from CIMS), and for Walmart you can work out the delivery date.
5. You copy or download the result as **JSON**, download it as **Excel**, or **Send to Epicoms**.
   A revised order becomes Version 2, 3, … and the page shows what changed.

The files are read in memory and never saved on the server.

| Customer | File it sends | Notes |
|---|---|---|
| Amazon | Order Commit file (Vendor Central) | uses the ASIN master data in `amazon/data/masters/` |
| Dunnes Stores | Order Commit file (PO sheets + SKU sheet) | |
| Walmart | AEX file (Store Summary + Pack Details) | in-store date − 80 days = delivery date (button on the page) |
| Uniqlo / GU | **two files**: Raw Material Order List + Finished Goods Order List | joined on Order Plan Number |
| Quince | Forecast file (no sizes) | you type the size ratio % on the page |
| Dockers | Liverpool order file (sheet EPIC) | other accounts are coming |
| Kiabi | Order Commit file of one style | you type the style number on the page (or put it in the file name) |
| Next | Contract Confirmation Report of one booking | nothing extra to type |
| Academy | Order Commit file (sheet Complex Pack Item Details) | pack and non-pack units are added up; nothing extra to type |
| Kontoor | **in two steps**: the master file (no sizes), 30 to 60 days later the PO files with the sizes | you choose the month and type the colour of the exception styles; send each step to Epicoms before the next file |

## Requirements

- **Windows 10/11** (the commands below use PowerShell; Linux and macOS work too, using `.venv/bin/` instead of `.venv\Scripts\`)
- **Python 3.11 or newer** (developed on Python 3.12)
- **Git**
- A web browser (Chrome, Edge or Firefox)

## Installation

```powershell
# 1. Get the code
git clone https://github.com/alifarman007/SO-input-epicom-from-excel.git
cd SO-input-epicom-from-excel

# 2. Create the shared virtual environment (one for the whole project)
python -m venv .venv

# 3. Install the portal; it installs the ten customer extractors too
cd portal
..\.venv\Scripts\python -m pip install --upgrade pip
..\.venv\Scripts\python -m pip install -r requirements.txt

# 4. (optional) Install the test tools
..\.venv\Scripts\python -m pip install -r requirements-dev.txt
```

If PowerShell refuses to run scripts, you don't need to activate the venv: the commands above call
`..\.venv\Scripts\python` directly.

## Running the portal

From the `portal` folder:

```powershell
..\.venv\Scripts\so-portal                  # http://127.0.0.1:8000  (this computer only)
..\.venv\Scripts\so-portal --port 8080      # another port
..\.venv\Scripts\so-portal --host 0.0.0.0   # reachable by other computers on the network
```

Then open **http://127.0.0.1:8000** in the browser. Stop the portal with **Ctrl+C**.

- Interactive API documentation: http://127.0.0.1:8000/docs
- Health check: http://127.0.0.1:8000/api/health

### Loading file numbers from CIMS

The file numbers come from the CIMS API, which needs credentials. Set them before you start the portal:

```powershell
$env:SO_PORTAL_FILE_API_AUTH = "Basic <your-credentials>"   # this window only
setx SO_PORTAL_FILE_API_AUTH "Basic <your-credentials>"    # saved for new windows
```

Without this setting the portal still works, but the File numbers card can't load the list.

## Using the portal

1. **Choose the customer** (Amazon, Dunnes Stores, Walmart, Uniqlo, Quince, Dockers, Kiabi, Next, Academy, Kontoor).
2. **Drop the Excel file** on the page (or click to choose). For Uniqlo, drop both files.
   - Quince: fill in the **Size ratio %** card and press **Calculate**.
   - Kiabi: type the **Style no.** (if it is not already in the file name).
   - Kontoor: drop the master file, click the **Month** and send the order (sizes empty). When a PO file comes, drop it
     here too: it fills in the sizes, and you send the order again as the next version.
3. Read the result: **PASS** or **CHECK FAILED**, the totals, and any warnings.
4. **Assign file numbers**: select lines (click, Shift+click, or the header box), choose a file number, press **Assign**.
5. Use the **column filters** (as in Excel) to find lines; **Download Excel** saves the lines shown.
6. **Copy JSON / Download JSON** for the ERP, or **Send to Epicoms**.

> **Send to Epicoms is in test mode.** Until the Epicoms APIs are connected, the portal keeps what is sent in
> `portal/data/epicoms-test/` (not in git). Delete that folder to start again from nothing.

Try it with the sample file `dunnes/data/input/Dunnes_order_commit_file.xlsx`.

### Using the API

```powershell
curl.exe -F "file=@Dunnes_order_commit_file.xlsx" -F "customer=auto" http://127.0.0.1:8000/api/extract
```

All endpoints, fields and error codes are listed in [portal/README.md](portal/README.md#api).

## Command line (one customer, no web page)

Each customer folder is also a command line tool that writes the JSON to `output/`:

```powershell
cd dunnes
..\.venv\Scripts\dunnes-so data\input\Dunnes_order_commit_file.xlsx
..\.venv\Scripts\dunnes-so --help
```

| Customer | Command |
|---|---|
| Amazon | `so-builder` |
| Dunnes | `dunnes-so` |
| Walmart | `walmart-so` |
| Uniqlo | `uniqlo-so` |
| Quince | `quince-so` |
| Dockers | `dockers-so` |
| Kiabi | `kiabi-so` |
| Next | `next-so` |
| Academy | `academy-so` |
| Kontoor | `kontoor-so` |
| Portal | `so-portal` |

## Settings

Set these as environment variables before you start the portal. Every one is optional.

| Variable | Default | Meaning |
|---|---|---|
| `SO_PORTAL_MAX_UPLOAD_MB` | `50` | largest file, in MB |
| `SO_PORTAL_AMAZON_MASTER` | `amazon/data/masters` | the Amazon ASIN master data (a file or a folder) |
| `SO_PORTAL_MAX_JOBS` | `2` | files processed at the same time |
| `SO_PORTAL_FILE_API_URL` | the CIMS file list address | where the file numbers come from |
| `SO_PORTAL_FILE_API_AUTH` | (none) | the CIMS credentials (never shown or logged) |
| `SO_PORTAL_EPICOMS_STORE` | `portal/data/epicoms-test` | Send to Epicoms, test mode: where sent orders are kept |
| `SO_PORTAL_KONTOOR_EXCEPTIONS` | `portal/data/kontoor-exceptions.json` | the Kontoor styles whose colour is typed by hand |

## Tests

Each folder has its own tests (pytest):

```powershell
cd portal
..\.venv\Scripts\python -m pytest -q
```

For a customer folder, install its test tools first, then run the tests in that folder:

```powershell
cd dunnes
..\.venv\Scripts\python -m pip install -r requirements-dev.txt
..\.venv\Scripts\python -m pytest -q
```

## Project structure

```
SO-input-epicom-from-excel/
├── portal/     web page + HTTP API over all ten customers (FastAPI)  ← start here
├── amazon/     Amazon extractor        (so_builder)
├── dunnes/     Dunnes Stores extractor (dunnes_so)
├── walmart/    Walmart extractor       (walmart_so)
├── uniqlo/     Uniqlo / GU extractor   (uniqlo_so)
├── quince/     Quince extractor        (quince_so)
├── dockers/    Dockers extractor       (dockers_so)
├── kiabi/      Kiabi extractor         (kiabi_so)
├── next/       Next extractor          (next_so)
├── academy/    Academy extractor       (academy_so)
├── kontoor/    Kontoor extractor       (kontoor_so)
├── promo/      the demo video: scenes, voiceover, screenshots, out/ (the MP4 files)
├── _archive/   older versions
└── .venv/      the shared Python environment (not in git)
```

Each customer folder is a self-contained Python package with its code (`src/`), sample files (`data/`)
and tests (`tests/`).

## More documentation

- [portal/README.md](portal/README.md): every portal feature, the API, error codes and logs
- Each customer folder's README covers its file format, its checks and its JSON:
  [amazon](amazon/) · [dunnes](dunnes/) · [walmart](walmart/) · [uniqlo](uniqlo/) · [quince](quince/) · [dockers](dockers/) · [kiabi](kiabi/) · [next](next/) · [academy](academy/) · [kontoor](kontoor/)
