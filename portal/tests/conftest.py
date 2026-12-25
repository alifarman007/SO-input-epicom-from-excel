"""Shared test data: the sample files (a test is skipped when one is missing), small synthetic
workbooks built with openpyxl, and test clients. Import the helpers with ``from conftest import ...``."""

from __future__ import annotations

import io
import os
import zipfile
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable, Iterator

import openpyxl
import pytest
from fastapi.testclient import TestClient

from so_portal.app import create_app
from so_portal.config import Settings

ROOT = Path(__file__).resolve().parents[2]
STATIC = ROOT / "portal" / "src" / "so_portal" / "static"
AMAZON_ORDER = ROOT / "amazon" / "data" / "input" / "EPJ56-Nov_25_2026_1_2_1.xlsx"
AMAZON_MASTER_FILE = ROOT / "amazon" / "data" / "masters" / "Amazon ASIN Master Data 12-10.xlsx"
DUNNES_ORDER = ROOT / "dunnes" / "data" / "input" / "Dunnes_order_commit_file.xlsx"
WALMART_3250 = ROOT / "walmart" / "input" / ("FL 3250-WN CORE DENIM SHORT - 10105330 - EPIC DESIGNERS LTD "
                                             "10 27 2026 Final.xlsx")
WALMART_2517 = ROOT / "walmart" / "input" / "FL 2517 - WA CARGO SKIRT - EPIC DESIGNERS LTD 6 23 2026.xlsx"
WALMART_LOCK = WALMART_3250.with_name("~$" + WALMART_3250.name)
UNIQLO_RM = ROOT / "uniqlo" / "data" / "input" / "RawMaterialOrderListReport - 2026-12-10T132345.195 1.xlsx"
UNIQLO_FG = ROOT / "uniqlo" / "data" / "input" / "FinishedGoodsOrderList (97) 1.xls"     # a real BIFF .xls
QUINCE_FILE = ROOT / "quince" / "data" / "input" / "F1-- Forecast Epic 1202.xlsx"
DOCKERS_FILE = ROOT / "dockers" / "liverpool" / "Liverpool Size Breakdown Qty rework for CIMS Update.xlsx"
KIABI_FKS27 = ROOT / "kiabi" / "FKS27SDBROD@EA1601.xlsx"
KIABI_FSW26 = ROOT / "kiabi" / "FSW26PBAGGY.xlsx"
NEXT_FILE = ROOT / "next" / "D05273_NSL Bangladesh_NXTB1373244 1.xlsx"
ACADEMY_FILE = ROOT / "academy" / ("EPIC GARMENTS DWC LLC_MAG W_F27_12-22-27 (to central team 12-23-26) "
                                   "1_Stage1-Initial.xlsx")
KONTOOR_MASTER = ROOT / "kontoor" / "(Epic) Carryover master file fm SU27.xlsx"
KONTOOR_2507 = ROOT / "kontoor" / "PODetail_12-03-053331 - 2507.xls"         # real BIFF .xls files
KONTOOR_2506 = ROOT / "kontoor" / "PODetail_11-22-070250 - 2506.xls"

COMMIT_SHEET = "Vendor Central Excel Output"
COMMIT_HEADER = ["C-ASIN", "Model number", "Requested Quantity", "Ex-Factory Date"]
MASTER_HEADER = ["Model number", "Color Name", "Size", "C-ASIN"]
MASTER_ROWS = [["ST100", "Black", "M", "B0TEST0001"], ["ST100", "Black", "L", "B0TEST0002"],
               ["ST200", "Navy", "S", "B0TEST0003"]]
DAY = datetime(2027, 1, 5)
OLE2 = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"


def sample(path: Path) -> Path:
    """The sample file, or skip the test when it is not there."""
    if not path.is_file():
        pytest.skip(f"sample file missing: {path}")
    return path


def workbook(sheets: dict[str, list[list[Any]]]) -> bytes:
    """An .xlsx with these sheets (name -> rows), as bytes."""
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, rows in sheets.items():
        sheet = wb.create_sheet(name)
        for row in rows:
            sheet.append(row)
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def zip_bytes(entries: dict[str, str]) -> bytes:
    """A ZIP archive with these entries (name -> text)."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w") as archive:
        for name, text in entries.items():
            archive.writestr(name, text)
    return buffer.getvalue()


def amazon_commit(rows: list[list[Any]] | None = None) -> bytes:
    """A small Amazon Order Commit workbook: 10 x B0TEST0001 and 5 x B0TEST0002 on DAY."""
    rows = rows if rows is not None else [["B0TEST0001", "ST100", 10, DAY], ["B0TEST0002", "ST100", 5, DAY]]
    return workbook({"Intro": [["Amazon"]], COMMIT_SHEET: [COMMIT_HEADER, *rows]})


UNIQLO_RM_HEADER = ["Order No.", "Document Status", "Order Plan Number", "Sample Code", "Contracted ETD", "Color Code",
                    "Color", "Order Qty(pcs)"]
UNIQLO_FG_HEADER = ["Order No.", "Document Status", "Order Plan Number", "Contracted ETD", "Color Code", "Color",
                    "Size Code", "Size", "Sample Code", "Order Qty(pcs)"]


def uniqlo_rm() -> bytes:
    """A small Uniqlo Raw Material Order List Report: order plan 101 NAVY, 30 pcs, ETD DAY."""
    return workbook({"ExcelOut(Yarn)": [["Yarn Order Info"]], "ExcelOut(Fabric)": [["Fabric Order Info"]],
                     "ExcelOut(Color)": [["Color Order Info"], UNIQLO_RM_HEADER,
                                         ["C6027-000001-001", "New", 101.0, "60337N001A", DAY, "69", "NAVY", 30.0]],
                     "ExcelOut(Trim)": [["Trim Order Info"]]})


def uniqlo_fg() -> bytes:
    """A small Uniqlo Finished Goods Order List: order plan 101 NAVY S 12 + M 18."""
    return workbook({"ExcelOut(PO)": [["PO Info"], UNIQLO_FG_HEADER,
                                      ["P6027-000001-001", "New", 101, DAY, "69", "NAVY", "003", "S", "60337N001A", 12.0],
                                      ["P6027-000001-001", "New", 101, DAY, "69", "NAVY", "004", "M", "60337N001A", 18.0]],
                     "ExcelOut(DO)": [["DO Info"]]})


QUINCE_HEADER = ["Fabric Description", "Division", "Department", "Subdepartment", "Style", "Product Name",
                 "Product Color", "UOM", "Yield", "Attribute", "Apr 27 (Units)", "May 27 (Units)"]
QUINCE_ROWS = [["Jersey", "Womens", "Active", "Tops", "ST100", "Tee", "Navy", "Yards", 1.35, "Open POs", 5, 10],
               ["Jersey", "Womens", "Active", "Tops", "ST100", "Tee", "Navy", "Yards", 1.35, "Req Receipts", 50, 90],
               ["Twill", "Womens", "Bottoms", "Pants", "ST200", "Pant", "Black", "Yards", 1.6, "Open POs", None, 0],
               ["Twill", "Womens", "Bottoms", "Pants", "ST200", "Pant", "Black", "Yards", 1.6, "Req Receipts", 3, 7]]


def quince_forecast(rows: list[list[Any]] | None = None, export_date: Any = "1/12/2026") -> bytes:
    """A small Quince forecast export (sheet 'Detail', no sizes; Export Date 1/12/2026 = 1 Dec 2026): in
    'May 27 (Units)', ST100 Navy 100 units (Open POs 10 + Req Receipts 90) and ST200 Black 7."""
    rows = rows if rows is not None else QUINCE_ROWS
    return workbook({"Detail": [["DETAIL DATA"], ["Company", "Detail Export"], ["Export Date", export_date], [],
                                ["Metric", "Production XF Units & Required Material Qty"], [], QUINCE_HEADER, *rows]})


DOCKERS_HEADER = ["File", "Style", "Program Name", "Product Name", "PO", "Color", "PC9", "UPC", "FOB",
                  "Dalivery Date", "SIZE", "Final QTY", "Size 1", "Booking Qty"]
DOCKERS_ROWS = [["CIPL-1", "0032D", "Prog", "Jean", "EPICH1270001", "NAVY BLAZER", "193923", 198627125845.0, 9.5,
                 date(2026, 9, 30), 3030.0, 2.0, "30x30", 8.0],
                ["CIPL-1", "0032D", "Prog", "Jean", "EPICH1270001", "NAVY BLAZER", "193923", 198627125846.0, 9.5,
                 date(2026, 9, 30), 3032.0, 5.0, "30x32", 11.0],
                ["CIPL-1", 59409.0, "Prog", "Jean", "EPICH1270002", "MOLE", "193924", "", 9.5,
                 date(2026, 9, 30), 3030.0, 7.0, "30x30", 12.0]]


def dockers_liverpool(rows: list[list[Any]] | None = None) -> bytes:
    """A small Dockers Liverpool order file (sheet 'EPIC': a title row, the header, then the rows): 3 lines, 14 units
    (the last one has no UPC; its style is the number 59409)."""
    rows = rows if rows is not None else DOCKERS_ROWS
    return workbook({"EPIC": [["", "", "", "", "", "", "", "", "", "", "", 14], DOCKERS_HEADER, *rows]})


def kiabi_order(sheet: str = "Sheet") -> bytes:
    """A small Kiabi order file (one style, two heading rows, the shipment's cells only in its first row): shipments 005
    (2 colours) and 006, 4 lines, 10 units. The style number is not in it."""
    return workbook({sheet: [
        ["Shipment", "FCR Negotiated Date (*)", "Shipment Orders", "", "", "", "", "Supplier Confirmed Total Qty"],
        ["", "", "Order", "Colorway", "Supply Plan Qty", "Supplier Confirmed Qty", "Purchase Plan  Size Breakdown Qty"],
        ["Report", "", "", "", 10, 10],
        ["005", DAY, "GREY", "GREY", 3, 3, "36:2; 34:1", 6],
        ["", "", "BLUE", "BLUE", 3, 3, "34:3"],
        ["006", datetime(2027, 2, 9), "GREY", "GREY", 4, 4, "34:4", 4]]})


ACADEMY_SHEET = "Complex Pack Item Details"
ACADEMY_HEADER = ["PURCHASE ORDER", "LOCATION", "NOT BEFORE", "DIFF 1", "DIFF 2", "SUPP DIFF 1", "VPN",
                  "VPN (Component)", "PACK INDICATOR", "PACK ITEM", "PACK QTY BREAKOUT", "ITEM", "Pack Order Packs",
                  "UOP QTY", "Total Item Eaches"]
ACADEMY_ROWS = [["PO1", 711, DAY, "RED", "SMALL", "WINE PLAID", "ST100REDP001", "ST100", "PACK ITEM", "P1", 2, "I1", 40,
                 40, 80],
                ["PO1", 711, DAY, "RED", "XSMALL", "WINE PLAID", "ST100", "ST100", "NON PACK ITEM", "", "", "I2", "", 12,
                 12],
                ["PO1", 711, DAY, "RED", "SMALL", "WINE PLAID", "ST100", "ST100", "NON PACK ITEM", "", "", "I1", "", 24,
                 24],
                ["PO2", 711, DAY, "BLU", "SMALL", "NAVY", "ST200", "ST200", "NON PACK ITEM", "", "", "I3", "", 6, 6]]


def academy_order(rows: list[list[Any]] | None = None, header: list[str] | None = None,
                  more: dict[str, list[list[Any]]] | None = None) -> bytes:
    """A small Academy Order Commit file (its order sheet, and the sheet "Pivot", which is not read): PO1 has 80 units of
    SMALL in packs + 24 on their own and 12 of XSMALL, PO2 has 6: 3 lines, 122 units. ``more``: extra sheets."""
    return workbook({"Pivot": [["Row Labels", "Sum of Total Item Eaches"], ["ST100", 999999]],
                     ACADEMY_SHEET: [header or ACADEMY_HEADER, *(ACADEMY_ROWS if rows is None else rows)],
                     **(more or {})})


KONTOOR_HEADER = ["Buy Date", "Style", "Requested In DC Date", "Buy Request Qty ", "Comments", "Target CRD", "Program"]


def kontoor_master(**months: dict[str, Any]) -> bytes:
    """A small Kontoor master file: a tab per month, Oct={"10201WAAL": 100} (CRD DAY) or {"10A1": (100, another CRD)}."""
    sheets = {}
    for month, styles in months.items():
        rows = [["", style, "", quantity, "", crd, "Core"] for style, (quantity, crd) in (
            (style, value if isinstance(value, tuple) else (value, DAY)) for style, value in styles.items())]
        sheets[f"{month} Buy"] = [[f"Carryover Buy - {month} (Season: Sum 27)"], KONTOOR_HEADER, *rows,
                                  ["", "", "", sum(row[3] for row in rows)]]
    return workbook(sheets)


def kontoor_pos(*pos: tuple[str, str, dict[str, int]], crd: str = "01/05/2027") -> bytes:
    """A small Kontoor PO file: a tab per PO, ("4501", "201WAAL", {"S": 60, "M": 50}), and the sheet "Summary"."""
    sheets = {}
    for number, (po, style, sizes) in enumerate(pos, 1):
        rows = [["", f"PO : {po}   Factory : 1000 - Pearl"], ["", "CRD Date", f" : {crd}"], ["", f"Style : {style}"],
                ["", "Size", "Dimension", "Original Quantity", "Current Quantity", "Del. Date Exception"],
                ["", "Color : A1367"], *(["", size, None, "1", f"{quantity:,}", crd] for size, quantity in sizes.items()),
                ["", "Total for Color : A1367", "", "", f"{sum(sizes.values()):,}"],
                ["", f"Total for PO : {po}", "", "", f"{sum(sizes.values()):,}"]]
        sheets[f"Sheet{number}"] = rows
    return workbook({**sheets, "Summary": [["PO", "Current Quantity"], ["4501", 9999]]})


def upload2(client: TestClient, first: tuple[str, bytes | Path], second: tuple[str, bytes | Path] | None,
            customer: str | None = "auto", **kwargs: Any):
    """POST /api/extract with 'file' and (when given) 'file2', each (name, path or bytes)."""
    def part(name: str, data: bytes | Path) -> tuple[str, bytes]:
        return (name, data.read_bytes() if isinstance(data, Path) else data)
    files = {"file": part(*first)}
    if second is not None:
        files["file2"] = part(*second)
    form = {} if customer is None else {"customer": customer}
    return client.post("/api/extract", files=files, data=form, **kwargs)


def write_master(folder: Path, rows: list[list[Any]] = MASTER_ROWS, *, mtime: float | None = None) -> Path:
    """folder/master.xlsx with an 'ASIN Data' sheet like the real master data."""
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "master.xlsx"
    path.write_bytes(workbook({"Sheet1": [["Row Labels"]], "ASIN Data": [MASTER_HEADER, *rows]}))
    if mtime is not None:
        os.utime(path, (mtime, mtime))
    return path


def upload(client: TestClient, data: bytes | Path, name: str | None = None, customer: str | None = "auto",
           **kwargs: Any):
    """POST /api/extract with one file (a path or bytes) and the customer field (None: no field)."""
    if isinstance(data, Path):
        name, data = name or data.name, data.read_bytes()
    form = {} if customer is None else {"customer": customer}
    return client.post("/api/extract", files={"file": (name or "upload.xlsx", data)}, data=form, **kwargs)


def error_of(response, status: int, code: str) -> dict[str, Any]:
    """The error envelope of the response, after checking its shape, status and code."""
    assert response.status_code == status, response.text
    body = response.json()
    assert list(body) == ["status", "error", "customer", "file"], body
    assert list(body["error"]) == ["code", "message", "hint", "id"], body
    assert body["status"] == "ERROR" and body["error"]["code"] == code, body
    assert body["error"]["message"]
    assert response.headers["x-content-type-options"] == "nosniff"
    assert response.headers["referrer-policy"] == "no-referrer"
    if code != "INTERNAL_ERROR":
        assert body["error"]["id"] is None
    return body


@pytest.fixture(scope="session")
def client() -> Iterator[TestClient]:
    """The portal with the default settings (the real Amazon master data), started once."""
    with TestClient(create_app(Settings())) as test_client:
        yield test_client


@pytest.fixture
def make_client() -> Iterator[Callable[..., TestClient]]:
    """make_client(**settings) -> a started TestClient of a portal with these settings."""
    clients: list[TestClient] = []

    def make(*, raise_server_exceptions: bool = True, **settings: Any) -> TestClient:
        test_client = TestClient(create_app(Settings(**settings)), raise_server_exceptions=raise_server_exceptions)
        test_client.__enter__()
        clients.append(test_client)
        return test_client

    yield make
    for test_client in clients:
        test_client.__exit__(None, None, None)


@pytest.fixture
def amazon_client(make_client, tmp_path) -> TestClient:
    """A portal whose Amazon master data is the small synthetic one (fast)."""
    write_master(tmp_path / "masters")
    return make_client(amazon_master=tmp_path / "masters")
