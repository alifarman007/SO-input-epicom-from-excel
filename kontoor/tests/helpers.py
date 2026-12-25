"""Small synthetic Kontoor files, built with openpyxl, that look like the real ones."""

from __future__ import annotations

import io
from datetime import datetime
from pathlib import Path
from typing import Any

import openpyxl

ROOT = Path(__file__).resolve().parents[1]
MASTER_FILE = ROOT / "(Epic) Carryover master file fm SU27.xlsx"
PO_2507 = ROOT / "PODetail_12-03-053331 - 2507.xls"
PO_2506 = ROOT / "PODetail_11-22-070250 - 2506.xls"

FEB, MAR = datetime(2027, 2, 25), datetime(2027, 3, 11)
MASTER_HEADER = ["Buy Date", "Style", "Requested In DC Date", "Buy Request Qty ", "Comments", "Target CRD", "Maker", "Mill",
                 "Fabric code", "Fabrication", "Program"]
TABLE = {5: "Size", 15: "Dimension", 17: "Label", 22: "UPC", 35: "Original Quantity", 47: "Current Quantity",
         66: "Del. Date Exception"}


def workbook(sheets: dict[str, list[list[Any]]], hidden: dict[str, list[int]] | None = None) -> bytes:
    """An .xlsx with these sheets (name -> rows); ``hidden``: the rows to hide in a sheet."""
    book = openpyxl.Workbook()
    book.remove(book.active)
    for name, rows in sheets.items():
        sheet = book.create_sheet(name)
        for row in rows:
            sheet.append(row)
        for number in (hidden or {}).get(name, ()):
            sheet.row_dimensions[number].hidden = True
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def buy(style: Any, quantity: Any, crd: Any = MAR, program: str = "Stiff Twill") -> list[Any]:
    """A row of the master file."""
    return [datetime(2026, 10, 1), style, datetime(2027, 6, 1), quantity, "", crd, "Epic", "Mill", "F1", "Twill", program]


def month(title: str, rows: list[list[Any]], total: Any = None) -> list[list[Any]]:
    """A month tab: the title, the headings, the styles, and the grand total (their sum, or ``total``)."""
    if total is None:
        total = sum(row[3] for row in rows if isinstance(row[3], (int, float)))
    return [[title], MASTER_HEADER, *rows, ["", "", "", total]]


def master(rows: list[list[Any]], **more: list[list[Any]]) -> bytes:
    """A master file with the tab "Oct Buy" (and more tabs: Sep=[...] gives "Sep Buy")."""
    return workbook({**{f"{name} Buy": month(f"Carryover Buy - {name}", tab) for name, tab in more.items()},
                     "Oct Buy": month("Carryover Buy - Oct (Season: Sum 27)", rows)})


def po_tab(number: str, blocks: Any, crd: str = "03/11/2027", *, style: str = "", total: Any = None, down: int = 0,
           listed: list[str] | None = None) -> list[list[Any]]:
    """The tab of a PO. ``blocks``: (colour code, size rows) for each colour; a size row is (Size, Dimension, Current
    Quantity[, Del. Date Exception]). The original quantity is always 1 more, so that using it is noticed. ``down``: empty
    rows on top (the rows differ from tab to tab)."""
    if isinstance(blocks, list):
        blocks = {"A1367": blocks}
    rows: list[list[Any]] = [[] for _ in range(down)] + [["PO Detail"]]

    def put(**cells: Any) -> None:
        row: list[Any] = [None] * 70
        for column, value in cells.items():
            row[int(column[1:])] = value
        rows.append(row)

    if listed:
        put(c14=f"PO:{', '.join(listed)};Destination:9099;Include Completed POs:OFF")
    put(c7=f"PO : {number}   Factory : 1000157453 - Pearl Garments Company Limited")
    put(c30="CRD Date", c45=f" : {crd}" if crd else None)
    put(c31="In-DC Date")
    put(c45=" : 05/27/2027")
    put(c56="SIZED PO OR UNSIZED PO", c62=":")
    put(c10=f"Style : {style}", c20="Season : KTB", c31="Description : MENS SHIRT")
    put(**{f"c{column}": heading for column, heading in TABLE.items()})
    quantity = 0
    for code, sizes in blocks.items():
        put(c5=f"Color : {code}")
        rows.append([])
        block = 0
        for size, dimension, pieces, *when in sizes:
            whole = int(str(pieces).replace(",", "")) if str(pieces).replace(",", "").isdigit() else 0
            block += whole
            put(c5=size, c15=dimension or None, c35=str(whole + 1), c47=pieces, c66=when[0] if when else crd or None)
        put(c5=f"Total for Color : {code}", c35="0", c47=f"{block:,}")
        quantity += block
    put(c5=f"Total for PO : {number}", c35="0", c47=f"{quantity:,}" if total is None else total)
    put(c3="PO Note :")
    return rows


def po_file(*tabs: list[list[Any]], **more: list[list[Any]]) -> bytes:
    """A PO file: Sheet1, Sheet2, ... and the sheets added by hand."""
    return workbook({**{f"Sheet{i}": tab for i, tab in enumerate(tabs, 1)}, **more,
                     "Summary": [["PO", "Style", "Size", "Current Quantity"], ["PO1", "201WAAL", "S", 999]]})


def sizes(report: dict[str, Any], style: str) -> dict[str | None, int]:
    """size -> quantity of a style in a report."""
    return {line["size"]: line["quantity"] for line in report["orders"] if line["style"] == style}


def row_of(report: dict[str, Any], style: str) -> dict[str, Any]:
    return next(item for item in report["styles"] if item["style"] == style)
