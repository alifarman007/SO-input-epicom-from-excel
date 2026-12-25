"""Small Academy order workbooks (sheet "Complex Pack Item Details"), built in memory as .xlsx bytes."""

from __future__ import annotations

import io
import zipfile
from datetime import date
from typing import Any, Callable

import openpyxl
from openpyxl.utils.datetime import CALENDAR_MAC_1904

SHEET = "Complex Pack Item Details"
HEADER = ["ID", "PURCHASE ORDER", "LOCATION", "NOT BEFORE", "NOT AFTER", "DIFF 1", "DIFF 2", "SUPP DIFF 1", "VPN",
          "VPN (Component)", "PACK INDICATOR", "PACK ITEM", "PACK QTY BREAKOUT", "ITEM", "Pack Order Packs", "UOP QTY",
          "Total Item Eaches"]
DAY = date(2027, 6, 9)
ITEMS = {"XSMALL": 1, "SMALL": 2, "MEDIUM": 3, "LARGE": 4, "XLARGE": 5, "XXLARGE": 6}
Row = list[Any]


def single(size: Any = "SMALL", quantity: Any = 24, *, po: Any = 13356579, style: Any = "190512",
           colour: Any = "WINE PLAID", day: Any = DAY, item: Any = "auto", location: Any = 711) -> Row:
    """A non-pack row in the columns of HEADER."""
    item = f"{style}-{colour}-{ITEMS.get(size, size)}" if item == "auto" else item
    return [None, po, location, day, date(2027, 6, 11), "DKRED01", size, colour, style, style, "NON PACK ITEM", None,
            None, item, None, quantity, quantity]


def pack(size: Any = "SMALL", per_pack: Any = 1, packs: Any = 160, *, quantity: Any = "auto", po: Any = 13356579,
         style: Any = "190512", colour: Any = "WINE PLAID", day: Any = DAY, number: str = "P001", item: Any = "auto",
         location: Any = 711) -> Row:
    """A pack row: ``per_pack`` units of this size in each of the ``packs`` packs. Its VPN is the number of the pack, its
    UOP QTY the number of packs."""
    item = f"{style}-{colour}-{ITEMS.get(size, size)}" if item == "auto" else item
    quantity = per_pack * packs if quantity == "auto" else quantity
    return [None, po, location, day, date(2027, 6, 11), "DKRED01", size, colour, f"{style}DKRED01{number}", style,
            "PACK ITEM", f"17105{number}", per_pack, item, packs, packs, quantity]


def workbook(sheets: dict[str, list[Row]], hidden: dict[str, list[int]] | None = None, *,
             errors: dict[str, dict[str, str]] | None = None, mac_1904: bool = False) -> bytes:
    """An .xlsx with these sheets (name -> rows from row 1; a None cell is left empty), as bytes.
    ``hidden``: sheet name -> Excel row numbers to hide. ``errors``: sheet name -> {cell: the Excel error it
    shows}, e.g. {"Q4": "#DIV/0!"}. ``mac_1904``: the workbook counts its dates from 1904."""
    book = openpyxl.Workbook()
    if mac_1904:
        book.epoch = CALENDAR_MAC_1904
    book.remove(book.active)
    for name, rows in sheets.items():
        sheet = book.create_sheet(name)
        for r, values in enumerate(rows, 1):
            for c, value in enumerate(values, 1):
                if value is not None:
                    sheet.cell(r, c, value)
        for n in (hidden or {}).get(name, []):
            sheet.row_dimensions[n].hidden = True
        for ref, error in ((errors or {}).get(name) or {}).items():
            sheet[ref] = error
            sheet[ref].data_type = "e"
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def order(rows: list[Row], *, header: list[Any] | None = None, sheet: str = SHEET, top: list[Row] | None = None,
          hidden: list[int] | None = None, errors: dict[str, str] | None = None, mac_1904: bool = False) -> bytes:
    """A workbook with one order sheet: the rows ``top`` (default: none, the header is in row 1), the header, the rows."""
    return workbook({sheet: [*(top or []), HEADER if header is None else header, *rows]}, {sheet: hidden or []},
                    errors={sheet: errors or {}}, mac_1904=mac_1904)


def without(rows: list[Row], *headings: str) -> tuple[list[Row], list[str]]:
    """(the rows, the header) without these columns."""
    keep = [i for i, heading in enumerate(HEADER) if heading not in headings]
    return [[row[i] for i in keep] for row in rows], [HEADER[i] for i in keep]


def change_part(data: bytes, part: str, change: Callable[[bytes], bytes]) -> bytes:
    """The .xlsx ``data`` with one part of its ZIP changed (e.g. "xl/worksheets/sheet1.xml")."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as source, zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as target:
        assert part in source.namelist(), source.namelist()
        for name in source.namelist():
            content = source.read(name)
            target.writestr(name, change(content) if name == part else content)
    return buffer.getvalue()


def codes(report: dict[str, Any], kind: str = "warnings") -> list[str]:
    return [issue["code"] for issue in report[kind]]


def units(report: dict[str, Any]) -> list[tuple[str, int]]:
    return [(line["size"], line["quantity"]) for line in report["orders"]]
