"""Small Liverpool order workbooks (sheet "EPIC"), built in memory as .xlsx bytes."""

from __future__ import annotations

import io
import zipfile
from datetime import date
from typing import Any, Callable

import openpyxl
from openpyxl.utils.datetime import CALENDAR_MAC_1904

HEADER = ["File", "Style", "Program Name", "Product Name", "PO", "Color", "PC9", "UPC", "FOB", "Dalivery Date",
          "SIZE", "Final QTY", "Size 1", "Booking Qty"]
Row = list[Any]


def data_row(style: Any = "A1", colour: Any = "NAVY", size: Any = 3030, quantity: Any = 10, *, po: Any = "PO1",
             upc: Any = "auto", day: Any = date(2026, 9, 30), booking: Any = 0) -> Row:
    """One data row in the columns of HEADER."""
    upc = 100000000000 + int(size or 0) if upc == "auto" else upc      # one UPC per size
    return ["CIPL-1", style, "Prog", "Product", po, colour, "PC9", upc, 5.0, day, size, quantity, "x", booking]


def workbook(sheets: dict[str, list[Row]], hidden: dict[str, list[int]] | None = None, *,
             errors: dict[str, dict[str, str]] | None = None, mac_1904: bool = False) -> bytes:
    """An .xlsx with these sheets (name -> rows from row 1; a None cell is left empty), as bytes.
    ``hidden``: sheet name -> Excel row numbers to hide. ``errors``: sheet name -> {cell: the Excel error it
    shows}, e.g. {"L4": "#DIV/0!"}. ``mac_1904``: the workbook counts its dates from 1904."""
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


def epic(rows: list[Row], *, header: list[Any] | None = None, sheet: str = "EPIC", top: list[Row] | None = None,
         hidden: list[int] | None = None, errors: dict[str, str] | None = None, mac_1904: bool = False) -> bytes:
    """A workbook with one order sheet: the rows ``top`` (default: one empty row), the header, the data rows.
    ``errors``: {cell: the Excel error it shows}."""
    top = [[]] if top is None else top
    return workbook({sheet: [*top, HEADER if header is None else header, *rows]}, {sheet: hidden or []},
                    errors={sheet: errors or {}}, mac_1904=mac_1904)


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
