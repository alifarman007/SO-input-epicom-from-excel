"""Small Kiabi order workbooks, built in memory as .xlsx bytes the way Kiabi's export looks: two heading rows, the total
row "Report", and the shipment's cells merged over its colour rows. The Supply Plan columns hold figures that fit nothing
(777, 1): they must never be read."""

from __future__ import annotations

import io
from datetime import date
from typing import Any

import openpyxl

TOP = ["Shipment", "Supplier (Ship Mode + Port)", "Supply Plan FCR Target Date", "FCR Negotiated Date (*)",
       "Shipment Orders", None, None, None, None, "Supplier Confirmed Total Qty", "Supply Plan Total Qty", None]
SUB = [None, None, None, None, "Order", "Colorway", "Supplier Confirmed Qty", "Supply Plan Qty",
       "Purchase Plan  Size Breakdown Qty", None, None, "Pending For Supplier Accept"]      # (two spaces, as in the file)
SHIPMENT_COLUMNS = (1, 2, 3, 4, 10, 11)
DAY, OTHER_DAY = date(2027, 2, 2), date(2027, 3, 4)
Colour = tuple[Any, Any, Any, Any]                           # colour, sizes, confirmed, pending


def colour(name: Any = "ACID_GREY", sizes: Any = "34:190; 40:278", confirmed: Any = "auto", pending: Any = "N") -> Colour:
    """One colour row. ``confirmed`` "auto": what the sizes add up to."""
    if confirmed == "auto":
        confirmed = sum(int(p.split(":")[1]) for p in str(sizes or "").split(";") if p.strip())
    return name, sizes, confirmed, pending


def order_file(shipments: list[tuple[Any, Any, list[Colour]]], *, merge: bool = True, repeat: bool = False,
               totals: bool = True, report: Any = "auto", blank_row: bool = False, hidden: list[int] | None = None, sheet: str = "Sheet",
               errors: dict[str, str] | None = None, more: dict[str, list[list[Any]]] | None = None) -> bytes:
    """A workbook of ``shipments`` [(number, FCR date, [colour(...), ...])]; the first colour row is row 4 (5 with
    ``blank_row``). ``repeat``: the number and date on every row; ``totals``: each shipment has its Supplier Confirmed Total Qty;
    ``report``: the total row's units (None: no such row);
    ``errors``: {cell: the Excel error it shows}; ``more``: other sheets (name -> rows)."""
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = sheet
    ws.append(TOP)
    ws.append(SUB)
    for c in SHIPMENT_COLUMNS:
        ws.merge_cells(start_row=1, end_row=2, start_column=c, end_column=c)
    total = sum(row[2] for _, _, rows in shipments for row in rows if isinstance(row[2], int))
    if report is not None:
        ws.append(["Report", "", "", "", "", "", total if report == "auto" else report])
    if blank_row:
        ws.append([])
        ws.cell(ws.max_row + 1, 1)
    at = (4 if report is not None else 3) + (1 if blank_row else 0)
    for number, day, rows in shipments:
        first = at
        units = sum(row[2] for row in rows if isinstance(row[2], int)) if totals else None
        for name, sizes, confirmed, pending in rows:
            own = at == first or repeat
            values = [number if own else None, "EA1601 1 M BD CGP" if own else None, date(2027, 1, 25) if own else None,
                      day if own else None, name, name, confirmed, 777, sizes, units if own else None, 1 if own else None,
                      pending]
            for c, value in enumerate(values, 1):
                if value is not None:
                    ws.cell(at, c, value)
            at += 1
        if merge and not repeat and at - first > 1:
            for c in SHIPMENT_COLUMNS:
                ws.merge_cells(start_row=first, end_row=at - 1, start_column=c, end_column=c)
    for n in hidden or []:
        ws.row_dimensions[n].hidden = True
    for ref, error in (errors or {}).items():
        ws[ref] = error
        ws[ref].data_type = "e"
    for name, rows in (more or {}).items():
        other = book.create_sheet(name)
        for row in rows:
            other.append(row)
    return to_bytes(book)


def to_bytes(book: openpyxl.Workbook) -> bytes:
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def codes(report: dict[str, Any], kind: str = "warnings") -> list[str]:
    return [issue["code"] for issue in report[kind]]


def lines(report: dict[str, Any]) -> list[tuple]:
    return [(o["shipment"], o["colour"], o["size"], o["delivery_date"], o["quantity"]) for o in report["orders"]]
