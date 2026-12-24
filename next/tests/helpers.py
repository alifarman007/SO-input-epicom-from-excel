"""Small Next Contract Confirmation Reports, built in memory as .xlsx bytes in the layout of Next's report (the user's
sample "D05273_NSL Bangladesh_NXTB1373244 1.xlsx"):

    row 3   Contract Confirmation Report
    row 5   Supplier:  D05273 NSL Bangladesh          row 7  Booking Ref:  NXTB1373244
    row 10  Item Number  355889                       row 11 Item Description  PULL ON BROWN BG
    row 14  IMPORTANT POINTS TO NOTE ...              row 15 1) The following delivery ...
    row 17  Item / Option (J), the codes (K..T)
    row 18  Type Destination Transport Mode Contract No Delivery Ex-Factory Date Total (C..I), Size (J), the sizes (K..T)
    row 19  Online NEXT UK Sea KG8545774 1 02-Mar 1575 (C..I), Quantity (J), the quantities (K..T)
    rows 21-23  Item / Option, Size, Quantity: the sizes after the 10th
    row 25  Fabric Contract No

A later delivery of the item follows on the same page ("2) The following delivery ...") or on a new page (the notes
again, without the Item Number). The quantities are written as given (decimals or whole numbers) with the number format
'0', and the dates with 'd-mmm', as Next does."""

from __future__ import annotations

import io
import re
from dataclasses import dataclass, field
from datetime import date
from decimal import Decimal
from typing import Any

import openpyxl

SHEET = "D05273 NSL Bangladesh"
DAY, OTHER_DAY = date(2026, 3, 2), date(2026, 2, 20)
SIZES = ["26 S", "28 S", "30 S", "32 S", "34 S", "26 R", "28 R", "30 R", "32 R", "34 R", "36 R", "30 L", "32 L", "34 L",
         "36 L"]
OPTION_ENDS = [101, 129, 138, 147, 156, 110, 192, 204, 213, 222, 231, 316, 325, 334, 343]       # of item 355889
HEADING = ["Type", "Destination", "Transport Mode", "Contract No", "Delivery", "Ex-Factory Date", "Total", "Size"]
NOTES = "IMPORTANT POINTS TO NOTE REGARDING THIS ORDER:"
CARTONS = (") The following delivery will need to have standard carton labels and be despatched to NEXT UK with SINGLE "
           "SIZES ONLY in each carton")
TYPE, LABEL = 3, 10            # the columns of Type (C) and of the labels Size / Quantity / Item / Option (J), no offset


@dataclass
class Delivery:
    quantities: list[Any]
    contract: Any = "KG8545774"
    type: Any = "Online"
    number: Any = "1"                   # the Delivery cell
    day: Any = DAY                      # the Ex-Factory Date cell
    total: Any = "auto"                 # "auto": the quantities added up; None: blank
    sizes: list[Any] | None = None      # default: SIZES (and more when there are more quantities)
    options: Any = "auto"               # "auto": the codes of the item (355-889-101 ...); a list; None: no Item / Option rows
    page: bool = False                  # it starts a new page of its item: the notes again, without the Item Number
    destination: Any = "NEXT UK"
    transport: Any = "Sea"


@dataclass
class Item:
    number: Any = 355889
    description: Any = "PULL ON BROWN BG"
    deliveries: list[Delivery] = field(default_factory=list)
    rows: bool = True                   # False: without its Item Number and Item Description rows


def option_codes(number: Any, count: int) -> list[str]:
    """The Item / Option codes of an item, as Next writes them: 355889 -> 355-889-101, 355-889-129 ..."""
    shown = str(int(number)) if isinstance(number, float) and number.is_integer() else str(number)
    digits = re.sub(r"\D", "", shown)
    ends = [OPTION_ENDS[i] if i < len(OPTION_ENDS) else 400 + i for i in range(count)]
    if len(digits) == 6:
        return [f"{digits[:3]}-{digits[3:]}-{end}" for end in ends]
    return [f"{digits or '0'}-{end}" for end in ends]


def auto_total(quantities: list[Any]) -> int | float:
    """The quantities (numbers only) added up, without Excel's float noise."""
    total = sum((Decimal(repr(q)) for q in quantities if isinstance(q, (int, float)) and not isinstance(q, bool)),
                Decimal(0))
    return int(total) if total == total.to_integral_value() else float(total)


def write(ws, items: list[Item], *, supplier: Any = "D05273 NSL Bangladesh", booking: Any = "NXTB1373244",
          offset: int = 0, per_row: int = 10, merge: bool = True) -> list[dict[str, Any]]:
    """Write the report into the sheet ``ws``. ``offset``: every column that many to the right. Returns where each
    delivery is: {"item": the Item Number row, "options", "heading", "data": rows, "size_rows", "quantity_rows"}."""

    def put(row: int, column: int, value: Any, number_format: str | None = None) -> None:
        if value is not None:
            target = ws.cell(row, column + offset, value)
            if number_format:
                target.number_format = number_format

    put(3, 3, "Contract Confirmation Report")
    if supplier is not None:
        put(5, 3, "Supplier:")
        put(5, 4, supplier)
    put(6, 3, "Contact:")
    if booking is not None:
        put(7, 3, "Booking Ref:")
        put(7, 4, booking)
    at = 10
    where: list[dict[str, Any]] = []
    for n, item in enumerate(items):
        if n:
            at += 2                                  # two blank rows after the last Fabric Contract No row
        item_row = None
        if item.rows:
            item_row = at
            put(at, 3, "Item Number")
            put(at, 4, item.number)
            put(at + 1, 3, "Item Description")
            put(at + 1, 4, item.description)
            put(at + 2, 3, "Manufacturer Style No")
            at += 4
        put(at, 3, NOTES)
        at += 1
        k = 0
        for i, d in enumerate(item.deliveries):
            if i and d.page:
                at += 4                              # four blank rows, then the notes again: a new page
                put(at, 3, NOTES)
                at += 1
                k = 0
            elif i:
                at += 1
            k += 1
            put(at, 3, f"{k}{CARTONS}")
            at += 2
            at, place = _delivery(ws, put, at, item.number, d, per_row, offset, merge)
            where.append({"item": item_row, **place})
    return where


def _delivery(ws, put, at: int, number: Any, d: Delivery, per_row: int, offset: int, merge: bool) -> tuple[int, dict]:
    count = len(d.quantities)
    sizes = d.sizes if d.sizes is not None else (SIZES + [f"{38 + 2 * k} L" for k in range(count)])[:count]
    options = option_codes(number, len(sizes)) if d.options == "auto" else d.options
    width = max(len(sizes), count)
    groups = [range(i, min(i + per_row, width)) for i in range(0, width, per_row)] or [range(0)]
    place: dict[str, Any] = {"options": None, "heading": None, "data": None, "size_rows": [], "quantity_rows": []}
    for g, group in enumerate(groups):
        if options is not None:
            put(at, LABEL, "Item / Option")
            for j, i in enumerate(group):
                put(at, LABEL + 1 + j, options[i] if i < len(options) else None)
            place["options"] = place["options"] or at
            at += 1
        if g == 0:
            for j, heading in enumerate(HEADING):
                put(at, TYPE + j, heading)
            place["heading"] = at
        else:
            put(at, LABEL, "Size")
        for j, i in enumerate(group):
            put(at, LABEL + 1 + j, sizes[i] if i < len(sizes) else None)
        place["size_rows"].append(at)
        at += 1
        if g == 0:
            total = auto_total(d.quantities) if d.total == "auto" else d.total
            for column, value in ((3, d.type), (4, d.destination), (5, d.transport), (6, d.contract), (7, d.number),
                                  (9, total)):
                put(at, column, value)
            put(at, 8, d.day, "d-mmm")
            if merge:
                ws.merge_cells(start_row=at, end_row=at + 1, start_column=4 + offset, end_column=4 + offset)
            place["data"] = at
        put(at, LABEL, "Quantity")
        for j, i in enumerate(group):
            put(at, LABEL + 1 + j, d.quantities[i] if i < count else None, "0")
        place["quantity_rows"].append(at)
        at += 2                                      # the Quantity row and a blank row
    put(at, 4, "Fabric Contract No")
    return at + 1, place


def workbook(items: list[Item], *, sheet: str = SHEET, hidden: list[int] | None = None,
             errors: dict[str, str] | None = None, more: dict[str, list[list[Any]]] | None = None,
             **kwargs: Any) -> tuple[openpyxl.Workbook, list[dict[str, Any]]]:
    """(the workbook, where each delivery is). ``hidden``: rows to hide; ``errors``: {cell: the Excel error it shows};
    ``more``: other sheets (name -> rows); the rest goes to write()."""
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = sheet
    where = write(ws, items, **kwargs)
    for n in hidden or []:
        ws.row_dimensions[n].hidden = True
    for ref, error in (errors or {}).items():
        ws[ref] = error
        ws[ref].data_type = "e"
    for name, rows in (more or {}).items():
        other = book.create_sheet(name)
        for row in rows:
            other.append(row)
    return book, where


def report_file(items: list[Item], **kwargs: Any) -> bytes:
    return to_bytes(workbook(items, **kwargs)[0])


def to_bytes(book: openpyxl.Workbook) -> bytes:
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def codes(report: dict[str, Any], kind: str = "warnings") -> list[str]:
    return [issue["code"] for issue in report[kind]]


def lines(report: dict[str, Any]) -> list[tuple]:
    """(po, delivery_no, style, size, item_option, delivery_date, quantity) of every order line."""
    return [(o["po"], o["delivery_no"], o["style"], o["size"], o["item_option"], o["delivery_date"], o["quantity"])
            for o in report["orders"]]


def quantities(report: dict[str, Any]) -> list[int]:
    return [o["quantity"] for o in report["orders"]]
