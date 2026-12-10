"""Small RM / FG workbooks in the layout of the Uniqlo (GU) exports, built in memory as .xlsx bytes."""

from __future__ import annotations

import io
from datetime import date
from typing import Any

import openpyxl

# Like the real exports: a section-title row, then the header row. The RM Color sheet has
# "Contracted ETD" twice (order-info section and Color Order Detail section).
RM_HEADERS = ["Order No.", "Document Status", "Contracted ETD", "Business Unit", "Order Plan Number", "Item Code",
              "Item", "Representative Sample Code", "Sample Code", "Contracted ETD", "Color Code", "Color",
              "Order Qty(pcs)"]
FG_HEADERS = ["Order No.", "Document Status", "Answered Status", "Business Unit", "Order Plan Number",
              "Contracted ETD", "Color Code", "Color", "Size Code", "Size", "Sample Code", "Order Qty(pcs)"]
SIZE_CODES = {"XS": "002", "S": "003", "M": "004", "L": "005", "XL": "006", "XXL": "007", "3XL": "008"}
ETD = date(2027, 1, 10)


def rm_row(opn: Any, colour: str, qty: Any, *, style: str = "60337N001A", etd: Any = ETD, etd_info: Any = None,
           code: str = "01", status: str = "New", order_no: str = "C6027-000001-001", bu: str = "GUJP") -> list[Any]:
    return [order_no, status, etd if etd_info is None else etd_info, bu, opn, "000001", "M's shirt", style, style,
            etd, code, colour, qty]


def fg_row(opn: Any, colour: str, size: Any, qty: Any, *, style: str = "60337N001A", etd: Any = ETD,
           code: str = "01", size_code: str | None = None, status: str = "New", answered: str = "Accepted",
           order_no: str = "P6027-000001-001", bu: str = "GUJP") -> list[Any]:
    if size_code is None:
        size_code = SIZE_CODES.get(size, "") if isinstance(size, str) else ""
    return [order_no, status, answered, bu, opn, etd, code, colour, size_code, size, style, qty]


def workbook(rows: list[list[Any]], *, sheet: str, headers: list[str], title: str = "Order Info",
             extra_sheets: tuple[str, ...] = ()) -> bytes:
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = sheet
    ws.append([title] + [None] * (len(headers) - 1))
    ws.append(headers)
    for row in rows:
        ws.append(row)
    for name in extra_sheets:
        book.create_sheet(name).append(["x"])
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def rm_book(rows: list[list[Any]], *, sheet: str = "ExcelOut(Color)", headers: list[str] | None = None) -> bytes:
    return workbook(rows, sheet=sheet, headers=headers or RM_HEADERS, title="Color Order Info",
                    extra_sheets=("ExcelOut(Yarn)", "ExcelOut(Fabric)", "ExcelOut(Trim)"))


def fg_book(rows: list[list[Any]], *, sheet: str = "ExcelOut(PO)", headers: list[str] | None = None) -> bytes:
    return workbook(rows, sheet=sheet, headers=headers or FG_HEADERS, title="PO Info", extra_sheets=("ExcelOut(DO)",))


def codes(report: dict[str, Any], kind: str = "warnings") -> list[str]:
    return [issue["code"] for issue in report[kind]]
