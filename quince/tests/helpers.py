"""Small forecast workbooks in the layout of the Quince export (sheet "Detail"), built in memory as .xlsx bytes.

Like the real export: title rows (A3 "Export Date", the date as text in B3), the header row on row 7, then two
rows per style and colour (Attribute "Open POs" and "Req Receipts") with the units per month in
"<Mon YY> (Units)" columns; the last one (May 27) is the one used.
"""

from __future__ import annotations

import io
from typing import Any

import openpyxl

HEADER = ["Fabric Description", "Division", "Department", "Subdepartment", "Style", "Product Name", "Product Color",
          "UOM", "Yield", "Attribute", "Apr 27 (Units)", "May 27 (Units)"]
EXPORT_DATE = "1/12/2026"                 # text, day first: 1 December 2026
DELIVERY = "2026-12-01"
# the size ratio of the buyer's mail (% per size)
IMAGE_RATIO = {"XS": 10.3, "S": 29.5, "M": 32.2, "L": 19.5, "XL": 8.5, "XXL": 0, "XXXL": 0}
HALVES = {"*": {"S": 50, "M": 50}}       # a simple ratio for small files
Row = list[Any]


def titles(export_date: Any = EXPORT_DATE, *, label: Any = "Export Date") -> list[Row]:
    """Rows 1-6 of the export (the header follows on row 7)."""
    return [["DETAIL DATA"], ["Company", "Detail Export"], [label, export_date], [],
            ["Metric", "Production XF Units & Required Material Qty"], []]


def data_row(style: Any, colour: Any, units: Any, *, attribute: Any = "Req Receipts", april: Any = 0,
             product: Any = None, fabric: Any = "Flow Knit Breeze 180GSM") -> Row:
    """One data row in the columns of HEADER: ``units`` goes into May 27 (the last month column)."""
    product = f"Women's {style} Top" if product is None else product
    return [fabric, "Womens", "Active", "Tops", style, product, colour, "Yards", 1.35, attribute, april, units]


def pair(style: Any, colour: Any, req_receipts: Any, open_pos: Any = 0, **kwargs: Any) -> list[Row]:
    """The two rows of a style + colour, as in the export: Open POs, then Req Receipts."""
    return [data_row(style, colour, open_pos, attribute="Open POs", **kwargs),
            data_row(style, colour, req_receipts, attribute="Req Receipts", **kwargs)]


def workbook(sheets: dict[str, list[Row]]) -> bytes:
    """An .xlsx with these sheets (name -> rows from row 1; a None cell is left empty), as bytes."""
    book = openpyxl.Workbook()
    book.remove(book.active)
    for name, rows in sheets.items():
        sheet = book.create_sheet(name)
        for r, values in enumerate(rows, 1):
            for c, value in enumerate(values, 1):
                if value is not None:
                    sheet.cell(r, c, value)
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def forecast(rows: list[Row], *, top: list[Row] | None = None, header: list[Any] | None = None,
             sheet: str = "Detail", before: dict[str, list[Row]] | None = None) -> bytes:
    """A forecast export: sheet ``sheet`` with the title rows ``top`` (default: titles()), the header row and
    the data rows; the sheets ``before`` (name -> rows) come first in the workbook."""
    sheets = dict(before or {})
    sheets[sheet] = [*(titles() if top is None else top), HEADER if header is None else header, *rows]
    return workbook(sheets)


def lines(report: dict[str, Any]) -> list[tuple[str, str, str, int]]:
    return [(line["style"], line["colour"], line["size"], line["quantity"]) for line in report["orders"]]


def sizes_of(report: dict[str, Any], style: str, colour: str) -> list[tuple[str, int]]:
    """[(size, quantity)] of one style + colour, in the order of the lines."""
    return [(line["size"], line["quantity"]) for line in report["orders"]
            if (line["style"], line["colour"]) == (style, colour)]


def codes(report: dict[str, Any], kind: str = "warnings") -> list[str]:
    return [issue["code"] for issue in report[kind]]
