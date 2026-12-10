"""Build small Amazon-style workbooks for tests: an Order Commit file and the ASIN master data."""

from __future__ import annotations

import os
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, Sequence

import openpyxl

from so_builder import build_sales_orders

Row = list[Any]

COMMIT_SHEET = "Vendor Central Excel Output"
COMMIT_GROUPS = ["Vendor Feedback", "ASIN information", None, "Commitment", None, None]   # row 1, like the real file
COMMIT_HEADER = ["Collect Feedback?", "C-ASIN", "Model number", "Commitment_ID", "Requested Quantity",
                 "Ex-Factory Date "]                                                    # row 2 (note the space)
MASTER_HEADER = ["Model number", "Program Name", "Color Name", "Size", "C-ASIN", "UPC", "FOB"]

A1, A2, A3, A4 = "B0AAA00001", "B0AAA00002", "B0AAA00003", "B0AAA00004"
MASTER = [(A1, "ST100", "Black", "M"), (A2, "ST100", "Black", "L"), (A3, "ST100", "Navy", "S"),
          (A4, "ST200", "Khaki", 30)]                                       # a numeric size, as Excel stores it
DAY1, DAY2 = datetime(2027, 1, 5), datetime(2027, 2, 2)


def line(c_asin: Any, quantity: Any, day: Any = DAY1, *, model: Any = None, commitment: Any = None) -> Row:
    """One commit row, in COMMIT_HEADER order."""
    return ["N", c_asin, model, commitment, quantity, day]


def commit_sheet(rows: Iterable[Row], *, header: Row = COMMIT_HEADER, above: list[Row] | None = None) -> list[Row]:
    """All rows of a commit sheet: the group titles (or ``above``), the header row, then ``rows``."""
    return [*([COMMIT_GROUPS] if above is None else above), header, *rows]


def master_row(c_asin: Any, style: Any, colour: Any, size: Any) -> Row:
    """One 'ASIN Data' row, in MASTER_HEADER order."""
    return [style, "Men's Workwear Jacket", colour, size, c_asin, "195515128667", 34.95]


def new_workbook() -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb


def add_sheet(wb: openpyxl.Workbook, name: str, rows: Iterable[Sequence[Any]], *, hidden: bool = False):
    ws = wb.create_sheet(name)
    for row in rows:
        ws.append(list(row))
    if hidden:
        ws.sheet_state = "hidden"
    return ws


def save(wb: openpyxl.Workbook, path: Path, mtime: float | None = None) -> Path:
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)
    if mtime is not None:
        os.utime(path, (mtime, mtime))
    return path


def write_commit(folder: Path, rows: Iterable[Row], *, name: str = "commit.xlsx", sheet: str = COMMIT_SHEET,
                 header: Row = COMMIT_HEADER, above: list[Row] | None = None,
                 other_sheets: dict[str, list[Row]] | None = None) -> Path:
    """Commit workbook; ``other_sheets`` (name -> all rows) are added before the commit sheet."""
    wb = new_workbook()
    for other, other_rows in (other_sheets or {}).items():
        add_sheet(wb, other, other_rows)
    add_sheet(wb, sheet, commit_sheet(rows, header=header, above=above))
    return save(wb, folder / name)


def write_master(folder: Path, records: Iterable[Sequence[Any]], *, name: str = "master.xlsx",
                 sheet: str = "ASIN Data", header: Row | None = None, hidden_records: Iterable[Sequence[Any]] = (),
                 pivot: bool = False, mtime: float | None = None) -> Path:
    """ASIN master workbook like the real one.

    ``records`` are (c_asin, style, colour, size) tuples, or raw rows when a custom ``header`` is given.
    ``hidden_records`` go to a hidden sheet; ``pivot`` adds the 'Sheet1' pivot summary the real file has;
    ``mtime`` sets the file's modification time (the newest file wins).
    """
    wb = new_workbook()
    if pivot:
        add_sheet(wb, "Sheet1", [[], [], ["Row Labels", "Count of C-ASIN"], ["ST100", 3], ["Grand Total", 3]])
    rows = [list(r) for r in records] if header else [master_row(*r) for r in records]
    add_sheet(wb, sheet, [header or MASTER_HEADER, *rows])
    hidden = [master_row(*r) for r in hidden_records]
    if hidden:
        add_sheet(wb, "Old ASIN Data", [MASTER_HEADER, *hidden], hidden=True)
    return save(wb, folder / name, mtime)


def build(folder: Path, rows: Iterable[Row], master: Iterable[Sequence[Any]] = MASTER, **commit_args) -> dict:
    """Write folder/masters/master.xlsx and folder/commit.xlsx, then build the report."""
    masters = folder / "masters"
    write_master(masters, master)
    return build_sales_orders(write_commit(folder, rows, **commit_args), master=masters)


def orders(report: dict[str, Any]) -> list[tuple[str, str, str, str, int]]:
    return [(o["delivery_date"], o["style"], o["colour"], o["size"], o["quantity"]) for o in report["orders"]]


def codes(items: list[dict[str, Any]]) -> list[str]:
    return [item["code"] for item in items]
