"""Build small Dunnes-style workbooks for tests."""

from __future__ import annotations

from pathlib import Path
from typing import Any, Iterable

import openpyxl

HEADER = ["Packs", "EAN", "Colour ", "Size", "No in Pack", "Pack Qty", "No of Packs", "Total Units"]
SIZES = ["8", "10", "12", "14", "16", "18"]
Row = list[Any]


def ratio_pack(code: str, colour: str, ratio: list[int], packs: int, sizes: list[str] = SIZES) -> list[Row]:
    """Header row with the first size, then rows with only Size and No in Pack."""
    pack_qty = sum(ratio)
    rows: list[Row] = [[code, 1081850300259, colour, sizes[0], ratio[0], pack_qty, packs, pack_qty * packs]]
    rows += [[None, None, None, size, n, None, None, None] for size, n in zip(sizes[1:], ratio[1:])]
    return rows


def solid_packs(codes: list[str], colour: str, per_pack: int, packs: list[int], sizes: list[str] = SIZES) -> list[Row]:
    return [[code, 1081850300310 + i, colour, size, per_pack, per_pack, n, per_pack * n]
            for i, (code, size, n) in enumerate(zip(codes, sizes, packs))]


def totals_of(blocks: Iterable[list[Row]]) -> tuple[int, int]:
    rows = [r for block in blocks for r in block if r and r[0] is not None]
    return sum(r[6] for r in rows), sum(r[7] for r in rows)


def add_po_sheet(wb: openpyxl.Workbook, name: str, blocks: list[list[Row]], *, totals: tuple[Any, Any] | None = None,
                 header: list[str] = HEADER, title: str | None = "Packing Details", after: list[Row] = (),
                 hidden: bool = False, totals_row: bool = True) -> openpyxl.worksheet.worksheet.Worksheet:
    ws = wb.create_sheet(name)
    ws.append([title])
    if title:
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(header))
    ws.append(header)
    for block in blocks:
        for row in block:
            ws.append(row)
        ws.append([])
    if totals_row:
        packs, units = totals if totals is not None else totals_of(blocks)
        line = [None] * len(header)
        line[0] = "Totals"
        line[header.index("No of Packs")] = packs
        line[header.index("Total Units")] = units
        ws.append(line)
    for row in after:
        ws.append(row)
    if hidden:
        ws.sheet_state = "hidden"
    return ws


def add_sku_sheet(wb: openpyxl.Workbook, *, style: Any = 2517200, description: str = "SNAFFLE TRIM JEAN",
                  colours: list[tuple[str, str]] = (("DENM", "DENIM"), ("STON", "STONE")),
                  sizes: list[str] = SIZES, name: str = "SKU", extra: dict[str, Any] | None = None):
    ws = wb.create_sheet(name)
    ws["A1"] = "SKU Details"
    ws["A2"], ws["B2"], ws["C2"] = "Style", style, description
    ws["A3"], ws["B3"], ws["C3"] = "Supplier", 8185, "EPIC GARMENTS DWC -LLC"
    ws["A5"], ws["D5"], ws["G5"], ws["I5"] = "Colour", "Size", "Primary EAN", "Secondary EAN"
    row = 6
    for code, colour in colours:
        for size in sizes:
            ws.cell(row, 1, code)
            ws.cell(row, 2, colour)
            ws.cell(row, 4, size)
            ws.cell(row, 5, size)
            ws.cell(row, 7, 5099017980000 + row)
            row += 1
        row += 1
    for cell, value in (extra or {}).items():
        ws[cell] = value
    return ws


def new_workbook() -> openpyxl.Workbook:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb


def save(wb: openpyxl.Workbook, folder: Path, name: str = "order.xlsx") -> Path:
    path = folder / name
    wb.save(path)
    return path


def lines(report: dict[str, Any]) -> list[tuple[str, str, str, int]]:
    return [(o["po"], o["colour"], o["size"], o["quantity"]) for o in report["orders"]]


def codes(items: list[dict[str, Any]]) -> list[str]:
    return [item["code"] for item in items]


def failed_checks(report: dict[str, Any]) -> list[tuple[str, str]]:
    return [(f["po"], f["check"]) for f in report["validation"]["failures"]]
