"""The user's real file, "D05273_NSL Bangladesh_NXTB1373244 1.xlsx" (read only). Every line is compared with a second
reading of the sheet, written on its own here with openpyxl and the fixed places of this one file."""

import io
import json
from decimal import ROUND_HALF_UP, Decimal

import openpyxl
import pytest
from openpyxl.utils import get_column_letter

from helpers import DAY, OTHER_DAY, Delivery, Item, to_bytes, workbook
from next_so import InputFileError, extract_orders, is_order_file, to_json

KEYS = ["status", "message", "file", "supplier", "booking_ref", "orders", "totals", "validation", "errors", "warnings",
        "source", "schema_version", "tool", "generated_at"]
LINE_KEYS = ["po", "type", "delivery_no", "style", "colour", "size", "item_option", "delivery_date", "quantity"]
# the cells whose quantity is not the cell rounded on its own (half up), so that each delivery adds up to its Total
MOVED = ["T19", "L53", "O53", "L69", "N69", "T83", "L99", "N99", "T111", "M115", "O115", "T129", "N183", "T183"]
ROW_19 = {"K19": 40, "L19": 122, "M19": 156, "N19": 120, "O19": 82, "P19": 44, "Q19": 125, "R19": 166, "S19": 208,
          "T19": 136, "K23": 89, "L23": 82, "M23": 102, "N23": 58, "O23": 45}


def read_on_its_own(path):
    """The deliveries of the file, from its cells: Item Number and Item Description in column D, a delivery's values in
    C..I of its first row with 'Quantity' in J, the quantities in K..T, the sizes in the row above them and the Item /
    Option codes two rows above."""
    ws = openpyxl.load_workbook(path).worksheets[0]
    deliveries, item, description, current = [], None, None, None
    for row in range(1, ws.max_row + 1):
        label = ws.cell(row, 3).value
        if label == "Item Number":
            item = str(ws.cell(row, 4).value)
        elif label == "Item Description":
            description = ws.cell(row, 4).value
        if ws.cell(row, 10).value != "Quantity":
            continue
        if ws.cell(row, 6).value:
            current = {"row": row, "po": ws.cell(row, 6).value, "type": ws.cell(row, 3).value,
                       "delivery_no": str(ws.cell(row, 7).value), "style": f"{item}-{description}",
                       "colour": next(w for w in description.split() if w in ("BROWN", "KHAKI", "STONE", "BLACK")).title(),
                       "date": ws.cell(row, 8).value.date().isoformat(), "total": ws.cell(row, 9).value, "cells": []}
            deliveries.append(current)
        for column in range(11, 21):
            value = ws.cell(row, column).value
            if value is not None:
                current["cells"].append((f"{get_column_letter(column)}{row}", ws.cell(row - 1, column).value,
                                         ws.cell(row - 2, column).value, Decimal(repr(value)).quantize(Decimal("0.000001"))))
    return deliveries


def half_up(value):
    return int(value.quantize(Decimal(1), rounding=ROUND_HALF_UP))


def test_every_line(sample):
    report = extract_orders(sample)
    deliveries = read_on_its_own(sample)
    expected = [(d["po"], d["type"], d["delivery_no"], d["style"], d["colour"], size, option, d["date"])
                for d in deliveries for _, size, option, _ in d["cells"]]
    got = [tuple(o[key] for key in LINE_KEYS[:-1]) for o in report["orders"]]
    assert got == expected and len(got) == 165
    raw = [(where, value) for d in deliveries for where, _, _, value in d["cells"]]
    for (where, value), order in zip(raw, report["orders"]):
        assert abs(order["quantity"] - value) < 1, where                    # each quantity is its cell, rounded
    assert list(report) == KEYS and all(list(o) == LINE_KEYS for o in report["orders"])


def test_each_delivery_adds_up_to_its_total(sample):
    report = extract_orders(sample)
    deliveries = read_on_its_own(sample)
    at = 0
    for d in deliveries:
        units = [o["quantity"] for o in report["orders"][at:at + len(d["cells"])]]
        assert sum(units) == d["total"] == sum(value for *_, value in d["cells"]), d["row"]
        at += len(d["cells"])
    assert len(deliveries) == 11 and at == 165
    assert sum(d["total"] for d in deliveries) == report["totals"]["quantity"] == 23625


def test_the_rounding(sample):
    """Rounding each cell on its own (half up, as Excel shows it) would miss the Total by 1 to 3 in 8 of the 11
    deliveries; 14 of the 165 quantities are 1 off that, so that every delivery fits."""
    report = extract_orders(sample)
    deliveries = read_on_its_own(sample)
    cells = [(where, value) for d in deliveries for where, _, _, value in d["cells"]]
    got = {where: order["quantity"] for (where, _), order in zip(cells, report["orders"])}
    assert {where: got[where] for where in ROW_19} == ROW_19 and sum(ROW_19.values()) == 1575
    moved = [where for where, value in cells if got[where] != half_up(value)]
    assert moved == MOVED and all(abs(got[where] - half_up(value)) == 1 for where, value in cells if where in MOVED)
    assert sum(1 for d in deliveries if sum(half_up(value) for *_, value in d["cells"]) != d["total"]) == 8
    assert half_up(Decimal("136.5")) == 137 and got["T19"] == 136


def test_report_of_the_sample(sample):
    report = extract_orders(sample)
    assert (report["status"], report["errors"], report["validation"]["failures"]) == ("PASS", [], [])
    assert report["message"] == ("Booking NXTB1373244: 165 order lines, 23,625 units, 7 styles, 9 POs, 11 deliveries; 2 "
                                 "delivery dates, 2026-02-20 to 2026-03-02. No errors (1 warning(s)).")
    assert report["orders"][0] == {"po": "KG8545774", "type": "Online", "delivery_no": "1", "style": "355889-PULL ON BROWN BG",
                                   "colour": "Brown", "size": "26 S", "item_option": "355-889-101",
                                   "delivery_date": "2026-03-02", "quantity": 40}
    assert (report["file"], report["supplier"], report["booking_ref"]) == ("D05273_NSL Bangladesh_NXTB1373244 1.xlsx",
                                                                           "D05273 NSL Bangladesh", "NXTB1373244")
    assert report["totals"] == {"lines": 165, "quantity": 23625, "styles": 7, "pos": 9, "deliveries": 11, "colours": 4,
                                "delivery_dates": 2, "undated_quantity": 0, "file_quantity": 23625}
    assert {o["colour"] for o in report["orders"]} == {"Brown", "Khaki", "Stone", "Black"}
    assert {o["type"] for o in report["orders"]} == {"Online", "Retail"}
    assert sorted({o["delivery_date"] for o in report["orders"]}) == ["2026-02-20", "2026-03-02"]
    assert {(o["po"], o["delivery_no"]) for o in report["orders"] if o["type"] == "Retail"} == {
        ("KG8545790", "1"), ("KG8545790", "2"), ("KG8545745", "1"), ("KG8545745", "2")}     # (G53 is the number 1)
    validation = report["validation"]
    assert (validation["file_quantity"], validation["order_quantity"], validation["not_used_quantity"]) == (23625, 23625, 0)
    assert report["source"] == {
        "sheet": "D05273 NSL Bangladesh", "header_row": 18, "rows": 22, "deliveries": 11, "hidden_rows": 0,
        "columns": {"po": {"header": "Contract No", "column": "F"}, "type": {"header": "Type", "column": "C"},
                    "delivery_no": {"header": "Delivery", "column": "G"},
                    "style": {"header": "Item Number + Item Description", "column": "D"},
                    "size": {"header": "Size", "column": "J"}, "quantity": {"header": "Quantity", "column": "J"},
                    "delivery_date": {"header": "Ex-Factory Date", "column": "H"},
                    "item_option": {"header": "Item / Option", "column": "J"}},
        "checked_with": {"header": "Total", "column": "I", "quantity": 23625}}
    assert (report["schema_version"], report["tool"]) == ("1", "next-so 1.0.0")


def test_the_one_warning(sample):
    warning, = extract_orders(sample)["warnings"]
    assert (warning["code"], warning["sheet"], warning["row"], warning["cell"]) == ("QUANTITY_ROUNDED",
                                                                                    "D05273 NSL Bangladesh", 19, "T19")
    assert warning["message"].startswith(
        "152 quantities of the file have decimals (Excel shows them rounded). They were rounded to whole pieces so that the "
        "sizes of each delivery add up to its Total. 14 differ from rounding the cell on its own: T19 (34 R): 136.5 -> 136 "
        "(on its own 137); L53 (28 S): 283.5 -> 283 (on its own 284); O53 (34 S): 201.6 -> 201 (on its own 202); ")
    assert "L99 (28 S): 135.45 -> 136 (on its own 135)" in warning["message"]
    assert warning["message"].endswith("; M115 (32 L): 115.5 -> 115 (on its own 116); and 4 more.")


def test_the_merchandisers_own_sheet_is_never_read(sample):
    """Sheet1 is a summary made by hand: Desc. and Contract swapped, 355967 called KHAKI, KG8545745-1 twice."""
    report = extract_orders(sample)
    assert {o["colour"] for o in report["orders"] if o["style"].startswith("355967")} == {"Black"}
    assert all("-1" not in o["po"] for o in report["orders"]) and "Sheet1" not in json.dumps(report)
    book = openpyxl.load_workbook(sample)
    del book["D05273 NSL Bangladesh"]
    data = to_bytes(book)
    assert not is_order_file(data) and is_order_file(sample)
    with pytest.raises(InputFileError, match=r"is a Next Contract Confirmation Report: .* Sheets: 'Sheet1'\."):
        extract_orders(data, name="summary.xlsx")


def test_the_test_files_have_the_layout_of_the_sample(sample):
    """helpers.workbook writes the sample's layout cell for cell (the codes of the other items aside): the edge case tests
    read files that look like Next's."""
    real = openpyxl.load_workbook(sample).worksheets[0]

    def sizes(first, second):
        return [real.cell(first, c).value for c in range(11, 21)] + [real.cell(second, c).value for c in range(11, 16)]
    items = [
        Item(355889, "PULL ON BROWN BG", [Delivery(sizes(19, 23), "KG8545774", "Online", "1", DAY, 1575)]),
        Item(355909, "PULL ON KHAKI BG", [Delivery(sizes(37, 41), "KG8545787", "Online", "1", OTHER_DAY, 1050),
                                          Delivery(sizes(53, 57), "KG8545790", "Retail", 1, OTHER_DAY, 3150, page=True),
                                          Delivery(sizes(65, 69), "KG8545790", "Retail", "2", OTHER_DAY, 5250)]),
        Item(355955, "PULL ON STONE BG", [Delivery(sizes(83, 87), "KG8545800", "Online", "1", OTHER_DAY, 1575),
                                          Delivery(sizes(99, 103), "KG8545745", "Retail", "1", OTHER_DAY, 1575, page=True),
                                          Delivery(sizes(111, 115), "KG8545745", "Retail", "2", OTHER_DAY, 1575)]),
        Item(355967, "PULL ON BLACK BG", [Delivery(sizes(129, 133), "KG8545826", "Online", "1", DAY, 1575)]),
        Item(682573, "PULL ON BLACK RX", [Delivery(sizes(147, 151), "KG8545813", "Online", "1", DAY, 2100)]),
        Item(682623, "PULL ON STONE RX", [Delivery(sizes(165, 169), "KG8545758", "Online", "1", DAY, 2100)]),
        Item(683197, "PULL ON BROWN RX", [Delivery(sizes(183, 187), "KG8545761", "Online", "1", DAY, 2100)]),
    ]
    book, where = workbook(items)
    ws = book.active
    for row in range(1, real.max_row + 1):
        for column in range(1, real.max_column + 1):
            mine, theirs = ws.cell(row, column).value, real.cell(row, column).value
            theirs = None if theirs == "" else theirs                          # (D12, E25: blank texts)
            if isinstance(theirs, str) and theirs.count("-") == 2 and theirs[:3].isdigit():
                assert mine[:8] == theirs[:8], (row, column)                  # an Item / Option code: the item part
            else:
                assert mine == (theirs.date() if hasattr(theirs, "date") else theirs), (row, column)
    assert sorted(map(str, ws.merged_cells.ranges)) == sorted(map(str, real.merged_cells.ranges))
    assert [w["data"] for w in where] == [19, 37, 53, 65, 83, 99, 111, 129, 147, 165, 183]
    mine = extract_orders(to_bytes(book), name="copy.xlsx")
    theirs = extract_orders(sample)
    assert [o["quantity"] for o in mine["orders"]] == [o["quantity"] for o in theirs["orders"]]
    assert (mine["message"], mine["warnings"][0]["message"]) == (theirs["message"], theirs["warnings"][0]["message"])


def test_bytes_and_a_file_object(sample):
    from_path = extract_orders(sample)
    from_bytes = extract_orders(sample.read_bytes(), name="order.xlsx")
    from_file = extract_orders(io.BytesIO(sample.read_bytes()), name="upload.xlsx")
    assert (from_bytes["file"], from_file["file"]) == ("order.xlsx", "upload.xlsx")
    assert from_bytes["orders"] == from_file["orders"] == from_path["orders"]
    assert json.loads(to_json(from_path)) == from_path
