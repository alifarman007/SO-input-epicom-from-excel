"""The user's two real files. Every line is compared with a second reading of the sheet, written on its own here."""

import json

import openpyxl
import pytest

from kiabi_so import extract_orders, to_json

KEYS = ["status", "message", "file", "style", "style_in_file_name", "orders", "totals", "validation", "errors", "warnings",
        "source", "schema_version", "tool", "generated_at"]
LINE_KEYS = ["shipment", "style", "colour", "size", "delivery_date", "quantity"]


def read_on_its_own(path, colour, confirmed, sizes):
    """{(shipment, colour, size, date): units} of the rows with a confirmed quantity, from the cells: shipment in A and the
    date in I, both merged."""
    ws = openpyxl.load_workbook(path).worksheets[0]
    start = {}                                              # cell -> the first cell of its merged range
    for area in ws.merged_cells.ranges:
        for row, column in area.cells:
            start[row, column] = (area.min_row, area.min_col)

    def value(row, column):
        return ws.cell(*start.get((row, column), (row, column))).value
    found = {}
    for row in range(4, ws.max_row + 1):
        for part in (value(row, sizes) or "").split(";") if value(row, confirmed) else ():
            size, units = part.split(":") if part.strip() else (None, None)
            if size:
                key = (value(row, 1), value(row, colour), size.strip(), value(row, 9).date().isoformat())
                assert key not in found
                found[key] = int(units)
    return found


@pytest.mark.parametrize("style, colour, confirmed, sizes, count, units", [
    ("FKS27SDBROD", 14, 16, 35, 100, 103339),              # Colorway N, Supplier Confirmed Qty P, size breakdown AI
    ("FSW26PBAGGY", 13, 15, 29, 336, 125162),              # Colorway M, Supplier Confirmed Qty O, size breakdown AC
])
def test_every_line(sample, style, colour, confirmed, sizes, count, units):
    report = extract_orders(sample(style))
    expected = read_on_its_own(sample(style), colour, confirmed, sizes)
    got = {(o["shipment"], o["colour"], o["size"], o["delivery_date"]): o["quantity"] for o in report["orders"]}
    assert got == expected and len(report["orders"]) == len(expected) == count
    assert sum(expected.values()) == report["totals"]["quantity"] == units
    assert {o["style"] for o in report["orders"]} == {style} == {report["style"]}
    assert list(report) == KEYS and all(list(o) == LINE_KEYS for o in report["orders"])


def test_report_of_fsw26pbaggy(sample):
    """The sizes of every row add up to what the supplier confirmed."""
    report = extract_orders(sample("FSW26PBAGGY"))
    assert (report["status"], report["errors"], report["warnings"], report["validation"]["failures"]) == ("PASS", [], [], [])
    assert report["message"] == ("Style FSW26PBAGGY: 336 order lines, 125,162 units, 18 shipments, 7 colours; 9 delivery "
                                 "dates, 2026-09-21 to 2027-03-02. No errors (0 warning(s)).")
    first = [(o["colour"], o["size"], o["quantity"]) for o in report["orders"][:6]]      # "34:190; 40:278; 38:288; ..."
    assert first == [("ACID_GREY", "34", 190), ("ACID_GREY", "36", 246), ("ACID_GREY", "38", 288),
                     ("ACID_GREY", "40", 278), ("ACID_GREY", "42", 287), ("ACID_GREY", "44", 275)]
    assert report["totals"] == {"lines": 336, "quantity": 125162, "confirmed_quantity": 125162, "shipments": 18, "colours": 7,
                                "delivery_dates": 9, "undated_quantity": 0}
    assert report["source"]["header_row"] == 2 and report["source"]["columns"]["size"]["column"] == "AC"
    assert report["source"]["checked_with"] == {"header": "Supplier Confirmed Qty", "column": "O", "quantity": 125162}


def test_report_of_fks27sdbrod(sample):
    """30 of its 34 rows wait for the supplier to accept a change: their sizes are not those of the confirmed quantity."""
    report = extract_orders(sample("FKS27SDBROD"))
    assert (report["file"], report["style"], report["style_in_file_name"]) == ("FKS27SDBROD@EA1601.xlsx", "FKS27SDBROD",
                                                                               "FKS27SDBROD")
    assert report["status"] == "CHECK FAILED"
    assert "100 order lines, 103,339 units (supplier confirmed: 190,692), 4 shipments" in report["message"]
    assert report["orders"][0] == {"shipment": "005", "style": "FKS27SDBROD", "colour": "DBL DAISY", "size": "3A",
                                   "delivery_date": "2027-02-02", "quantity": 349}     # the negotiated date, not 01-25
    assert [o["size"] for o in report["orders"][:10]] == ["3A", "4A", "5A", "6A", "7A", "8A", "9A", "10A", "12A", "14A"]
    error, = report["errors"]
    assert (error["code"], error["row"], error["cell"]) == ("MISSING_SIZES", 12, "AI12")
    assert error["message"].startswith("Rows 12-13, 15-17, 19: 36,790 units in 'Supplier Confirmed Qty' but no size")
    failure, = report["validation"]["failures"]
    assert failure["code"] == "ROW_TOTAL" and "The sizes of 6 rows" in failure["message"]
    assert "row 4 DBL DAISY: sizes 5,400, confirmed 12,588" in failure["message"]
    pending, nothing = report["warnings"]
    assert (pending["code"], nothing["code"]) == ("PENDING_ACCEPT", "NOT_CONFIRMED")
    assert pending["message"].startswith("30 of the 34 rows do not fit") and "Rows 20-37: " in nothing["message"]
    assert (report["validation"]["file_quantity"], report["validation"]["not_used_quantity"]) == (190692, 36790)


def test_bytes_and_a_typed_style(sample):
    path = sample("FSW26PBAGGY")
    from_path = extract_orders(path)
    from_bytes = extract_orders(path.read_bytes(), name="order.xlsx", style=" fsw26pbaggy ")
    assert (from_bytes["file"], from_bytes["style"], from_bytes["style_in_file_name"]) == ("order.xlsx", "FSW26PBAGGY", None)
    assert from_bytes["orders"] == from_path["orders"]
    assert json.loads(to_json(from_path)) == from_path
