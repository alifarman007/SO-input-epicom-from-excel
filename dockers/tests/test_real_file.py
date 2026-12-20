"""The real Liverpool file: every figure here was checked against the sheet EPIC."""

import json
from collections import Counter, defaultdict

from dockers_so import extract_orders, to_json

KEYS = ["status", "message", "file", "account", "account_name", "orders", "totals", "validation", "errors",
        "warnings", "source", "schema_version", "tool", "generated_at"]
LINE_KEYS = ["po", "style", "upc", "colour", "size", "delivery_date", "quantity"]


def test_status_message_and_keys(report, sample_file):
    assert list(report) == KEYS
    assert report["status"] == "PASS"
    assert report["message"] == ("503 order lines, 122,764 units: 6 styles, 30 POs; delivery date 2026-09-30. "
                                 "No errors (2 warning(s)).")
    assert report["file"] == sample_file.name
    assert (report["account"], report["account_name"]) == ("liverpool", "Liverpool")
    assert report["schema_version"] == "1" and report["tool"] == "dockers-so 1.0.0"
    assert report["errors"] == []


def test_first_and_last_line(report):
    assert report["orders"][0] == {"po": "EPICH1270001", "style": "0032D", "upc": "198627125845",
                                   "colour": "193923 NAVY BLAZER", "size": "3030", "delivery_date": "2026-09-30",
                                   "quantity": 2}
    assert report["orders"][-1] == {"po": "CORE0001CI", "style": "84467", "upc": "193238850445",
                                    "colour": "C87582 COOL SLATE", "size": "4232", "delivery_date": "2026-09-30",
                                    "quantity": 81}


def test_totals_and_units(report):
    assert len(report["orders"]) == 503
    assert report["totals"] == {"lines": 503, "quantity": 122764, "styles": 6, "pos": 30, "delivery_dates": 1,
                                "undated_quantity": 0}
    per_style: dict[str, int] = defaultdict(int)
    per_po: dict[str, int] = defaultdict(int)
    for line in report["orders"]:
        per_style[line["style"]] += line["quantity"]
        per_po[line["po"]] += line["quantity"]
    assert dict(per_style) == {"0032D": 8864, "59409": 12080, "79488": 28812, "84467": 25995, "A5210": 45512,
                               "A6779": 1501}
    assert per_po["EPICH1270001"] == 1500 and per_po["EPICH1270002"] == 2303 and per_po["CORE0001CI"] == 12141
    counts = Counter(line["po"] for line in report["orders"])
    assert counts["EPICH1270001"] == 17 and counts["EPICH1270002"] == 17 and counts["CORE0001CI"] == 64


def test_every_line_has_the_right_keys_and_types(report):
    for line in report["orders"]:
        assert list(line) == LINE_KEYS
        for key in ("po", "style", "colour", "size", "delivery_date"):
            assert isinstance(line[key], str) and line[key] and not line[key].endswith(".0")
        assert line["upc"] is None or (isinstance(line["upc"], str) and len(line["upc"]) in (12, 13))
        assert isinstance(line["quantity"], int) and line["quantity"] > 0


def test_missing_upc_is_on_po_4_only(report):
    empty = [line for line in report["orders"] if line["upc"] is None]
    assert len(empty) == 17 and {line["po"] for line in empty} == {"EPICH1270004"}


def test_warnings(report):
    assert [w["code"] for w in report["warnings"]] == ["HIDDEN_ROWS", "MISSING_UPC"]
    hidden, upc = report["warnings"]
    assert hidden["message"] == ("292 of the 503 data rows are hidden in sheet 'EPIC' (a filter, or hidden rows). "
                                 "They are read all the same: the order lines hold every row.")
    assert upc["message"] == "17 order lines have no UPC (rows 54-70)."
    assert (upc["sheet"], upc["row"], upc["cell"]) == ("EPIC", 54, "H54")


def test_source(report):
    assert report["source"] == {
        "sheet": "EPIC", "header_row": 2, "rows": 503, "hidden_rows": 292,
        "columns": {"po": {"header": "PO", "column": "E"}, "style": {"header": "Style", "column": "B"},
                    "upc": {"header": "UPC", "column": "H"}, "colour": {"header": "Color", "column": "F"},
                    "size": {"header": "SIZE", "column": "K"},
                    "delivery_date": {"header": "Dalivery Date", "column": "J"},
                    "quantity": {"header": "Final QTY", "column": "L"}},
        "not_used": [{"header": "Size 1", "column": "M"}, {"header": "Booking Qty", "column": "N", "quantity": 129017}],
    }
    assert "quantity_column" not in report["source"]


def test_validation(report):
    check = report["validation"]
    assert (check["file_quantity"], check["order_quantity"], check["not_used_quantity"]) == (122764, 122764, 0)
    assert check["failures"] == [] and check["note"]


def test_json_round_trip(report):
    assert json.loads(to_json(report)) == report
    assert list(json.loads(to_json(report, compact=True))) == KEYS


def test_same_result_from_bytes_and_a_binary_file(report, sample_file):
    data = sample_file.read_bytes()
    from_bytes = extract_orders(data, name="x.xlsx")
    with open(sample_file, "rb") as handle:
        from_file = extract_orders(handle, name="y.xlsx")
    assert from_bytes["file"] == "x.xlsx" and from_file["file"] == "y.xlsx"
    for other in (from_bytes, from_file):
        assert other["orders"] == report["orders"] and other["warnings"] == report["warnings"]
        assert other["source"] == report["source"]
