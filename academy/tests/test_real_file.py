"""The real Academy file: every figure here was checked against the sheet, read a second time with openpyxl."""

import json
from collections import Counter, defaultdict

import openpyxl
import pytest

from academy_so import extract_orders, to_json

KEYS = ["status", "message", "file", "orders", "totals", "validation", "errors", "warnings", "source",
        "schema_version", "tool", "generated_at"]
LINE_KEYS = ["po", "style", "colour", "size", "delivery_date", "quantity"]
SIZES = ["XSMALL", "SMALL", "MEDIUM", "LARGE", "XLARGE", "XXLARGE"]


@pytest.fixture(scope="module")
def book(sample_file):
    return openpyxl.load_workbook(sample_file, data_only=True)


@pytest.fixture(scope="module")
def rows(book):
    """The data rows as openpyxl reads them: heading -> value."""
    header, *data = book["Complex Pack Item Details"].iter_rows(values_only=True)
    return [dict(zip(header, row)) for row in data]


def test_status_message_and_keys(report, sample_file):
    assert list(report) == KEYS
    assert report["status"] == "PASS" and report["errors"] == [] and report["warnings"] == []
    assert report["message"] == ("360 order lines, 37,236 units (23,700 non-pack + 13,536 in packs): 4 styles, 60 POs; "
                                 "6 delivery dates, 2027-05-10 to 2027-10-06. No errors (0 warning(s)).")
    assert report["file"] == sample_file.name
    assert report["schema_version"] == "1" and report["tool"] == "academy-so 1.0.0"


def test_totals(report):
    assert report["totals"] == {"lines": 360, "quantity": 37236, "styles": 4, "pos": 60, "delivery_dates": 6,
                                "undated_quantity": 0}
    per_style = Counter()
    for line in report["orders"]:
        per_style[line["style"]] += line["quantity"]
    assert per_style == {"SGMGWF1520": 7620, "190512": 10416, "191178": 15624, "183943": 3576}


def test_the_first_po(report):
    """PO 13356579: rows 2-5 are a pack (1 S, 2 M, 2 L, 1 XL, 160 packs), rows 6-11 the units ordered on their own."""
    same = {"po": "13356579", "style": "190512", "colour": "WINDSOR WINE RUSTIC PLAID", "delivery_date": "2027-06-09"}
    assert [{key: line[key] for key in same} for line in report["orders"][:6]] == [same] * 6
    assert [(line["size"], line["quantity"]) for line in report["orders"][:6]] == [
        ("XSMALL", 192), ("SMALL", 160 + 96), ("MEDIUM", 320 + 144), ("LARGE", 320 + 120), ("XLARGE", 160 + 120),
        ("XXLARGE", 168)]


def test_every_line_against_openpyxl(report, rows):
    """The same grouping, done on the rows of another reader."""
    wanted = defaultdict(int)
    for row in rows:
        wanted[(str(row["PURCHASE ORDER"]), row["VPN (Component)"], row["SUPP DIFF 1"], row["DIFF 2"],
                row["NOT BEFORE"].date().isoformat())] += row["Total Item Eaches"]
    found = {tuple(line[key] for key in LINE_KEYS[:-1]): line["quantity"] for line in report["orders"]}
    assert len(found) == len(report["orders"]) == 360        # no line is there twice
    assert found == dict(wanted)
    assert sum(row["UOP QTY"] for row in rows) == 33124      # (what the wrong column would give)


def test_every_line_against_the_pivots_of_the_file(report, book):
    """The sheet Pivot (never read by academy_so) has the units per style, colour and delivery date."""
    pivot = book["Pivot"]
    found = Counter()
    for line in report["orders"]:
        found[(line["style"], line["colour"], line["delivery_date"])] += line["quantity"]
    wanted = {}
    for title, first, last in ((12, 14, 15), (41, 43, 47), (76, 78, 79)):    # its three tables by VPN (Component)
        dates = {c.column: c.value.date().isoformat() for c in pivot[title] if hasattr(c.value, "date")}
        for r in range(first, last + 1):
            for column, day in dates.items():
                if pivot.cell(r, column).value:
                    wanted[(str(pivot.cell(r, 1).value), pivot.cell(r, 2).value, day)] = pivot.cell(r, column).value
    assert sum(wanted.values()) == 37236
    assert dict(found) == wanted


def test_every_line_has_the_right_keys_and_types(report):
    for line in report["orders"]:
        assert list(line) == LINE_KEYS
        assert all(isinstance(line[key], str) and line[key] for key in LINE_KEYS[:-1])
        assert line["po"].isdigit() and len(line["po"]) == 8
        assert line["style"] in {"SGMGWF1520", "190512", "191178", "183943"}          # never the number of a pack
        assert isinstance(line["quantity"], int) and line["quantity"] > 0


def test_the_sizes_of_a_po_are_in_size_order(report):
    sizes = defaultdict(list)
    for line in report["orders"]:
        sizes[line["po"]].append(line["size"])
    assert len(sizes) == 60 and all(found == SIZES for found in sizes.values())
    assert list(sizes)[:3] == ["13356579", "13356580", "13356581"]                    # the POs: as in the file


def test_source_and_validation(report):
    assert report["source"] == {
        "sheet": "Complex Pack Item Details", "header_row": 1, "rows": 514, "hidden_rows": 0, "pack_rows": 157,
        "pack_quantity": 13536,
        "columns": {"po": {"header": "PURCHASE ORDER", "column": "B"},
                    "style": {"header": "VPN (Component)", "column": "AK"},
                    "colour": {"header": "SUPP DIFF 1", "column": "AI"}, "size": {"header": "DIFF 2", "column": "AF"},
                    "delivery_date": {"header": "NOT BEFORE", "column": "V"},
                    "quantity": {"header": "Total Item Eaches", "column": "BG"}},
        "not_used": [{"header": "VPN", "column": "AJ"}, {"header": "UOP QTY", "column": "BD"}],
    }
    check = report["validation"]
    assert (check["file_quantity"], check["order_quantity"], check["not_used_quantity"]) == (37236, 37236, 0)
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
        assert other["orders"] == report["orders"] and other["source"] == report["source"]
