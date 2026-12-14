"""The real forecast export "F1-- Forecast Epic 1202.xlsx": sheet Detail, Export Date 1/12/2026 (text, day
first), header on row 7, 88 style/colour pairs x (Open POs, Req Receipts), units in "May 27 (Units)"."""

import json
import math
from datetime import datetime
from fractions import Fraction

from helpers import IMAGE_RATIO, codes, sizes_of
from quince_so import __version__, extract_orders, to_json

STYLE_UNITS = {  # May 27, Open POs + Req Receipts, in file order
    "W-LKT-54": 9461, "W-LKT-117": 640, "W-LKT-119": 8146, "W-LKT-13": 9029, "W-LKT-10189": 0, "W-DRS-63": 2180,
    "W-LKT-12": 10093, "W-SHT-31": 3507, "W-PNT-181": 3092, "W-PNT-236": 10409, "W-PNT-268": 8579,
    "W-HKT-40": 13677, "W-HKT-44": 8149, "W-HKT-46": 3426,
}
WHITE = [("XS", 222), ("S", 636), ("M", 695), ("L", 421), ("XL", 183)]     # W-LKT-54 White, 2,157 units
REPORT_KEYS = ["status", "message", "file", "orders", "totals", "size_ratio", "validation", "errors", "warnings",
               "styles", "source", "schema_version", "tool", "generated_at"]


def test_without_a_size_ratio_there_are_no_order_lines_yet(no_ratio_report):
    report = no_ratio_report
    assert report["status"] == "CHECK FAILED" and report["orders"] == []
    assert codes(report, "errors") == ["SIZE_RATIO_MISSING"] and report["warnings"] == []
    assert report["totals"] == {"lines": 0, "quantity": 0, "styles": 0, "delivery_dates": 0, "file_quantity": 90_388}
    assert report["size_ratio"] is None and report["file"] == "F1-- Forecast Epic 1202.xlsx"
    validation = report["validation"]
    assert (validation["file_quantity"], validation["order_quantity"], validation["not_split_quantity"],
            validation["failures"]) == (90_388, 0, 90_388, [])
    message = report["errors"][0]["message"]
    assert "13 styles, 90,388 units" in message
    assert all(f"{style} ({units:,})" in message for style, units in STYLE_UNITS.items() if units)
    assert "W-LKT-10189" not in message                              # no units in May 27: needs no ratio
    assert report["message"].startswith("No order lines yet: the file has 90,388 units in 13 style(s) (66 colours)")


def test_source_facts(no_ratio_report):
    assert no_ratio_report["source"] == {
        "sheet": "Detail", "header_row": 7, "rows": 176,
        "quantity_column": {"header": "May 27 (Units)", "column": "L", "month": "2027-05", "quantity": 90_388},
        "other_quantity_columns": [{"header": "Apr 27 (Units)", "column": "K", "month": "2027-04",
                                    "quantity": 36_918}],          # read, not used
        "export_date": {"cell": "B3", "text": "1/12/2026", "date": "2026-12-01", "read_as": "day/month/year"},
        "attributes": {"Open POs": 233, "Req Receipts": 90_155},
    }


def test_styles_and_colours_in_file_order(no_ratio_report):
    styles = no_ratio_report["styles"]
    assert {s["style"]: s["quantity"] for s in styles} == STYLE_UNITS
    assert [s["style"] for s in styles] == list(STYLE_UNITS)
    assert styles[0]["product_name"] == "Women's Flowknit Breeze Long Sleeve Top"
    colours = [c for s in styles for c in s["colours"]]
    assert len(colours) == 88 and sum(1 for c in colours if c["quantity"]) == 66
    assert all(len(c["rows"]) == 2 and list(c["attributes"]) == ["Open POs", "Req Receipts"] for c in colours)
    assert all(s["ratio"] is None and s["lines"] == 0 for s in styles) and all(c["sizes"] is None for c in colours)
    # the only Open POs units in the file: row 148
    with_open_pos = [(s["style"], c) for s in styles for c in s["colours"] if c["attributes"]["Open POs"]]
    assert with_open_pos == [("W-HKT-40", {"colour": "Dark Taupe", "quantity": 1406,
                                           "attributes": {"Open POs": 233, "Req Receipts": 1173},
                                           "rows": [148, 149], "sizes": None})]


def test_the_ratio_of_the_mail(image_report):
    report = image_report
    assert report["status"] == "PASS" and report["errors"] == [] and report["warnings"] == []
    assert report["totals"] == {"lines": 330, "quantity": 90_388, "styles": 13, "delivery_dates": 1,
                                "file_quantity": 90_388}
    assert {line["delivery_date"] for line in report["orders"]} == {"2026-12-01"}
    assert sizes_of(report, "W-LKT-54", "White") == WHITE
    assert sizes_of(report, "W-HKT-40", "Dark Taupe") == [("XS", 145), ("S", 415), ("M", 453), ("L", 274),
                                                          ("XL", 119)]     # 233 Open POs + 1,173 Req Receipts
    assert report["size_ratio"] == {"*": IMAGE_RATIO}
    validation = report["validation"]
    assert (validation["order_quantity"], validation["not_split_quantity"], validation["failures"]) == (90_388, 0, [])
    assert report["message"] == ("330 order lines, 90,388 units: 13 style(s) (66 colours) split into sizes by the "
                                 "size ratio; delivery date 2026-12-01. No errors (0 warning(s)).")


def test_every_colour_adds_up_and_the_lines_follow_the_file(image_report):
    report = image_report
    expected_lines = []
    for style in report["styles"]:
        assert style["ratio"] == (IMAGE_RATIO if style["quantity"] else None)
        assert style["lines"] == sum(len(c["sizes"] or []) for c in style["colours"])
        for colour in style["colours"]:
            if not colour["quantity"]:
                assert colour["sizes"] is None
                continue
            sizes = colour["sizes"]
            assert sum(s["quantity"] for s in sizes) == colour["quantity"]
            assert [s["size"] for s in sizes] == ["XS", "S", "M", "L", "XL"]     # XXL / XXXL are 0%: no line
            for s in sizes:                                                         # within a unit of the exact share
                share = Fraction(colour["quantity"]) * Fraction(str(IMAGE_RATIO[s["size"]])) / 100
                assert s["quantity"] in (math.floor(share), math.ceil(share))
            expected_lines += [(style["style"], colour["colour"], s["size"], "2026-12-01", s["quantity"])
                               for s in sizes]
    assert [tuple(line.values()) for line in report["orders"]] == expected_lines
    assert all(list(line) == ["style", "colour", "size", "delivery_date", "quantity"] for line in report["orders"])
    assert all(isinstance(line["quantity"], int) and line["quantity"] > 0 for line in report["orders"])
    assert len({(line["style"], line["colour"], line["size"]) for line in report["orders"]}) == 330
    styles_in_order = list(dict.fromkeys(line["style"] for line in report["orders"]))
    assert styles_in_order == [s for s, units in STYLE_UNITS.items() if units]


def test_report_keys_in_order(no_ratio_report, image_report):
    report = image_report
    assert list(report) == REPORT_KEYS
    assert list(report["totals"]) == ["lines", "quantity", "styles", "delivery_dates", "file_quantity"]
    assert list(report["validation"]) == ["note", "file_quantity", "order_quantity", "not_split_quantity", "failures"]
    assert list(report["styles"][0]) == ["style", "product_name", "quantity", "ratio", "lines", "colours"]
    assert list(report["styles"][0]["colours"][0]) == ["colour", "quantity", "attributes", "rows", "sizes"]
    assert list(report["styles"][0]["colours"][0]["sizes"][0]) == ["size", "quantity"]
    assert list(report["source"]) == ["sheet", "header_row", "rows", "quantity_column", "other_quantity_columns",
                                      "export_date", "attributes"]
    assert list(report["source"]["quantity_column"]) == ["header", "column", "month", "quantity"]
    assert list(report["source"]["export_date"]) == ["cell", "text", "date", "read_as"]
    assert list(no_ratio_report["errors"][0]) == ["code", "sheet", "row", "cell", "style", "message"]
    assert report["schema_version"] == "1" and report["tool"] == f"quince-so {__version__}"
    assert datetime.fromisoformat(report["generated_at"]).utcoffset() is not None
    assert json.loads(to_json(report)) == report


def test_a_style_ratio_overrides_the_star_ratio(sample_file):
    report = extract_orders(sample_file, size_ratios={" w-lkt-54 ": {"S": 50, "M": 50}, "*": IMAGE_RATIO})
    assert report["status"] == "PASS" and report["warnings"] == []
    assert sizes_of(report, "W-LKT-54", "White") == [("S", 1079), ("M", 1078)]   # 1,078.5 each: S is given first
    assert {line["size"] for line in report["orders"] if line["style"] == "W-LKT-54"} == {"S", "M"}
    assert {line["size"] for line in report["orders"] if line["style"] != "W-LKT-54"} == {"XS", "S", "M", "L", "XL"}
    assert report["totals"]["lines"] == 330 - 35 + 14 and report["totals"]["quantity"] == 90_388
    lkt54 = next(s for s in report["styles"] if s["style"] == "W-LKT-54")
    assert lkt54["ratio"] == {"S": 50, "M": 50} and lkt54["lines"] == 14
    assert report["size_ratio"] == {"w-lkt-54": {"S": 50, "M": 50}, "*": IMAGE_RATIO}


def test_styles_without_a_ratio_fail_the_check_and_are_not_split(sample_file):
    report = extract_orders(sample_file, size_ratios={"W-LKT-54": IMAGE_RATIO, "W-HKT-40": IMAGE_RATIO})
    assert report["status"] == "CHECK FAILED"
    assert codes(report, "errors") == ["SIZE_RATIO_MISSING"] and report["warnings"] == []
    message = report["errors"][0]["message"]
    missing = {style: units for style, units in STYLE_UNITS.items() if units and style not in ("W-LKT-54", "W-HKT-40")}
    assert message.startswith("No size ratio for 11 styles with units: ")
    assert all(f"{style} ({units:,})" in message for style, units in missing.items())
    assert "W-LKT-54" not in message and "W-HKT-40" not in message and "W-LKT-10189" not in message
    assert f"({sum(missing.values()):,} units in all)" in message
    assert {line["style"] for line in report["orders"]} == {"W-LKT-54", "W-HKT-40"}
    assert report["totals"] == {"lines": 35 + 30, "quantity": 9461 + 13_677, "styles": 2, "delivery_dates": 1,
                                "file_quantity": 90_388}
    validation = report["validation"]
    assert validation["not_split_quantity"] == sum(missing.values()) == 90_388 - 9461 - 13_677
    assert validation["order_quantity"] + validation["not_split_quantity"] == validation["file_quantity"]
    assert validation["failures"] == []
    assert all(s["ratio"] is None and s["lines"] == 0 for s in report["styles"] if s["style"] in missing)


def test_a_ratio_for_a_style_not_in_the_file_is_a_warning(sample_file):
    report = extract_orders(sample_file, size_ratios={"*": IMAGE_RATIO, "W-XYZ-1": {"M": 100},
                                                      "W-LKT-10189": {"M": 100}})   # in the file, 0 units
    assert report["status"] == "PASS" and report["totals"]["lines"] == 330
    assert codes(report) == ["SIZE_RATIO_UNUSED"]
    assert "W-XYZ-1" in report["warnings"][0]["message"] and "W-LKT-10189" not in report["warnings"][0]["message"]


def test_bytes_give_the_same_orders(sample_file, image_report):
    report = extract_orders(sample_file.read_bytes(), name="upload 1202.xlsx", size_ratios={"*": IMAGE_RATIO})
    assert report["file"] == "upload 1202.xlsx"
    assert report["orders"] == image_report["orders"] and report["source"] == image_report["source"]
