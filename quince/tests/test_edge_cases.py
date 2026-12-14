"""Edge cases on small generated forecast workbooks: the row checks, the Export Date, where the header and the
month columns are, which sheet is read, the size ratio and the kinds of input."""

import json
from datetime import date, datetime

import pytest

import quince_so.builder
from helpers import (DELIVERY, HALVES, HEADER, IMAGE_RATIO, codes, data_row, forecast, lines, pair, titles,
                     workbook)
from quince_so import InputFileError, QuinceError, SizeRatioError, extract_orders, to_json, write_json

RED = [("W-1", "Red", "S", 5), ("W-1", "Red", "M", 5)]          # 10 units split 50 / 50


def run(rows, *, ratio=HALVES, **kwargs):
    return extract_orders(forecast(rows, **kwargs), name="forecast.xlsx", size_ratios=ratio)


def month_row(style, colour, attribute, *units):
    """A data row whose month columns (from K) hold ``units``."""
    return [*data_row(style, colour, None, attribute=attribute)[:10], *units]


# --- quantities, ratio and order lines ----------------------------------------------------------

def test_open_pos_and_req_receipts_are_added_and_split_by_the_ratio():
    report = run(pair("W-1", "White", 1173, 233) + pair("W-1", "Black", 100) + pair("W-2", "Navy", 10),
                 ratio={"*": IMAGE_RATIO})
    assert report["status"] == "PASS" and report["errors"] == [] and report["warnings"] == []
    sizes = ("XS", "S", "M", "L", "XL")
    assert lines(report) == ([("W-1", "White", s, q) for s, q in zip(sizes, (145, 415, 453, 274, 119))]
                             + [("W-1", "Black", s, q) for s, q in zip(sizes, (10, 30, 32, 20, 8))]
                             + [("W-2", "Navy", s, q) for s, q in zip(sizes, (1, 3, 3, 2, 1))])
    assert {line["delivery_date"] for line in report["orders"]} == {DELIVERY}
    assert report["totals"] == {"lines": 15, "quantity": 1516, "styles": 2, "delivery_dates": 1, "file_quantity": 1516}
    white = report["styles"][0]["colours"][0]
    assert (white["quantity"], white["attributes"], white["rows"]) == (1406, {"Open POs": 233, "Req Receipts": 1173},
                                                                       [8, 9])
    assert white["sizes"] == [{"size": s, "quantity": q} for s, q in zip(sizes, (145, 415, 453, 274, 119))]
    assert report["source"]["attributes"] == {"Open POs": 233, "Req Receipts": 1283}
    assert (report["source"]["rows"], report["file"]) == (6, "forecast.xlsx")


def test_lines_follow_the_file_order_and_the_order_of_the_ratio_sizes():
    report = run(pair("B-2", "Red", 10) + pair("A-1", "Blue", 10) + pair("B-2", "Green", 10),
                 ratio={"*": {"L": 20, "S": 30, "M": 50}})
    assert lines(report) == [(style, colour, size, n) for style, colour in (("B-2", "Red"), ("B-2", "Green"),
                                                                            ("A-1", "Blue"))
                             for size, n in (("L", 2), ("S", 3), ("M", 5))]
    assert [s["style"] for s in report["styles"]] == ["B-2", "A-1"]


def test_sizes_and_colours_without_units_have_no_line():
    report = run(pair("W-1", "White", 1) + pair("W-1", "Black", 0) + pair("W-1", "Grey", None, None),
                 ratio={"*": IMAGE_RATIO})
    assert report["status"] == "PASS" and report["errors"] == []          # blank unit cells are 0
    assert lines(report) == [("W-1", "White", "M", 1)]                     # 1 unit: the largest share; XXL 0%
    assert [(c["colour"], c["quantity"], c["sizes"]) for c in report["styles"][0]["colours"]] == [
        ("White", 1, [{"size": "M", "quantity": 1}]), ("Black", 0, None), ("Grey", 0, None)]


def test_a_style_without_units_needs_no_ratio():
    rows = pair("A-1", "Red", 10) + pair("Z-9", "Red", 0)
    report = run(rows, ratio={"A-1": {"S": 50, "M": 50}})
    assert report["status"] == "PASS" and report["errors"] == [] and report["warnings"] == []
    assert [(s["style"], s["quantity"], s["ratio"], s["lines"]) for s in report["styles"]] == [
        ("A-1", 10, {"S": 50, "M": 50}, 2), ("Z-9", 0, None, 0)]
    report = run(rows, ratio={"A-1": {"S": 50, "M": 50}, "Z-9": {"M": 100}})
    assert report["warnings"] == []                                         # Z-9 is in the file


@pytest.mark.parametrize("ratio", [None, {}])
def test_without_a_size_ratio_there_are_no_lines_and_the_check_fails(ratio):
    report = run(pair("A-1", "Red", 10) + pair("B-2", "Blue", 5, 2), ratio=ratio)
    assert report["status"] == "CHECK FAILED" and report["orders"] == []
    assert codes(report, "errors") == ["SIZE_RATIO_MISSING"] and report["warnings"] == []
    message = report["errors"][0]["message"]
    assert "no size ratio was given" in message and "(2 styles, 17 units: A-1 (10), B-2 (7))" in message
    assert (report["validation"]["not_split_quantity"], report["totals"]["file_quantity"]) == (17, 17)
    assert report["message"].startswith("No order lines yet: the file has 17 units in 2 style(s) (2 colours)")
    assert [s["ratio"] for s in report["styles"]] == [None, None]
    if ratio is None:
        assert report["size_ratio"] is None


def test_styles_without_a_ratio_are_listed_in_one_error_and_not_split():
    report = run(pair("A-1", "Red", 10) + pair("B-2", "Blue", 5, 2) + pair("C-3", "Pink", 1),
                 ratio={"a-1": {"S": 50, "M": 50}})
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["SIZE_RATIO_MISSING"]
    message = report["errors"][0]["message"]
    assert message.startswith("No size ratio for 2 styles with units: B-2 (7), C-3 (1) (8 units in all)")
    assert lines(report) == [("A-1", "Red", "S", 5), ("A-1", "Red", "M", 5)]
    validation = report["validation"]
    assert (validation["file_quantity"], validation["order_quantity"], validation["not_split_quantity"],
            validation["failures"]) == (18, 10, 8, [])
    assert report["message"].startswith("2 order lines, 10 units: 1 style(s) (1 colours) split into sizes by the size "
                                        "ratio; 2 style(s) (8 units) without a size ratio; delivery date 2026-12-01.")


def test_many_styles_without_a_ratio_are_counted():
    report = run([row for i in range(23) for row in pair(f"ST-{i:02d}", "Red", i + 1)], ratio=None)
    message = report["errors"][0]["message"]
    assert "(23 styles, 276 units: ST-00 (1), ST-01 (2)," in message and "ST-19 (20) and 3 more)" in message
    assert "ST-20" not in message


def test_a_ratio_for_a_style_not_in_the_file_is_a_warning():
    report = run(pair("W-1", "Red", 10), ratio={"*": {"S": 50, "M": 50}, "ZZ-9": {"M": 100}, "YY-8": {"M": 100}})
    assert report["status"] == "PASS" and codes(report) == ["SIZE_RATIO_UNUSED"] and lines(report) == RED
    assert "2 style(s) that are not in the file: ZZ-9, YY-8" in report["warnings"][0]["message"]


def test_a_style_ratio_matches_ignoring_case_and_spaces_and_beats_the_star():
    report = run(pair(" W-LKT  54 ", "White", 10) + pair("W-LKT-12", "White", 10),
                 ratio={"  w-lkt 54": {"S": 50, "M": 50}, "*": {"L": 100}})
    assert lines(report) == [("W-LKT 54", "White", "S", 5), ("W-LKT 54", "White", "M", 5),
                             ("W-LKT-12", "White", "L", 10)]
    assert report["size_ratio"] == {"w-lkt 54": {"S": 50, "M": 50}, "*": {"L": 100}}
    assert [s["ratio"] for s in report["styles"]] == [{"S": 50, "M": 50}, {"L": 100}]
    assert report["warnings"] == []


def test_the_size_ratio_is_echoed_as_numbers():
    report = run(pair("W-1", "Red", 10) + pair("W-2", "Red", 10),
                 ratio={" w-1 ": {"S": "40%", "M": "60"}, "*": {"S": 10.5, "M": "89,5"}})
    assert report["size_ratio"] == {"w-1": {"S": 40, "M": 60}, "*": {"S": 10.5, "M": 89.5}}
    assert lines(report) == [("W-1", "Red", "S", 4), ("W-1", "Red", "M", 6), ("W-2", "Red", "S", 1),
                             ("W-2", "Red", "M", 9)]


def test_an_unusable_ratio_is_refused_before_the_file_is_read():
    with pytest.raises(SizeRatioError, match="adds up to 50%"):
        extract_orders(b"not an excel file", size_ratios={"*": {"S": 50}})
    with pytest.raises(SizeRatioError, match="not a percentage"):
        extract_orders(forecast(pair("W-1", "Red", 10)), size_ratios={"*": {"S": "half", "M": 50}})
    with pytest.raises(SizeRatioError, match="must be an object"):
        extract_orders(forecast(pair("W-1", "Red", 10)), size_ratios='{"*": {"S": 100}}')
    assert issubclass(SizeRatioError, QuinceError) and issubclass(InputFileError, QuinceError)


def test_style_and_colour_texts_are_tidied_and_matched_ignoring_case():
    rows = [data_row(" W-1 ", "  Dark   Taupe ", 3, attribute="Open POs"), data_row("w-1", "DARK TAUPE", 7),
            data_row(2517200, "Navy", 4)]
    report = run(rows)
    assert lines(report) == [("W-1", "Dark Taupe", "S", 5), ("W-1", "Dark Taupe", "M", 5),
                             ("2517200", "Navy", "S", 2), ("2517200", "Navy", "M", 2)]
    colour = report["styles"][0]["colours"][0]
    assert (colour["attributes"], colour["rows"]) == ({"Open POs": 3, "Req Receipts": 7}, [8, 9])


def test_a_split_that_does_not_add_up_fails_the_check(monkeypatch):
    monkeypatch.setattr(quince_so.builder, "split", lambda total, ratio: [(size, total) for size in ratio.sizes])
    report = run(pair("W-1", "Red", 10))
    assert report["status"] == "CHECK FAILED" and report["errors"] == []
    failures = report["validation"]["failures"]
    assert [f["code"] for f in failures] == ["SPLIT_TOTAL", "FILE_TOTAL"]
    assert failures[0]["message"] == "W-1 Red: the sizes add up to 20, not 10."
    assert report["message"].endswith("2 error(s), see errors.")


def test_a_forecast_without_units_has_no_lines():
    for rows in (pair("W-1", "Red", 0) + pair("W-2", "Red", None, None), []):
        report = run(rows, ratio=None)
        assert report["orders"] == [] and report["errors"] == []           # nothing to split: no ratio needed
        assert report["message"].startswith("No order lines: the file has no units in 'May 27 (Units)'.")
        assert report["totals"]["file_quantity"] == 0


# --- row checks -----------------------------------------------------------------------------------

@pytest.mark.parametrize("units", ["abc", -5, 5.5, "12.5", "1/2", "-", True, datetime(2027, 5, 1)])
def test_units_that_are_not_a_whole_number_are_an_error_and_the_row_is_not_used(units):
    report = run(pair("W-1", "Red", units, 4))
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["INVALID_NUMBER"]
    error = report["errors"][0]
    assert (error["sheet"], error["row"], error["cell"], error["style"]) == ("Detail", 9, "L9", "W-1")
    assert error["message"].startswith("Row 9: May 27 (Units) is ") and "the row is not used" in error["message"]
    assert lines(report) == [("W-1", "Red", "S", 2), ("W-1", "Red", "M", 2)]     # the Open POs row
    assert report["totals"]["file_quantity"] == 4


def test_whole_numbers_stored_as_text_or_as_decimals_are_read():
    report = run([data_row("W-1", "Red", "1,200", attribute="Open POs"), data_row("W-1", "Red", " 30 "),
                  data_row("W-1", "Blue", 7.0), data_row("W-1", "Pink", "0")])
    assert report["status"] == "PASS" and report["errors"] == []
    assert lines(report) == [("W-1", "Red", "S", 615), ("W-1", "Red", "M", 615), ("W-1", "Blue", "S", 4),
                             ("W-1", "Blue", "M", 3)]


def test_units_without_a_style_or_colour_are_an_error():
    rows = [data_row(None, "Red", 10), data_row("W-1", None, 4), data_row("W-1", "  ", 3), data_row(None, None, 2),
            data_row(None, None, 0), data_row("W-1", None, None), data_row("W-1", "Red", 6)]
    report = run(rows)
    assert codes(report, "errors") == ["MISSING_VALUE"] * 4                # the rows without units are passed over
    assert [(e["row"], e["cell"], e["style"]) for e in report["errors"]] == [(8, "L8", None), (9, "L9", "W-1"),
                                                                            (10, "L10", "W-1"), (11, "L11", None)]
    messages = [e["message"] for e in report["errors"]]
    assert "no Style for 10 units" in messages[0] and "no Product Color for 4 units" in messages[1]
    assert "no Style / Product Color for 2 units" in messages[3]
    assert lines(report) == [("W-1", "Red", "S", 3), ("W-1", "Red", "M", 3)]
    assert report["totals"]["file_quantity"] == 6


def test_other_attributes_with_units_are_an_error_and_not_used():
    report = run([data_row("W-1", "Red", 10, attribute="Forecast"), data_row("W-1", "Red", 0, attribute="Plan"),
                  data_row("W-1", "Red", 6, attribute="OPEN POs"), data_row("W-1", "Red", 4, attribute="Req. Receipts")])
    assert codes(report, "errors") == ["UNKNOWN_ATTRIBUTE"]                 # 'Plan' has no units: ignored
    error = report["errors"][0]
    assert (error["row"], error["cell"], error["style"]) == (8, "L8", "W-1") and "'Forecast'" in error["message"]
    assert lines(report) == RED
    assert report["styles"][0]["colours"][0]["attributes"] == {"Open POs": 6, "Req Receipts": 4}


def test_without_an_attribute_column_every_row_counts():
    keep = [i for i, name in enumerate(HEADER) if name != "Attribute"]
    rows = [[row[i] for i in keep] for row in (data_row("W-1", "Red", 6), data_row("W-1", "Blue", 4))]
    report = run(rows, header=[HEADER[i] for i in keep])
    assert report["status"] == "PASS"
    assert lines(report) == [("W-1", "Red", "S", 3), ("W-1", "Red", "M", 3), ("W-1", "Blue", "S", 2),
                             ("W-1", "Blue", "M", 2)]
    assert report["source"]["attributes"] == {"(blank)": 10}


def test_the_same_row_twice_with_the_same_units_is_a_warning_and_counted_once():
    report = run(pair("W-1", "Red", 10, 2, fabric="Fabric A") + pair("w-1 ", "RED", 10, 2, fabric="Fabric B"))
    assert report["status"] == "PASS" and report["errors"] == []
    assert codes(report) == ["DUPLICATE_ROW", "DUPLICATE_ROW"]
    assert [(w["row"], w["cell"]) for w in report["warnings"]] == [(10, "L10"), (11, "L11")]
    assert "also on row 9 with the same 10 units" in report["warnings"][1]["message"]
    assert lines(report) == [("W-1", "Red", "S", 6), ("W-1", "Red", "M", 6)]
    assert report["styles"][0]["colours"][0]["rows"] == [8, 9]


def test_the_same_row_twice_with_other_units_is_an_error_and_the_first_is_used():
    report = run(pair("W-1", "Red", 10, fabric="Fabric A") + [data_row("W-1", "Red", 14, fabric="Fabric B")])
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["CONFLICTING_ROWS"]
    error = report["errors"][0]
    assert (error["row"], error["cell"], error["style"]) == (10, "L10", "W-1")
    assert "(14 here, 10 there); row 9 is used" in error["message"]
    assert lines(report) == RED and report["totals"]["file_quantity"] == 10


# --- the Export Date (the delivery date) ----------------------------------------------------------

@pytest.mark.parametrize("value, expected, read_as", [
    ("1/12/2026", "2026-12-01", "day/month/year"), ("01.12.2026", "2026-12-01", "day/month/year"),
    ("1-12-2026", "2026-12-01", "day/month/year"), ("1/12/26", "2026-12-01", "day/month/year"),
    ("13/12/2026", "2026-12-13", "day/month/year"), (" 1/12/2026 ", "2026-12-01", "day/month/year"),
    ("2026-12-01", "2026-12-01", "year-month-day"), ("2026/12/01", "2026-12-01", "year-month-day"),
    ("2026-12-01 00:00:00", "2026-12-01", "year-month-day"),
    ("1 Dec 2026", "2026-12-01", "month name"), ("Dec 1, 2026", "2026-12-01", "month name"),
    ("December 1, 2026", "2026-12-01", "month name"), ("1-Dec-2026", "2026-12-01", "month name"),
    ("1st December 2026", "2026-12-01", "month name"),
    (datetime(2026, 12, 1), "2026-12-01", "date cell"), (date(2026, 12, 1), "2026-12-01", "date cell"),
    (datetime(2026, 12, 1, 15, 30), "2026-12-01", "date cell"),
    (46357, "2026-12-01", "Excel date number"), (46357.0, "2026-12-01", "Excel date number"),
])
def test_export_date_formats(value, expected, read_as):
    report = run(pair("W-1", "Red", 10), top=titles(value))
    assert report["status"] == "PASS" and report["warnings"] == []
    export = report["source"]["export_date"]
    assert (export["cell"], export["date"], export["read_as"]) == ("B3", expected, read_as)
    assert {line["delivery_date"] for line in report["orders"]} == {expected}


def test_month_first_only_when_day_first_is_no_date():
    report = run(pair("W-1", "Red", 10), top=titles("12/15/2026"))
    assert report["status"] == "PASS" and codes(report) == ["DATE_READ_MONTH_FIRST"]
    warning = report["warnings"][0]
    assert (warning["row"], warning["cell"]) == (3, "B3") and "'12/15/2026'" in warning["message"]
    assert report["source"]["export_date"] == {"cell": "B3", "text": "12/15/2026", "date": "2026-12-15",
                                               "read_as": "month/day/year"}
    assert {line["delivery_date"] for line in report["orders"]} == {"2026-12-15"}


@pytest.mark.parametrize("value", [None, "", "   "])
def test_an_empty_export_date_is_an_error_and_the_lines_have_no_date(value):
    report = run(pair("W-1", "Red", 10), top=titles(value))
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["MISSING_DELIVERY_DATE"]
    assert (report["errors"][0]["row"], report["errors"][0]["cell"]) == (3, "B3")
    assert lines(report) == RED and {line["delivery_date"] for line in report["orders"]} == {None}
    assert report["totals"]["delivery_dates"] == 0
    assert report["source"]["export_date"] == {"cell": "B3", "text": None, "date": None, "read_as": None}


def test_no_export_date_label_is_an_error():
    report = run(pair("W-1", "Red", 10), top=[["DETAIL DATA"], ["Date", "1/12/2026"]])
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["MISSING_DELIVERY_DATE"]
    error = report["errors"][0]
    assert (error["row"], error["cell"]) == (None, None)
    assert "No 'Export Date' above the header (row 3)" in error["message"]
    assert report["source"]["export_date"] == {"cell": None, "text": None, "date": None, "read_as": None}
    assert lines(report) == RED and {line["delivery_date"] for line in report["orders"]} == {None}


@pytest.mark.parametrize("value, shown", [("TBC", "TBC"), ("31/02/2026", "31/02/2026"), ("13/13/2026", "13/13/2026"),
                                          (12, "12"), ("30 Feb 2026", "30 Feb 2026"), ("2026-02-30", "2026-02-30")])
def test_an_unreadable_export_date_is_an_error_and_the_lines_have_no_date(value, shown):
    report = run(pair("W-1", "Red", 10), top=titles(value))
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["INVALID_DATE"]
    error = report["errors"][0]
    assert (error["row"], error["cell"]) == (3, "B3") and f"is '{shown}', not a date" in error["message"]
    assert {line["delivery_date"] for line in report["orders"]} == {None}
    assert report["source"]["export_date"] == {"cell": "B3", "text": shown, "date": None, "read_as": None}


def test_export_date_under_the_label():
    report = run(pair("W-1", "Red", 10), top=[["DETAIL DATA"], ["Export Date"], ["1/12/2026"], []])
    assert report["status"] == "PASS" and report["source"]["header_row"] == 5
    assert report["source"]["export_date"] == {"cell": "A3", "text": "1/12/2026", "date": "2026-12-01",
                                               "read_as": "day/month/year"}


def test_export_date_label_with_a_colon_and_the_date_further_right():
    report = run(pair("W-1", "Red", 10), top=[["DETAIL DATA"], [], ["EXPORT DATE:", None, "1/12/2026"]])
    assert report["status"] == "PASS"
    assert (report["source"]["export_date"]["cell"], report["source"]["export_date"]["date"]) == ("C3", DELIVERY)


# --- header, month columns, sheets ----------------------------------------------------------------

def test_header_on_row_1_without_title_rows():
    report = run(pair("W-1", "Red", 10), top=[])
    assert report["source"]["header_row"] == 1 and lines(report) == RED
    assert report["styles"][0]["colours"][0]["rows"] == [2, 3]
    assert codes(report, "errors") == ["MISSING_DELIVERY_DATE"]          # no Export Date above the header


def test_header_further_down():
    top = [["DETAIL DATA"], [], ["Company", "Detail Export"], [], ["Export Date", "2/12/2026"], [], [],
           ["Metric", "Production XF Units & Required Material Qty"], []]
    report = run(pair("W-1", "Red", 10, 2), top=top)
    assert report["status"] == "PASS" and report["source"]["header_row"] == 10
    assert report["styles"][0]["colours"][0]["rows"] == [11, 12]
    assert report["source"]["export_date"]["cell"] == "B5"
    assert {line["delivery_date"] for line in report["orders"]} == {"2026-12-02"}


def test_only_the_needed_columns():
    header = ["Style", "Product Color", "Attribute", "May 27 (Units)"]
    report = run([["W-1", "Red", "Open POs", 4], ["W-1", "Red", "Req Receipts", 6]], header=header)
    assert report["status"] == "PASS" and lines(report) == RED
    assert report["styles"][0]["product_name"] == ""
    assert report["source"]["quantity_column"] == {"header": "May 27 (Units)", "column": "D", "month": "2027-05",
                                                   "quantity": 10}
    assert report["source"]["other_quantity_columns"] == []


def test_the_last_month_column_is_used():
    header = HEADER[:10] + ["Mar 27 (Units)", "Apr 27 (Units)", "May 27 (Units)", "Jun 27 (Units)"]
    rows = [month_row("W-1", "Red", "Open POs", 10, 20, 30, 0), month_row("W-1", "Red", "Req Receipts", 1, 2, 3, 40)]
    report = run(rows, header=header)
    assert lines(report) == [("W-1", "Red", "S", 20), ("W-1", "Red", "M", 20)]
    source = report["source"]
    assert source["quantity_column"] == {"header": "Jun 27 (Units)", "column": "N", "month": "2027-06", "quantity": 40}
    assert source["other_quantity_columns"] == [
        {"header": "Mar 27 (Units)", "column": "K", "month": "2027-03", "quantity": 11},
        {"header": "Apr 27 (Units)", "column": "L", "month": "2027-04", "quantity": 22},
        {"header": "May 27 (Units)", "column": "M", "month": "2027-05", "quantity": 33}]
    assert report["message"].startswith("2 order lines, 40 units")


def test_total_and_material_columns_are_not_month_columns():
    header = HEADER + ["Total (Units)", "Jun 27 (Yards)", "Grand Total 2027 (Units)", "Notes"]
    report = run([[*data_row("W-1", "Red", 10, april=5), 15, 3.5, 15, "x"]], header=header)
    assert report["status"] == "PASS" and lines(report) == RED
    source = report["source"]
    assert (source["quantity_column"]["header"], source["quantity_column"]["column"]) == ("May 27 (Units)", "L")
    assert [m["header"] for m in source["other_quantity_columns"]] == ["Apr 27 (Units)"]


def test_month_headers_written_in_other_ways():
    header = HEADER[:10] + ["May 2027 (Units)", "Jun-27 (units)", "July '27 (Unit)"]
    report = run([month_row("W-1", "Red", "Req Receipts", 1, 2, 30)], header=header)
    assert report["source"]["quantity_column"] == {"header": "July '27 (Unit)", "column": "M", "month": "2027-07",
                                                   "quantity": 30}
    assert [m["month"] for m in report["source"]["other_quantity_columns"]] == ["2027-05", "2027-06"]


def test_a_sheet_not_named_detail_with_the_header_is_read():
    report = extract_orders(forecast(pair("W-1", "Red", 10), sheet="Forecast", before={"Notes": [["Read me"]]}),
                            size_ratios=HALVES)
    assert report["status"] == "PASS" and report["source"]["sheet"] == "Forecast" and lines(report) == RED


def test_the_detail_sheet_is_read_first():
    summary = [["Style", "Product Color", "Attribute", "May 27 (Units)"], ["X-1", "Grey", "Req Receipts", 99]]
    report = extract_orders(forecast(pair("W-1", "Red", 10), sheet="DETAIL", before={"Summary": summary}),
                            size_ratios=HALVES)
    assert report["source"]["sheet"] == "DETAIL" and lines(report) == RED


def test_a_detail_sheet_without_the_header_is_passed_over():
    data = workbook({"Detail": [["DETAIL DATA"], ["nothing here"]], "Data": [*titles(), HEADER, *pair("W-1", "Red", 10)]})
    report = extract_orders(data, size_ratios=HALVES)
    assert report["status"] == "PASS" and report["source"]["sheet"] == "Data" and lines(report) == RED


@pytest.mark.parametrize("header", [
    [h for h in HEADER if "(Units)" not in h] + ["Total (Units)", "Qty"],          # no month column
    [h if h != "Product Color" else "Shade" for h in HEADER],
    [h if h != "Style" else "Style Number" for h in HEADER],
])
def test_no_sheet_with_the_columns_is_an_input_file_error(header):
    data = workbook({"Detail": [*titles(), header, *pair("W-1", "Red", 10)], "Other": [["x"]]})
    with pytest.raises(InputFileError, match=r"'wrong\.xlsx' has no sheet with the columns Style, Product Color and a "
                                             r"month column .*\(its sheets: 'Detail', 'Other'\)"):
        extract_orders(data, name="wrong.xlsx", size_ratios=HALVES)


def test_an_empty_workbook_is_an_input_file_error():
    with pytest.raises(InputFileError, match="no sheet with the columns"):
        extract_orders(workbook({"Detail": []}))


def test_not_an_excel_file_is_an_input_file_error(tmp_path):
    with pytest.raises(InputFileError, match="Cannot read 'upload.xlsx' as an Excel workbook"):
        extract_orders(b"not an excel file", name="upload.xlsx")
    text = tmp_path / "forecast.xlsx"
    text.write_text("Style,Product Color,May 27 (Units)\nW-1,Red,10\n", encoding="utf-8")
    with pytest.raises(InputFileError, match="'forecast.xlsx'"):
        extract_orders(text)
    with pytest.raises(InputFileError, match="File not found"):
        extract_orders(tmp_path / "missing.xlsx")
    with pytest.raises(InputFileError, match="File not found"):
        extract_orders(tmp_path)


# --- kinds of input and output ---------------------------------------------------------------------

def test_path_bytes_and_binary_file_give_the_same_orders(tmp_path):
    data = forecast(pair("W-1", "Red", 9, 1))
    path = tmp_path / "F1 forecast.xlsx"
    path.write_bytes(data)
    from_path = extract_orders(path, size_ratios=HALVES)
    assert from_path["file"] == "F1 forecast.xlsx" and lines(from_path) == RED
    assert extract_orders(str(path), size_ratios=HALVES)["file"] == "F1 forecast.xlsx"
    assert extract_orders(path, name="shown.xlsx", size_ratios=HALVES)["file"] == "shown.xlsx"
    from_bytes = extract_orders(data, name="upload 1.xlsx", size_ratios=HALVES)
    assert from_bytes["file"] == "upload 1.xlsx"
    assert extract_orders(bytearray(data), size_ratios=HALVES)["file"] == "upload.xlsx"     # bytes without a name
    with path.open("rb") as handle:
        from_handle = extract_orders(handle, name="handle.xlsx", size_ratios=HALVES)
    assert from_handle["file"] == "handle.xlsx"
    misnamed = tmp_path / "forecast.xls"                                    # an .xlsx with an .xls name
    misnamed.write_bytes(data)
    from_misnamed = extract_orders(misnamed, size_ratios=HALVES)
    assert from_path["orders"] == from_bytes["orders"] == from_handle["orders"] == from_misnamed["orders"]


def test_json_output(tmp_path):
    report = run(pair("W-1", "Rouge foncé", 10))
    text = to_json(report)
    assert json.loads(text) == report and "Rouge foncé" in text
    compact = to_json(report, compact=True)
    assert "\n" not in compact and json.loads(compact) == report
    path = write_json(report, tmp_path / "out" / "orders.json")
    assert json.loads(path.read_text(encoding="utf-8")) == report


# --- blank units, an empty last month (added with the review fixes) ------------------------------------

def test_blank_units_in_the_used_column_count_as_0_with_one_warning():
    # an Excel error such as #N/A (or a formula without a saved result) reads as empty, so blanks are pointed out
    report = run(pair("W-1", "Red", 10) + pair("W-2", "Blue", None, None) + pair("W-3", "Grey", None, 4))
    assert report["status"] == "PASS" and codes(report) == ["BLANK_UNITS"]
    warning = report["warnings"][0]
    assert (warning["row"], warning["cell"]) == (10, "L10")
    assert warning["message"].startswith("3 row(s) have no value in 'May 27 (Units)' and count as 0 units "
                                         "(row(s) 10, 11, 13).")
    assert lines(report) == RED + [("W-3", "Grey", "S", 2), ("W-3", "Grey", "M", 2)]


def test_no_warning_when_every_used_cell_has_a_number():
    report = run(pair("W-1", "Red", 10) + pair("W-2", "Blue", 0, 0))
    assert report["status"] == "PASS" and report["warnings"] == []


def test_an_empty_last_month_while_an_earlier_month_has_units_is_an_error():
    rows = [month_row("W-1", "Red", "Req Receipts", 1127, 0), month_row("W-1", "Red", "Open POs", 3, 0)]
    report = run(rows, ratio=None)
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["NO_UNITS_IN_LAST_MONTH"]
    error = report["errors"][0]
    assert error["message"] == ("The last month column 'May 27 (Units)', the one used, has no units, but "
                                "'Apr 27 (Units)' has 1,130 units: check which month is to be ordered.")
    assert (error["row"], error["cell"]) == (7, "L7") and report["orders"] == []


def test_no_units_in_any_month_is_still_a_pass_with_nothing_to_order():
    report = run([month_row("W-1", "Red", "Req Receipts", 0, 0)], ratio=None)
    assert report["status"] == "PASS" and report["errors"] == [] and report["orders"] == []
