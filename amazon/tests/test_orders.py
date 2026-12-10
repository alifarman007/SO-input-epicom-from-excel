"""Commit file -> order lines, on small generated workbooks."""

from datetime import date, datetime

import pytest

from so_builder import InputFileError, __version__, build_sales_orders, size_key
from so_builder.builder import CHECK
from helpers import (A1, A2, A3, A4, COMMIT_HEADER, DAY1, DAY2, MASTER, build, codes, commit_sheet, line, orders,
                     write_commit, write_master)


def test_happy_path(tmp_path):
    report = build(tmp_path, [line(A1, 10), line(A2, 20), line(A3, 5, DAY2), line(A4, 7, DAY2)])
    assert report["status"] == "PASS"
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 10), ("2027-01-05", "ST100", "Black", "L", 20),
                              ("2027-02-02", "ST100", "Navy", "S", 5), ("2027-02-02", "ST200", "Khaki", "30", 7)]
    assert list(report) == ["status", "message", "file", "orders", "totals", "validation", "errors", "warnings",
                            "master", "schema_version", "tool", "generated_at"]
    assert list(report["orders"][0]) == ["style", "colour", "size", "delivery_date", "quantity"]
    assert report["totals"] == {"lines": 4, "quantity": 42, "styles": 2, "delivery_dates": 2}
    assert report["message"] == ("4 order lines, 42 units, 2 styles, 2 delivery dates (2027-01-05 to 2027-02-02). "
                                 "All checks passed.")
    assert report["validation"] == {"status": "PASS", "check": CHECK, "expected": 42, "found": 42,
                                    "sheet": "Vendor Central Excel Output", "header_row": 2, "commit_rows": 4,
                                    "rows_used": 4, "zero_quantity_rows": 0, "rows_with_errors": 0,
                                    "total_rows_skipped": 0}
    assert report["errors"] == [] and report["warnings"] == []
    assert report["file"] == "commit.xlsx"
    assert report["master"]["c_asins"] == 4
    assert [(f["file"], f["sheets"], f["rows"], f["c_asins"]) for f in report["master"]["files"]] == [
        ("master.xlsx", ["ASIN Data"], 4, 4)]
    assert report["schema_version"] == "2" and report["tool"] == f"so-builder {__version__}"
    assert datetime.fromisoformat(report["generated_at"]).tzinfo is not None


def test_master_values_used_as_they_are(tmp_path):
    report = build(tmp_path, [line(A1, 3, model="F16AE60004")])   # commit Model number differs from the master
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 3)]
    assert report["status"] == "PASS" and report["warnings"] == []


def test_rows_with_the_same_line_are_added(tmp_path):
    master = MASTER + [("B0AAA00009", "ST100", "Black", "M")]       # another C-ASIN (e.g. a multipack), same item
    rows = [line(A1, 10), line(A1, 5, datetime(2027, 1, 5, 14, 30)), line("B0AAA00009", 1), line(A1, 2, DAY2)]
    report = build(tmp_path, rows, master=master)
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 16), ("2027-02-02", "ST100", "Black", "M", 2)]
    assert report["validation"]["rows_used"] == 4 and report["totals"]["quantity"] == 18


def test_zero_quantity_rows_skipped_without_checks(tmp_path):
    rows = [line("B0UNKNOWN01", 0, "not a date"), line(None, 0, None), line(A1, 0), line(A2, None), line(A1, 3)]
    report = build(tmp_path, rows)
    assert report["status"] == "PASS" and report["errors"] == [] and report["warnings"] == []
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 3)]
    v = report["validation"]
    assert (v["commit_rows"], v["zero_quantity_rows"], v["rows_used"], v["expected"]) == (5, 4, 1, 3)


def test_only_zero_quantities_is_nothing_to_order(tmp_path):
    report = build(tmp_path, [line(A1, 0), line(A2, 0)])
    assert report["status"] == "PASS" and report["orders"] == []
    assert report["message"] == ("0 order lines, 0 units, 0 styles, 0 delivery dates. "
                                 "No row has a quantity: nothing to order.")


def test_orders_sorted_by_date_style_colour_size(tmp_path):
    master = [("B01", "ST1", "Navy", "XL"), ("B02", "ST1", "Navy", "XS"), ("B03", "ST1", "Black", "L"),
              ("B04", "ST1", "Black", "S"), ("B05", "ST2", "Black", "32W x 30L"), ("B06", "ST2", "Black", "30W x 32L"),
              ("B07", "ST2", "Black", "30W x 30L")]
    rows = [line(code, 1, day) for code, day in [("B07", DAY2), ("B01", DAY1), ("B05", DAY1), ("B02", DAY1),
                                                 ("B06", DAY1), ("B03", DAY1), ("B04", DAY1), ("B07", DAY1)]]
    report = build(tmp_path, rows, master=master)
    assert [o[:4] for o in orders(report)] == [
        ("2027-01-05", "ST1", "Black", "S"), ("2027-01-05", "ST1", "Black", "L"),
        ("2027-01-05", "ST1", "Navy", "XS"), ("2027-01-05", "ST1", "Navy", "XL"),
        ("2027-01-05", "ST2", "Black", "30W x 30L"), ("2027-01-05", "ST2", "Black", "30W x 32L"),
        ("2027-01-05", "ST2", "Black", "32W x 30L"), ("2027-02-02", "ST2", "Black", "30W x 30L")]


SIZE_RUNS = {                                    # spellings as in the real ASIN master where it has them
    "letters": ["XXS", "XS", "S", "M", "L", "XL", "XXL", "3XL"],
    "words": ["XX-Small", "X-Small", "Small", "Medium", "Large", "X-Large", "XX-Large", "3x-Large", "4X-Large"],
    "numbers": ["0", "2", "4", "6", "8", "10", "12", "14", "16", "28", "30", "40"],
    "waist-length": ["28W x 30L", "28W x 32L", "30W x 30L", "30W x 32L", "32W x 30L", "34W x 34L", "40W x 29L"],
    "toddler": ["2T", "3T", "4T", "5T"],
    "months": ["0-3 Months", "3-6 Months", "6-9 Months", "12 Months", "18 Months", "24 Months"],
    "fit-numbers": ["30 Short", "30 Regular", "30 Long", "32 Short", "32 Regular", "32 Long"],
    "fit-letters": ["S Short", "Small- Regular", "M Short", "Medium- Long", "L Tall", "X- Large- Short",
                    "XX-Large Big"],
}


@pytest.mark.parametrize("run", SIZE_RUNS.values(), ids=SIZE_RUNS.keys())
def test_size_key_apparel_order(run):
    assert sorted(reversed(run), key=size_key) == run
    assert sorted(sorted(run), key=size_key) == run


def test_size_key_double_zero_before_zero():
    """'00' is a size in the real master (4 C-ASINs); in apparel order 00 < 0 < 2."""
    assert sorted(["2", "0 Long", "0", "00", "0 Short"], key=size_key) == ["00", "0 Short", "0", "0 Long", "2"]


def test_size_key_never_raises_on_odd_strings():
    odd = ["", "   ", "\t", "\x00", "One Size", "OSFM", "?", "N/A", "1.2.3", "XL/XXL", "x", "--", "٣",
           "３XL", "9" * 40 + "XL", "9" * 5000 + "XL", "9" * 400, "Ünïcödé", "30W x 32L x 2", "2X", "6-7",
           "Small/Medium", "0-3 Months Long", "10.5"]
    keys = [size_key(s) for s in odd]
    assert all(isinstance(k, tuple) for k in keys)
    assert len(sorted(odd + ["M", "30", "2T"], key=size_key)) == len(odd) + 3


def test_numbers_in_the_master_become_text(tmp_path):
    master = [(A1, 2517200, "Black", 30.0), (A2, "ST300", "Blue", 32), (A3, "ST300", "Blue", 30.5)]
    report = build(tmp_path, [line(A1, 1), line(A2, 1), line(A3, 1)], master=master)
    assert [(o["style"], o["size"]) for o in report["orders"]] == [("2517200", "30"), ("ST300", "30.5"),
                                                                   ("ST300", "32")]


def test_c_asin_trimmed_and_upper_case(tmp_path):
    master = MASTER + [("  b0ccc00001 ", "ST300", "Grey", "XL")]
    report = build(tmp_path, [line(" b0aaa00001 ", 4), line("B0CCC00001", 2)], master=master)
    assert report["status"] == "PASS"
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 4), ("2027-01-05", "ST300", "Grey", "XL", 2)]


def test_delivery_date_cell_forms(tmp_path):
    serial = (date(2027, 3, 1) - date(1899, 12, 30)).days            # an Excel date without a date format
    rows = [line(A1, 1, datetime(2027, 3, 1, 9, 45)), line(A1, 2, date(2027, 3, 1)), line(A1, 4, serial),
            line(A1, 8, "2027-03-01"), line(A1, 16, " 2027-03-01 00:00:00 ")]
    report = build(tmp_path, rows)
    assert report["status"] == "PASS"
    assert orders(report) == [("2027-03-01", "ST100", "Black", "M", 31)]


def test_header_found_by_text_in_any_order(tmp_path):
    header = ["EX FACTORY DATE", "requested quantity", "Notes", "c asin"]
    rows = [[DAY1, 6, "", A1], [DAY1, "1,152", "", A2]]
    report = build(tmp_path, rows, header=header, above=[["Amazon"], [], ["Commit cycle"], []])
    assert report["status"] == "PASS" and report["validation"]["header_row"] == 5
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 6), ("2027-01-05", "ST100", "Black", "L", 1152)]


# --- errors: status CHECK FAILED, the other rows still give orders ---------------------------------------------

def test_c_asin_not_found_one_error_per_c_asin(tmp_path):
    rows = [line("B0XXX00001", 5, model="F16AE60004"), line(A1, 10), line("b0xxx00001", 7), line("B0YYY00002", 1)]
    report = build(tmp_path, rows)
    assert report["status"] == "CHECK FAILED"
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 10)]
    assert [(e["code"], e["c_asin"], e["rows"], e["quantity"]) for e in report["errors"]] == [
        ("C_ASIN_NOT_FOUND", "B0XXX00001", [3, 5], 12), ("C_ASIN_NOT_FOUND", "B0YYY00002", [6], 1)]
    assert "Model number F16AE60004" in report["errors"][0]["message"]
    v = report["validation"]
    assert (v["status"], v["expected"], v["found"], v["rows_with_errors"]) == ("FAIL", 23, 10, 3)
    assert report["message"].endswith("Not in the orders: 3 rows (13 units) - 2 C-ASINs not in the master.")


def test_incomplete_master_record(tmp_path):
    master = MASTER + [("B0INC00001", "ST300", "", "M"), ("B0INC00002", "ST300", "Grey", datetime(2026, 6, 7))]
    rows = [line("B0INC00001", 2), line(A1, 1), line("B0INC00002", 3), line("B0INC00002", 4)]
    report = build(tmp_path, rows, master=master)
    assert report["status"] == "CHECK FAILED"
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 1)]
    assert [(e["code"], e["c_asin"], e["rows"], e["quantity"]) for e in report["errors"]] == [
        ("MASTER_INCOMPLETE", "B0INC00001", [3], 2), ("MASTER_INCOMPLETE", "B0INC00002", [5, 6], 7)]
    assert "Color Name is empty" in report["errors"][0]["message"]
    assert "Size is a date" in report["errors"][1]["message"]          # Excel turned the size (6-7) into a date


ROW_ERRORS = {
    "missing-c-asin": (line(None, 4), "MISSING_C_ASIN", 4),
    "quantity-text": (line(A2, "ten"), "INVALID_QUANTITY", None),
    "quantity-fraction": (line(A2, 2.5), "INVALID_QUANTITY", None),
    "quantity-negative": (line(A2, -3), "INVALID_QUANTITY", None),
    "missing-date": (line(A2, 4, None), "MISSING_DELIVERY_DATE", 4),
    "date-not-iso-text": (line(A2, 4, "02/03/2027"), "INVALID_DELIVERY_DATE", 4),
    "date-impossible": (line(A2, 4, "2027-02-30"), "INVALID_DELIVERY_DATE", 4),
}


@pytest.mark.parametrize("row, code, quantity", ROW_ERRORS.values(), ids=ROW_ERRORS.keys())
def test_row_error_other_rows_still_ordered(tmp_path, row, code, quantity):
    report = build(tmp_path, [row, line(A1, 10)])
    assert report["status"] == "CHECK FAILED" and report["validation"]["status"] == "FAIL"
    assert [(e["code"], e["rows"], e["quantity"]) for e in report["errors"]] == [(code, [3], quantity)]
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 10)]


def test_header_without_rows(tmp_path):
    report = build(tmp_path, [])
    assert report["status"] == "CHECK FAILED" and codes(report["errors"]) == ["NO_DATA_ROWS"]
    assert report["orders"] == [] and report["validation"]["commit_rows"] == 0


def test_validation_numbers_add_up(tmp_path):
    rows = [line(A1, 10), line(A2, 0), line("B0XXX00001", 7), line(None, 3), line(A3, "1.5"),
            line(A4, 4, "31/12/2027"), line(A4, 2, None), line("Total", 26, None), line(A2, 20, DAY2)]
    report = build(tmp_path, rows)
    v, t = report["validation"], report["totals"]
    assert (v["commit_rows"], v["rows_used"], v["zero_quantity_rows"], v["rows_with_errors"],
            v["total_rows_skipped"]) == (8, 2, 1, 5, 1)
    assert v["commit_rows"] == v["rows_used"] + v["zero_quantity_rows"] + v["rows_with_errors"]
    assert v["found"] == t["quantity"] == sum(o["quantity"] for o in report["orders"]) == 30
    assert v["expected"] == v["found"] + sum(e["quantity"] or 0 for e in report["errors"]) == 46
    assert t == {"lines": 2, "quantity": 30, "styles": 1, "delivery_dates": 2}
    assert report["message"].endswith(
        "Not in the orders: 5 rows (16 units) - 1 C-ASIN not in the master; 1 row without a C-ASIN; 1 row with an "
        "invalid quantity; 1 row with an unreadable Ex-Factory Date; 1 row without an Ex-Factory Date.")


# --- warnings: the report still passes ----------------------------------------------------------------------------

def test_total_rows_skipped_with_warning(tmp_path):
    rows = [line(A1, 10), line(f"{A1} Total", 10, None), line(None, 10, None, model="Grand Total"), line("Sum", 10)]
    report = build(tmp_path, rows)
    assert report["status"] == "PASS" and report["errors"] == []
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 10)]
    assert [(w["code"], w["rows"]) for w in report["warnings"]] == [("TOTAL_ROW_SKIPPED", [4, 5, 6])]
    v = report["validation"]
    assert (v["total_rows_skipped"], v["commit_rows"], v["expected"]) == (3, 1, 10)


def test_duplicate_commitment_id_warned_and_counted(tmp_path):
    rows = [line(A1, 5, commitment="Commitment.cadb01"), line(A2, 6, commitment="Commitment.cadb02"),
            line(A1, 5, commitment="Commitment.cadb01")]
    report = build(tmp_path, rows)
    assert report["status"] == "PASS"
    assert orders(report)[0] == ("2027-01-05", "ST100", "Black", "M", 10)
    assert [(w["code"], w["rows"]) for w in report["warnings"]] == [("DUPLICATE_COMMITMENT", [3, 5])]


def test_other_sheet_name_read_with_warning(tmp_path):
    report = build(tmp_path, [line(A1, 5)], sheet="Sheet1", other_sheets={"Intro": [["What is this file?"]]})
    assert report["status"] == "PASS" and report["validation"]["sheet"] == "Sheet1"
    assert codes(report["warnings"]) == ["COMMIT_SHEET"]
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 5)]


def test_vendor_central_feedback_never_read(tmp_path):
    feedback = commit_sheet([line(A2, 99), line(A3, 99), line(A4, 99)])     # more rows than the real data
    report = build(tmp_path, [line(A1, 5)], other_sheets={"Vendor Central Feedback": feedback})
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 5)] and report["warnings"] == []

    report = build(tmp_path, [line(A1, 5)], sheet="Data", other_sheets={"Vendor Central Feedback": feedback})
    assert report["validation"]["sheet"] == "Data" and codes(report["warnings"]) == ["COMMIT_SHEET"]
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 5)]

    with pytest.raises(InputFileError):
        build(tmp_path, [line(A1, 5)], sheet="Vendor Central Feedback")


# --- input forms and unusable files -------------------------------------------------------------------------------

def test_bytes_and_file_object_input(tmp_path):
    from_path = build(tmp_path, [line(A1, 5), line(A3, 2, DAY2)])
    commit, masters = tmp_path / "commit.xlsx", tmp_path / "masters"
    from_bytes = build_sales_orders(commit.read_bytes(), master=masters, name="upload 1.xlsx")
    assert from_bytes["file"] == "upload 1.xlsx" and from_bytes["orders"] == from_path["orders"]
    assert build_sales_orders(bytearray(commit.read_bytes()), master=masters)["file"] == "upload.xlsx"
    with commit.open("rb") as handle:
        assert build_sales_orders(handle, master=masters, name="x.xlsx")["orders"] == from_path["orders"]


def _text_file(tmp_path, name):
    path = tmp_path / name
    path.write_text("C-ASIN,Requested Quantity,Ex-Factory Date\nB0AAA00001,5,2027-01-05\n", encoding="utf-8")
    return path


UNUSABLE = {
    "missing-file": (lambda p: p / "missing.xlsx", "File not found"),
    "text-as-xlsx": (lambda p: _text_file(p, "order.xlsx"), "Cannot read"),
    "csv": (lambda p: _text_file(p, "order.csv"), "Cannot read"),
    "text-bytes": (lambda p: b"plain text", "Cannot read"),
    "no-quantity-column": (lambda p: write_commit(p, [["N", A1, None, None, DAY1]],
                                                  header=COMMIT_HEADER[:4] + ["Ex-Factory Date "]),
                           "has no Requested Quantity column"),
    "header-below-row-30": (lambda p: write_commit(p, [line(A1, 5)], above=[["notes"]] * 30),
                            "has no C-ASIN, Requested Quantity, Ex-Factory Date column"),
    "no-commit-sheet": (lambda p: write_commit(p, [["What is this file?"]], sheet="Intro", header=["Intro"], above=[]),
                        "No 'Vendor Central Excel Output' sheet"),
}


@pytest.mark.parametrize("make, message", UNUSABLE.values(), ids=UNUSABLE.keys())
def test_unusable_commit_file(tmp_path, make, message):
    write_master(tmp_path / "masters", MASTER)
    with pytest.raises(InputFileError, match=message):
        build_sales_orders(make(tmp_path), master=tmp_path / "masters")
