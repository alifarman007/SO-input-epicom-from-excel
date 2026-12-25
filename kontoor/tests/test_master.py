"""Step 1: the master file."""

from __future__ import annotations

import pytest

from helpers import FEB, MAR, buy, master, month, po_file, po_tab, workbook
from kontoor_so import InputFileError, TabError, clean_exceptions, clean_style, extract_orders


@pytest.mark.parametrize("raw, style", [("10201WAAL", "201WAAL"), ("10MS70119", "MS70119"), (112324431.0, "112324431"),
                                        ("112381688", "112381688"), (" 1075201AA ", "75201AA"), (1075098.0, "75098"),
                                        ("201WAAL", "201WAAL"), ("10", "10")])
def test_the_10_in_front_is_left_out(raw, style):
    assert clean_style(raw)[0] == style


def test_an_order_line_without_a_size():
    report = extract_orders(master([buy("10MS70119", 1200, FEB), buy(112324431, 800)]), name="m.xlsx")
    assert report["status"] == "PASS"
    assert report["orders"] == [
        {"po": None, "style": "MS70119", "master_style": "10MS70119", "colour": "MS70119", "size": None, "size_group": None,
         "delivery_date": "2027-02-25", "quantity": 1200},
        {"po": None, "style": "112324431", "master_style": "112324431", "colour": "112324431", "size": None,
         "size_group": None, "delivery_date": "2027-03-11", "quantity": 800}]
    assert (report["kind"], report["tab"], report["based_on"]) == ("master", "Oct Buy", None)
    assert report["validation"]["file_quantity"] == 2000


def test_an_exception_style_has_no_colour_yet():
    data = master([buy("10201WAAL", 10, program="CVC"), buy("10MS70119", 10)])
    assert [line["colour"] for line in extract_orders(data)["orders"]] == [None, "MS70119"]
    report = extract_orders(data, exceptions=["10MS70119"])                # the list can be edited; with or without "10"
    assert [line["colour"] for line in report["orders"]] == ["201WAAL", None]
    assert [w["code"] for w in report["warnings"]] == ["EXCEPTION_STYLE"]  # a CVC style that is not in the list is told
    assert "201WAAL" in report["warnings"][0]["message"]


def test_the_fabric_code_makes_no_exception():
    row = buy("1071105BK", 10, program="Broadcloth")
    row[8] = "EPIC-CVC-SOLID"
    report = extract_orders(master([row]))
    assert report["orders"][0]["colour"] == "71105BK" and report["warnings"] == []


def test_choosing_the_tab():
    data = master([buy("10A1", 5)], Sep=[buy("10A1", 7, FEB)])
    assert extract_orders(data, tab="Sep Buy")["orders"][0]["quantity"] == 7
    assert extract_orders(data, tab=" oct buy")["tab"] == "Oct Buy"
    for wanted in (None, "", "Nov Buy"):
        with pytest.raises(TabError) as error:
            extract_orders(data, tab=wanted)
        assert [(tab["name"], tab["styles"], tab["quantity"]) for tab in error.value.tabs] == [("Sep Buy", 1, 7), ("Oct Buy", 1, 5)]


def test_a_sheet_that_is_no_month_tab_is_not_offered():
    data = workbook({"Notes": [["Style"], ["x"]], "Oct Buy": month("t", [buy("10A1", 5)])})
    assert extract_orders(data)["tab"] == "Oct Buy"


def test_rows_that_need_a_look():
    rows = [buy("10A1", "1,000"), buy("10A2", None), buy("", 40), buy("10A3", 500, "13/25/2027"), buy("10A4", 5, ""),
            buy("10A5", "abc"), buy("10A6", 20, "03/11/2027")]
    report = extract_orders(workbook({"Oct Buy": month("t", rows, 9999)}))
    assert report["status"] == "CHECK FAILED"
    assert [(e["code"], e["row"]) for e in report["errors"]] == [("INVALID_DATE", 6), ("MISSING_DELIVERY_DATE", 7),
                                                               ("INVALID_NUMBER", 8)]
    assert [(line["style"], line["quantity"]) for line in report["orders"]] == [("A1", 1000), ("A6", 20)]
    assert [w["code"] for w in report["warnings"]] == ["NO_STYLE", "NO_QUANTITY"]


def test_a_wrong_grand_total_is_told():
    report = extract_orders(workbook({"Oct Buy": month("t", [buy("10A1", 100)], 250)}))
    assert report["status"] == "PASS" and report["warnings"][0]["code"] == "TOTAL_DIFFERS"


def test_the_same_style_and_crd_twice_is_one_line():
    report = extract_orders(master([buy("10A1", 100), buy("10A1", 50), buy("10A1", 7, FEB)]))
    assert [(line["delivery_date"], line["quantity"]) for line in report["orders"]] == [("2027-03-11", 150), ("2027-02-25", 7)]
    assert report["warnings"][0]["code"] == "STYLE_TWICE"


def test_hidden_rows_are_read_and_told():
    data = workbook({"Oct Buy": month("t", [buy("10A1", 100), buy("10A2", 50)])}, hidden={"Oct Buy": [4]})
    report = extract_orders(data)
    assert report["totals"]["quantity"] == 150 and report["warnings"][0]["code"] == "HIDDEN_ROWS"


@pytest.mark.parametrize("data", [b"not excel", workbook({"Sheet1": [["Style", "Units"]]})])
def test_not_a_kontoor_file(data):
    with pytest.raises(InputFileError):
        extract_orders(data, name="x.xlsx")


def test_a_stray_value_far_away_is_refused():
    import io

    import openpyxl
    book = openpyxl.load_workbook(io.BytesIO(master([buy("10A1", 5, MAR)])))
    book["Oct Buy"]["XFD1048576"] = "x"
    buffer = io.BytesIO()
    book.save(buffer)
    with pytest.raises(InputFileError, match="too big to read"):
        extract_orders(buffer.getvalue())


def test_the_exception_list_is_kept_clean():
    assert clean_exceptions([" 201waal ", "10201WAAL", "", None, "75098aa"]) == ["201WAAL", "75098AA"]


def test_a_po_file_is_no_master():
    report = extract_orders(po_file(po_tab("PO1", [("S", "", 5)], style="A1")))
    assert report["kind"] == "po" and report["errors"][0]["code"] == "NO_MASTER"
