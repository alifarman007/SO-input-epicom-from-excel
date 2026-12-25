"""Step 2: reading a PO file."""

from __future__ import annotations

import pytest

from helpers import buy, master, po_file, po_tab, row_of, sizes
from kontoor_so import extract_orders
from kontoor_so.rules import read_size, size_rank

ORDER = extract_orders(master([buy("10A1", 100), buy("10A2", 200), buy("1070127MW", 50)]))


def fill(*tabs, **more):
    return extract_orders(po_file(*tabs, **more), name="po.xlsx", saved={"SO": ORDER})


@pytest.mark.parametrize("size, dimension, expected", [
    ("XXS", "", ("XXS", None)), ("M", None, ("M", None)), ("LT", " ", ("LT", None)), ("1X", "", ("1X", None)),
    ("REG", "S", ("S", "REG")), ("TAL", "XLT", ("XLT", "TAL")), ("BIG", "4X", ("4X", "BIG")),
    ("32", "145", ("14.5/32", None)), ("36", "18", ("18/36", None)), (33.0, 155.0, ("15.5/33", None)),
    ("34", "15", ("15/34", None)), ("34", "14.5", ("14.5/34", None)),
    # everything else is for a check by hand
    ("REG", "", None), ("REG", "TAL", None), ("REG", "34", None), ("34", "", None), ("37", "15", None), ("34", "44", None),
    ("M", "S", None), ("SHT", "M", None), ("", "M", None)])
def test_the_size_rule(size, dimension, expected):
    assert read_size(size, dimension) == expected


def test_sizes_are_listed_in_wearing_order():
    letters = ["2XT", "XXS", "4X", "L", "XLT", "S", "XXL", "M", "XS", "LT", "XL", "3X"]
    assert sorted(letters, key=size_rank) == ["XXS", "XS", "S", "M", "L", "XL", "XXL", "3X", "4X", "LT", "XLT", "2XT"]
    assert sorted(["15/34", "14.5/33", "15/32"], key=size_rank) == ["14.5/33", "15/32", "15/34"]


def test_the_current_quantity_is_read_never_the_original():
    report = fill(po_tab("PO1", [("S", "", "1,250"), ("M", "", 30), ("L", "", "0")], style="A1"))
    assert sizes(report, "A1") == {"S": 1250, "M": 30}                     # a size with 0 is not ordered


def test_labels_are_found_on_any_row():
    report = fill(po_tab("PO1", [("S", "", 5)], style="A1", down=9), po_tab("PO2", [("M", "", 6)], style="A2"))
    assert (sizes(report, "A1"), sizes(report, "A2")) == ({"S": 5}, {"M": 6})


def test_tabs_without_a_po_line_are_skipped():
    report = fill(po_tab("PO1", [("S", "", 5)], style="A1"), Sheet24=[["Row Labels", "Sum"], ["A1", 5]])
    assert report["source"]["skipped_sheets"] == ["Sheet24", "Summary"] and report["totals"]["pos"] == 1


def test_every_colour_block_of_a_tab():
    report = fill(po_tab("PO1", {"A1367": [("S", "", 5), ("M", "", 1)], "A5931": [("S", "", 7)]}, style="A1"))
    assert sizes(report, "A1") == {"S": 12, "M": 1} and row_of(report, "A1")["colour_codes"] == ["A1367", "A5931"]


def test_the_crd_of_the_line_then_the_one_of_the_po():
    good = fill(po_tab("PO1", [("S", "", 5, None)], style="A1"))           # no Del. Date Exception: the header's CRD Date
    assert sizes(good, "A1") == {"S": 5}
    other = fill(po_tab("PO1", [("S", "", 5, "03/11/2027")], crd="01/01/2027", style="A1"))     # the line's date wins
    assert sizes(other, "A1") == {"S": 5}


@pytest.mark.parametrize("tab, reason", [
    (po_tab("PO1", [("S", "", 5)], style="A1", total="6"), "TOTAL_DIFFERS"),
    (po_tab("PO1", [("S", "", 5)], style="A1", total=""), "NO_TOTAL"),
    (po_tab("PO1", [("37", "15", 5)], style="70127MW"), "SIZE_UNKNOWN"),
    (po_tab("PO1", [("S", "", "x")], style="A1"), "NO_QUANTITY"),
    (po_tab("PO1", [("S", "", 5, "25/03/2027")], style="A1"), "NO_CRD"),
    (po_tab("PO1", [("S", "", 5, None)], crd="", style="A1"), "NO_CRD"),
    (po_tab("PO1", [("S", "", 0)], style="A1"), "NO_SIZES")])
def test_a_tab_that_cannot_be_used_is_left_out_alone(tab, reason):
    report = fill(tab, po_tab("PO2", [("M", "", 6)], style="A2"))
    assert report["status"] == "PASS" and sizes(report, "A2") == {"M": 6}
    assert sizes(report, "A1") == {None: 100} and sizes(report, "70127MW") == {None: 50}     # as in the master
    assert [(item["po"], item["reason"], item["sheet"]) for item in report["not_used"]] == [("PO1", reason, "Sheet1")]
    assert [w["code"] for w in report["warnings"]] == ["POS_NOT_USED"]
    alone = fill(tab)                                                      # nothing is left: nothing can be sent
    assert (alone["status"], alone["orders"], alone["errors"][0]["code"]) == ("CHECK FAILED", [], "NO_PO_USED")
    assert [item["reason"] for item in alone["not_used"]] == [reason]


def test_the_same_po_in_two_tabs():
    tab = po_tab("PO1", [("S", "", 5)], style="A1")
    copy = fill(tab, tab)
    assert sizes(copy, "A1") == {"S": 5} and [w["code"] for w in copy["warnings"]] == ["PO_COPY"] and copy["not_used"] == []
    other = fill(tab, po_tab("PO1", [("S", "", 6)], style="A1"), po_tab("PO2", [("M", "", 6)], style="A2"))
    assert sizes(other, "A1") == {None: 100} and [item["reason"] for item in other["not_used"]] == ["PO_TWICE"] * 2


def test_a_po_of_the_exports_list_without_a_tab_is_told():
    report = fill(po_tab("PO1", [("S", "", 5)], style="A1", listed=["PO1", "PO2"]))
    assert report["status"] == "PASS" and report["warnings"][0]["code"] == "PO_WITHOUT_TAB"
    assert "PO2" in report["warnings"][0]["message"]
