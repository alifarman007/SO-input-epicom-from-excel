"""Matching and updating: the sizes go into the order that was sent, on style and CRD."""

from __future__ import annotations

import copy
import json

import pytest

from helpers import FEB, MAR, buy, master, month, po_file, po_tab, row_of, sizes, workbook
from kontoor_so import SalesOrder, extract_orders, find_order

MASTER = master([buy("10A1", 100), buy("10A2", 200), buy("10201WAAL", 300, program="CVC")])
FIRST = extract_orders(MASTER, name="master.xlsx")


def put(report, *tabs, **more):
    """The order after a PO file (through JSON, as the portal keeps it)."""
    return extract_orders(po_file(*tabs), name="po.xlsx", saved={"SO": json.loads(json.dumps(report))}, **more)


def test_only_the_styles_of_the_file_change():
    report = put(FIRST, po_tab("PO1", [("S", "", 60), ("M", "", 50)], style="A1"))
    assert sizes(report, "A1") == {"S": 60, "M": 50}
    assert [line for line in report["orders"] if line["style"] != "A1"] == FIRST["orders"][1:]
    assert report["orders"][0] == {"po": "PO1", "style": "A1", "master_style": "10A1", "colour": "A1", "size": "S",
                                   "size_group": None, "delivery_date": "2027-03-11", "quantity": 60}
    row = row_of(report, "A1")                                             # the POs' total takes the master's place
    assert (row["master_quantity"], row["quantity"], row["difference"]) == (100, 110, 10)
    assert report["status"] == "PASS" and report["totals"]["quantity"] == 610


def test_the_same_po_again_replaces_its_lines():
    once = put(FIRST, po_tab("PO1", [("S", "", 60), ("M", "", 50)], style="A1"))
    again = put(once, po_tab("PO1", [("S", "", 70)], style="A1"))
    assert sizes(again, "A1") == {"S": 70} and again["totals"]["pos"] == 1
    assert put(again, po_tab("PO1", [("S", "", 70)], style="A1"))["orders"] == again["orders"]


def test_two_pos_of_one_style_and_crd_are_added_up():
    once = put(FIRST, po_tab("PO1", [("S", "", 60), ("M", "", 50)], style="A1"))
    both = put(once, po_tab("PO2", [("S", "", 5)], style="A1"))
    assert sizes(both, "A1") == {"S": 65, "M": 50}
    assert [line["po"] for line in both["orders"][:2]] == ["PO1, PO2", "PO1"]


def test_no_match_is_listed_not_guessed():
    report = put(FIRST, po_tab("PO1", [("S", "", 60)], crd="03/25/2027", style="A1"),
                 po_tab("PO2", [("S", "", 9)], style="ZZ9"), po_tab("PO3", [("S", "", 7)], style="A2"))
    assert sizes(report, "A1") == {None: 100} and sizes(report, "A2") == {"S": 7}
    assert [(item["po"], item["reason"], item["quantity"]) for item in report["not_used"]] == [("PO1", "NO_MATCH", 60),
                                                                                             ("PO2", "NO_MATCH", 9)]
    assert "style A1 with CRD 2027-03-11, not 2027-03-25" in report["not_used"][0]["message"]
    assert "no style ZZ9" in report["not_used"][1]["message"]


def test_a_po_whose_crd_changed_is_listed_and_its_sizes_stay():
    data = master([buy("10A1", 100), buy("10A1", 40, FEB)])                # the new CRD even fits another row
    once = put(extract_orders(data), po_tab("PO1", [("S", "", 60)], style="A1"))
    moved = put(once, po_tab("PO1", [("S", "", 60)], crd="02/25/2027", style="A1"),
                po_tab("PO2", [("M", "", 40)], crd="02/25/2027", style="A1"))
    assert [(item["po"], item["reason"]) for item in moved["not_used"]] == [("PO1", "CRD_CHANGED")]
    assert [(line["delivery_date"], line["size"], line["quantity"]) for line in moved["orders"]] == [
        ("2027-03-11", "S", 60), ("2027-02-25", "M", 40)]


def test_a_typed_colour_is_never_overwritten():
    sent = json.loads(json.dumps(FIRST))
    sent["orders"][2]["colour"] = "BLUE PLAID"
    report = put(sent, po_tab("PO1", [("S", "", 60), ("M", "", 50)], style="201WAAL"))
    assert {line["colour"] for line in report["orders"] if line["style"] == "201WAAL"} == {"BLUE PLAID"}
    assert "BLUE PLAID" == row_of(put(report, po_tab("PO1", [("S", "", 1)], style="201WAAL")), "201WAAL")["colour"]
    # ... also when the style left the list of exceptions since, and when the master file is sent again
    assert row_of(put(report, po_tab("PO1", [("S", "", 1)], style="201WAAL"), exceptions=[]), "201WAAL")["colour"] == "BLUE PLAID"
    assert row_of(extract_orders(MASTER, saved={"SO": report}), "201WAAL")["colour"] == "BLUE PLAID"


def test_a_style_added_to_the_list_later_needs_a_colour():
    report = put(FIRST, po_tab("PO1", [("S", "", 60)], style="A1"), exceptions=["A1"])
    assert row_of(report, "A1")["needs_colour"] and row_of(report, "A1")["colour"] is None
    assert row_of(report, "201WAAL")["colour"] == "201WAAL"


def test_the_master_file_again_keeps_the_sizes():
    filled = put(FIRST, po_tab("PO1", [("S", "", 60)], style="A1"), po_tab("PO2", [("M", "", 9)], style="A2"))
    newer = master([buy("10A1", 150), buy("10A2", 200, FEB), buy("10A3", 5)])     # A2 has another CRD now
    report = extract_orders(newer, saved={"SO": filled})
    assert report["based_on"] == "SO" and report["kind"] == "master"
    assert sizes(report, "A1") == {"S": 60} and row_of(report, "A1")["master_quantity"] == 150
    assert sizes(report, "A2") == {None: 200} and sizes(report, "A3") == {None: 5}
    assert [(item["po"], item["reason"]) for item in report["not_used"]] == [("PO2", "NO_MATCH")]
    # the PO with the new CRD fits now
    assert sizes(put(report, po_tab("PO2", [("M", "", 9)], crd="02/25/2027", style="A2")), "A2") == {"M": 9}


def test_the_same_style_in_two_months():
    two = master([buy("10A1", 100)], Sep=[buy("10A1", 30, FEB), buy("10B1", 5, FEB)])
    saved = {"SEP": extract_orders(two, tab="Sep Buy"), "OCT": extract_orders(two, tab="Oct Buy")}
    october = po_tab("PO1", [("S", "", 100)], style="A1")
    report = extract_orders(po_file(october), saved=saved)
    assert report["based_on"] == "OCT" and report["tab"] == "Oct Buy" and sizes(report, "A1") == {"S": 100}
    # a file with both months: one order first; once it was sent, the same file goes into the other
    mixed = po_file(october, po_tab("PO2", [("S", "", 30)], crd="02/25/2027", style="A1"),
                    po_tab("PO3", [("S", "", 5)], crd="02/25/2027", style="B1"))
    first = extract_orders(mixed, saved=saved)
    assert first["based_on"] == "SEP" and [item["po"] for item in first["not_used"]] == ["PO1"]
    assert "it fits oct ('oct buy')" in first["not_used"][0]["message"].lower()
    second = extract_orders(mixed, saved={**saved, "SEP": first})
    assert second["based_on"] == "OCT" and sizes(second, "A1") == {"S": 100}
    assert {item["reason"] for item in second["not_used"]} == {"OTHER_ORDER"} and second["warnings"] == []


def test_a_po_of_another_month_with_a_new_crd():
    two = master([buy("10A1", 100), buy("10A2", 20)], Sep=[buy("10A1", 30, FEB)])
    september = extract_orders(po_file(po_tab("PO1", [("S", "", 30)], crd="02/25/2027", style="A1")),
                               saved={"SEP": extract_orders(two, tab="Sep Buy")})
    report = extract_orders(po_file(po_tab("PO1", [("S", "", 30)], style="A1"), po_tab("PO2", [("S", "", 20)], style="A2")),
                            saved={"SEP": september, "OCT": extract_orders(two, tab="Oct Buy")})
    assert report["based_on"] == "OCT" and sizes(report, "A1") == {None: 100} and sizes(report, "A2") == {"S": 20}
    assert [(item["po"], item["reason"]) for item in report["not_used"]] == [("PO1", "CRD_CHANGED")]


def test_a_po_file_before_the_master():
    report = extract_orders(po_file(po_tab("PO1", [("S", "", 60)], style="A1")))
    assert report["status"] == "CHECK FAILED" and report["errors"][0]["code"] == "NO_MASTER"
    assert [(line["po"], line["size"], line["quantity"]) for line in report["orders"]] == [("PO1", "S", 60)]


@pytest.mark.parametrize("change", [
    lambda r: r.pop("styles"), lambda r: r.pop("pos"), lambda r: r["orders"].pop(), lambda r: r.update(orders=None),
    lambda r: r["orders"][0].update(quantity=1), lambda r: r["styles"][0].update(delivery_date="soon"),
    lambda r: r["styles"][0].update(master_quantity="many"), lambda r: r.update(pos=[{"po": "PO1"}]), lambda r: r["styles"].append(5)])
def test_an_order_that_was_changed_by_hand_is_refused(change):
    report = copy.deepcopy(FIRST)
    change(report)
    with pytest.raises(ValueError):
        SalesOrder.from_report(report)


def test_the_page_may_add_file_numbers_and_colours():
    report = copy.deepcopy(FIRST)
    for line in report["orders"]:
        line["file_no"] = "EPVN-01867"
        line["colour"] = line["colour"] or "RED CHECK"
    assert {row.colour for row in SalesOrder.from_report(report).rows} == {None, "RED CHECK"}


# --- which order a master file belongs to ---------------------------------------------------------

TITLE = "Carryover Buy - Oct (Season: Sum 27)"


def months(*tabs):
    """A master file of (tab name, title, rows)."""
    return workbook({name: month(title, rows) for name, title, rows in tabs})


def test_the_master_again_is_the_same_order():
    first = extract_orders(master([buy("A1", 100), buy("A2", 200)]))
    again = extract_orders(master([buy("A1", 150), buy("A3", 50)]), saved={"SO": first})
    assert again["based_on"] == "SO" and find_order(first, {"SO": again}) == "SO"


def test_another_month_with_a_style_and_crd_of_this_one_is_a_new_order():
    october = extract_orders(master([buy("A1", 100), buy("A2", 200), buy("A3", 300)]))
    november = months(("Nov Buy", "Carryover Buy - Nov (Season: Sum 27)", [buy("A1", 10), buy("B1", 20), buy("B2", 30)]))
    assert extract_orders(november, saved={"SO": october})["based_on"] is None


def test_a_renamed_tab_is_the_same_order_when_half_of_it_is():
    october = extract_orders(master([buy("A1", 100), buy("A2", 200), buy("A3", 300)]))
    renamed = months(("Oct Buy (final)", TITLE, [buy("A1", 100), buy("A2", 250), buy("A4", 50)]))
    assert extract_orders(renamed, saved={"SO": october})["based_on"] == "SO"


def test_every_crd_moved_is_the_same_order_and_keeps_the_typed_colours():
    first = extract_orders(master([buy("10201WAAL", 100), buy("A2", 200)]))
    first["orders"][0]["colour"] = "NAVY PLAID"
    sent = put(first, po_tab("1", [("M", "", 200)], style="A2"))
    moved = extract_orders(master([buy("10201WAAL", 100, FEB), buy("A2", 200, FEB)]), saved={"SO": sent})
    assert moved["based_on"] == "SO"
    assert [line["colour"] for line in moved["orders"]] == ["NAVY PLAID", "A2"]
    assert [item["reason"] for item in moved["not_used"]] == ["NO_MATCH"]        # its sizes are of the old CRD


def test_next_years_tab_of_the_same_name_is_a_new_order():
    first = extract_orders(master([buy("A1", 100)]))
    next_year = months(("Oct Buy", "Carryover Buy - Oct (Season: Sum 28)", [buy("A1", 100, "03/09/2028")]))
    assert extract_orders(next_year, saved={"SO": first})["based_on"] is None


def test_a_colour_that_was_not_typed_for_a_crd_is_not_taken_from_another_one():
    both = extract_orders(master([buy("10201WAAL", 100, FEB), buy("10201WAAL", 200, MAR)]))
    both["orders"][0]["colour"] = "NAVY PLAID"
    again = extract_orders(master([buy("10201WAAL", 100, FEB), buy("10201WAAL", 200, MAR)]), saved={"SO": both})
    assert [line["colour"] for line in again["orders"]] == ["NAVY PLAID", None]
