"""Small reports built in memory (helpers.py writes them in the layout of Next's report): items and pages, the rounding,
missing and odd values, the checks, and files that are no Next report."""

import io
import zipfile
from datetime import date
from decimal import Decimal

import openpyxl
import pytest

from helpers import (DAY, OTHER_DAY, SHEET, Delivery, Item, codes, lines, quantities, report_file, to_bytes,
                     workbook)
from next_so import InputFileError, extract_orders, is_order_file
from next_so import builder, excel
from next_so.builder import half_up, round_to_total
from next_so.excel import number_text, parse_number

BROWN = "355889-PULL ON BROWN BG"


def read(items, **kwargs):
    return extract_orders(report_file(items, **kwargs), name="x.xlsx")


def one(quantities, **fields):
    """One item with one delivery."""
    return [Item(355889, "PULL ON BROWN BG", [Delivery(quantities, **fields)])]


def extract(book):
    return extract_orders(to_bytes(book), name="x.xlsx")


def messages(report, kind="errors"):
    return [issue["message"] for issue in report[kind]]


# --- the order lines ------------------------------------------------------------------------------

def test_one_delivery():
    report = read(one([10, 20, 30]))
    assert (report["status"], report["errors"], report["warnings"]) == ("PASS", [], [])
    line = {"po": "KG8545774", "type": "Online", "delivery_no": "1", "style": BROWN, "colour": "Brown",
            "delivery_date": "2026-03-02"}
    assert report["orders"] == [{**line, "size": "26 S", "item_option": "355-889-101", "quantity": 10},
                                {**line, "size": "28 S", "item_option": "355-889-129", "quantity": 20},
                                {**line, "size": "30 S", "item_option": "355-889-138", "quantity": 30}]
    assert report["message"] == ("Booking NXTB1373244: 3 order lines, 60 units, 1 style, 1 PO, 1 delivery; delivery date "
                                 "2026-03-02. No errors (0 warning(s)).")
    assert report["totals"] == {"lines": 3, "quantity": 60, "styles": 1, "pos": 1, "deliveries": 1, "colours": 1,
                                "delivery_dates": 1, "undated_quantity": 0, "file_quantity": 60}


@pytest.mark.parametrize("count, per_row, rows", [(15, 10, 2), (25, 10, 3), (10, 10, 1), (25, 4, 7), (1, 10, 1)])
def test_sizes_in_rows_of_ten(count, per_row, rows):
    """The heading row has the first 10 sizes; the others are in Item / Option, Size and Quantity rows below it."""
    units = list(range(1, count + 1))
    report = read(one(units), per_row=per_row)
    assert (report["status"], quantities(report), report["source"]["rows"]) == ("PASS", units, rows)
    if count == 25:
        assert [o["size"] for o in report["orders"]][9:12] == ["34 R", "36 R", "30 L"]
        assert [o["item_option"] for o in report["orders"]][9:12] == ["355-889-222", "355-889-231", "355-889-316"]


def test_deliveries_on_a_later_page_belong_to_the_item_above():
    """A new page of an item repeats the notes, not the Item Number."""
    items = [Item(355909, "PULL ON KHAKI BG", [Delivery([1, 2], "KG1"), Delivery([3, 4], "KG2", "Retail", page=True),
                                              Delivery([5], "KG2", "Retail", "2")]),
             Item(355955, "PULL ON STONE BG", [Delivery([6], "KG3", day=OTHER_DAY)])]
    report = read(items)
    got = [(o["po"], o["type"], o["delivery_no"], o["style"], o["colour"], o["item_option"], o["quantity"])
           for o in report["orders"]]
    khaki = "355909-PULL ON KHAKI BG"
    assert got == [("KG1", "Online", "1", khaki, "Khaki", "355-909-101", 1), ("KG1", "Online", "1", khaki, "Khaki", "355-909-129", 2),
                   ("KG2", "Retail", "1", khaki, "Khaki", "355-909-101", 3), ("KG2", "Retail", "1", khaki, "Khaki", "355-909-129", 4),
                   ("KG2", "Retail", "2", khaki, "Khaki", "355-909-101", 5),
                   ("KG3", "Online", "1", "355955-PULL ON STONE BG", "Stone", "355-955-101", 6)]
    assert (report["status"], report["warnings"]) == ("PASS", [])
    assert "6 order lines, 21 units, 2 styles, 3 POs, 4 deliveries; 2 delivery dates, 2026-02-20 to 2026-03-02." in report["message"]


def test_a_report_moved_to_other_columns():
    items = one([10, 20, 30])
    report, moved = read(items), read(items, offset=3)
    assert (moved["status"], moved["orders"]) == ("PASS", report["orders"])
    columns = {name: c["column"] for name, c in moved["source"]["columns"].items()}
    assert columns == {"po": "I", "type": "F", "delivery_no": "J", "style": "G", "size": "M", "quantity": "M",
                       "delivery_date": "K", "item_option": "M"}
    assert moved["source"]["checked_with"] == {"header": "Total", "column": "L", "quantity": 60}


def test_the_columns_of_each_delivery_come_from_its_own_heading_row():
    book, where = workbook([Item(355889, "PULL ON BROWN BG", [Delivery([1, 2]), Delivery([3, 4], "KG2", number="2")])])
    ws = book.active
    for row in (where[1]["heading"], where[1]["data"]):                  # Delivery and Total change places
        ws[f"G{row}"].value, ws[f"I{row}"].value = ws[f"I{row}"].value, ws[f"G{row}"].value
    report = extract(book)
    assert (report["status"], report["warnings"]) == ("PASS", [])
    assert [(o["po"], o["delivery_no"], o["quantity"]) for o in report["orders"]] == [
        ("KG8545774", "1", 1), ("KG8545774", "1", 2), ("KG2", "2", 3), ("KG2", "2", 4)]
    assert report["source"]["columns"]["delivery_no"] == {"header": "Delivery", "column": "G"}    # the first heading row


def test_a_quantity_row_right_below_a_heading_row_starts_a_delivery():
    """Even when its Type ... Total cells are all blank: its sizes do not join the delivery above."""
    report = read([Item(355889, "PULL ON BROWN BG", [Delivery([1, 2]), Delivery([3, 4], None, None, None, None, None)])])
    assert report["source"]["deliveries"] == 2 and report["validation"]["failures"] == []
    assert [(o["po"], o["delivery_no"], o["delivery_date"], o["quantity"]) for o in report["orders"]][2:] == [
        (None, None, None, 3), (None, None, None, 4)]
    assert codes(report, "errors") == ["MISSING_PO", "MISSING_TYPE", "MISSING_DELIVERY_DATE"]
    assert codes(report) == ["NOT_CHECKED"]


def test_a_quantity_row_with_a_contract_no_starts_a_delivery():
    """Without a heading row of its own: a Quantity row with a value in the Type ... Total columns is a new delivery of the
    item, its quantities against the sizes above (the ones of the delivery before it)."""
    book, where = workbook(one([10, 20]))
    ws = book.active
    row = where[0]["quantity_rows"][-1] + 1
    for column, value in zip("CFGHIJKL", ["Retail", "KG9", 2, OTHER_DAY, 7, "Quantity", 3, 4]):
        ws[f"{column}{row}"] = value
    report = extract(book)
    assert (report["status"], report["errors"], report["warnings"]) == ("PASS", [], [])
    assert [(o["po"], o["type"], o["delivery_no"], o["size"], o["item_option"], o["delivery_date"], o["quantity"])
            for o in report["orders"]] == [
        ("KG8545774", "Online", "1", "26 S", "355-889-101", "2026-03-02", 10),
        ("KG8545774", "Online", "1", "28 S", "355-889-129", "2026-03-02", 20),
        ("KG9", "Retail", "2", "26 S", "355-889-101", "2026-02-20", 3),
        ("KG9", "Retail", "2", "28 S", "355-889-129", "2026-02-20", 4)]
    assert (report["source"]["deliveries"], report["totals"]["deliveries"], report["validation"]["file_quantity"]) == (2, 2, 37)


def test_cell_texts():
    report = read([Item(" 355889 ", "PULL  ON   BROWN BG", [Delivery([1], 8545774, "Retail", 1)]),
                   Item(355909.0, "Pull On Khaki bg", [Delivery([2], "KG2", number=2.0)])])
    assert [(o["po"], o["type"], o["delivery_no"], o["style"], o["colour"]) for o in report["orders"]] == [
        ("8545774", "Retail", "1", BROWN, "Brown"), ("KG2", "Online", "2", "355909-Pull On Khaki bg", "Khaki")]
    assert report["status"] == "PASS"


@pytest.mark.parametrize("description", ["SIZE", "Quantity", "Item / Option"])
def test_a_description_that_is_a_row_label(description):
    """Only the label column, or the first cell of a row, says what the row is."""
    report = read([Item(355889, description, [Delivery([1, 2])])])
    assert {o["style"] for o in report["orders"]} == {f"355889-{description}"} and quantities(report) == [1, 2]
    assert codes(report, "errors") == [] and codes(report) == ["COLOUR_GUESSED"]


def test_zero_and_blank_quantities_give_no_line():
    report = read(one([10, 0, None, 5]))
    assert [(o["size"], o["quantity"]) for o in report["orders"]] == [("26 S", 10), ("32 S", 5)]
    assert (report["status"], report["warnings"]) == ("PASS", [])


def test_quantities_written_as_text():
    report = read(one(["1,200", " 12 ", "7"], total=1219))
    assert (report["status"], quantities(report)) == ("PASS", [1200, 12, 7])


# --- the rounding --------------------------------------------------------------------------------

@pytest.mark.parametrize("values, total, rounded", [
    (["1.5", "1.5", "1.5", "1.5"], 6, [2, 2, 1, 1]),        # the same decimals: the earlier sizes first
    (["10", "20.5", "30.5"], 61, [10, 21, 30]),             # a whole number never gets one more
    (["0.4", "0.4", "0.4", "0.8"], 2, [1, 0, 0, 1]),
    (["136.5", "1438.5"], 1575, [137, 1438]),
    (["39.9", "121.8", "156.45"], 318, [40, 122, 156]),
    (["5", "6"], 11, [5, 6]), ([], 0, []),
])
def test_round_to_total(values, total, rounded):
    assert round_to_total([Decimal(v) for v in values], total) == rounded and sum(rounded) == total


@pytest.mark.parametrize("value, whole", [("136.5", 137), ("135.45", 135), ("0.5", 1), ("2.5", 3), ("2.4999", 2), ("7", 7)])
def test_half_up(value, whole):
    assert half_up(Decimal(value)) == whole                              # round(2.5) would be 2


def test_quantities_with_decimals_are_rounded_to_the_total():
    report = read(one([1.5, 1.5, 1.5, 1.5], total=6))
    assert (report["status"], quantities(report), codes(report)) == ("PASS", [2, 2, 1, 1], ["QUANTITY_ROUNDED"])
    assert messages(report, "warnings") == [
        "4 quantities of the file have decimals (Excel shows them rounded). They were rounded to whole pieces so that the "
        "sizes of each delivery add up to its Total. 2 differ from rounding the cell on its own: M19 (30 S): 1.5 -> 1 (on "
        "its own 2); N19 (32 S): 1.5 -> 1 (on its own 2)."]
    assert (report["warnings"][0]["row"], report["warnings"][0]["cell"]) == (19, "M19")


def test_a_size_rounded_to_0_gives_no_line():
    report = read(one([0.4, 0.4, 0.4, 0.8], total=2))
    assert [(o["size"], o["quantity"]) for o in report["orders"]] == [("26 S", 1), ("32 S", 1)]
    assert report["status"] == "PASS"


def test_excel_float_noise():
    report = read(one([39.9, 121.80000000000001, 38.3], total=200))
    assert (report["status"], quantities(report)) == ("PASS", [40, 122, 38])
    assert "1 differs from rounding the cell on its own: O19" not in report["warnings"][0]["message"]
    assert report["warnings"][0]["message"].endswith("Each is the cell rounded on its own.")


def test_rounding_that_matches_the_cells_says_so():
    report = read(one([1.4, 1.6], total=3))
    assert quantities(report) == [1, 2] and messages(report, "warnings")[0].endswith("Each is the cell rounded on its own.")


@pytest.mark.parametrize("values, total, rounded", [([10.2, 20.1, 30.1], 60.4, [10, 20, 30]),
                                                    ([10.2, 20.2, 30.2], 60.6, [11, 20, 30])])
def test_a_total_with_decimals(values, total, rounded):
    """The sizes add up to it; they are rounded to add up to it rounded."""
    report = read(one(values, total=total))
    assert (report["status"], quantities(report), codes(report)) == ("PASS", rounded, ["QUANTITY_ROUNDED"])
    assert report["validation"]["file_quantity"] == sum(rounded)


def test_a_total_with_decimals_is_compared_as_written():
    """Whole sizes adding up to 1,575 do not fit a Total of 1,575.4 (only the target of the rounding is the Total rounded
    half up): DELIVERY_TOTAL, each size rounded on its own."""
    report = read(one([1000, 575], total=1575.4))
    assert [f["code"] for f in report["validation"]["failures"]] == ["DELIVERY_TOTAL"] and quantities(report) == [1000, 575]
    assert "sizes 1,575, Total 1,575.4." in report["validation"]["failures"][0]["message"]


def test_the_rounding_warning_names_the_deliveries_not_rounded_to_their_total():
    report = read([Item(355889, "PULL ON BROWN BG", [Delivery([1.5, 1.5], total=4), Delivery([1.5, 1.5, 1.5], "KG2",
                                                                                              total=None)])])
    assert messages(report, "warnings")[0] == (
        "5 quantities of the file have decimals (Excel shows them rounded). They were rounded to whole pieces so that the "
        "sizes of each delivery add up to its Total, except 1 delivery whose sizes do not add up to the Total (each cell "
        "is rounded on its own, see DELIVERY_TOTAL) and 1 delivery without a Total (the sizes are rounded so that they add "
        "up to their sum, rounded). 1 differs from rounding the cell on its own: M27 (30 S): 1.5 -> 1 (on its own 2).")


def test_a_delivery_without_a_total():
    report = read(one([1.5, 1.5, 1.5], total=None))
    assert (report["status"], quantities(report)) == ("PASS", [2, 2, 1])        # 4.5 is 5
    assert codes(report) == ["QUANTITY_ROUNDED", "NOT_CHECKED"]
    assert messages(report, "warnings")[1] == ("Row 19: the delivery has no Total, so it could not be checked that its sizes "
                                               "add up to it (quantities with decimals are rounded so that they add up to "
                                               "their sum, rounded).")
    assert report["validation"]["file_quantity"] == 0 and "5 units, 1 style" in report["message"]
    assert messages(report, "warnings")[0].startswith(
        "3 quantities of the file have decimals (Excel shows them rounded). They were rounded to whole pieces so that the "
        "sizes of each delivery add up to its Total, except 1 delivery without a Total (the sizes are rounded so that they "
        "add up to their sum, rounded). 1 differs")
    # the lines of the deliveries that have a Total add up to them: no "(Totals: 30)" next to the 35 units, which would
    # read like a difference (the delivery without a Total is not compared, NOT_CHECKED says so)
    mixed = read([Item(355889, "PULL ON BROWN BG", [Delivery([10, 20]), Delivery([5], "KG2", total=None)])])
    assert mixed["status"] == "PASS" and "3 order lines, 35 units, 1 style" in mixed["message"]
    assert mixed["totals"]["file_quantity"] == mixed["source"]["checked_with"]["quantity"] == 30
    off = read([Item(355889, "PULL ON BROWN BG", [Delivery([10, 20], total=31), Delivery([5], "KG2", total=None)])])
    assert "3 order lines, 35 units (Totals: 31), " in off["message"]        # a real difference is still shown


def test_sizes_that_do_not_add_up_to_the_total():
    report = read(one([10, 20, 30], total=61))
    assert (report["status"], report["errors"], quantities(report)) == ("CHECK FAILED", [], [10, 20, 30])
    failure, = report["validation"]["failures"]
    assert (failure["code"], failure["row"], failure["cell"]) == ("DELIVERY_TOTAL", 19, "I19")
    assert failure["message"] == ("The sizes of 1 delivery do not add up to the Total: row 19 (contract KG8545774, delivery "
                                  "1): sizes 60, Total 61. Each of their quantities is rounded on its own.")
    assert "3 order lines, 60 units (Totals: 61), " in report["message"]
    report = read(one([1.5, 1.5], total=4))                  # each rounded on its own: 2 and 2
    assert (quantities(report), codes(report, "errors")) == ([2, 2], [])
    assert [f["code"] for f in report["validation"]["failures"]] == ["DELIVERY_TOTAL"]
    assert "sizes 3, Total 4" in report["validation"]["failures"][0]["message"]
    report = read(one([1, 2], contract=None, total=5))
    assert "Total: row 19 (no Contract No, delivery 1): sizes 3, Total 5." in report["validation"]["failures"][0]["message"]


@pytest.mark.parametrize("values, total, fits, rounded", [
    ([10.005, 20.005], 30, True, [10, 20]),               # 30.01: within 0.01 of the Total
    ([9.995, 20.0], 30, True, [10, 20]),                  # 29.995
    ([10.01, 20.01], 30, False, [10, 20]),                # 30.02: more than 0.01 off
    ([10.4, 20.4], 30, False, [10, 20]),                  # 30.8: each rounded on its own
])
def test_the_sizes_fit_the_total_within_a_hundredth(values, total, fits, rounded):
    report = read(one(values, total=total))
    failures = [f["code"] for f in report["validation"]["failures"]]
    assert (quantities(report), failures, report["status"]) == (rounded, [] if fits else ["DELIVERY_TOTAL"],
                                                                "PASS" if fits else "CHECK FAILED")


def test_units_that_the_reader_would_lose_do_not_go_unseen(monkeypatch):
    """The order lines are compared with the Totals (here the lines lose what is put into them)."""
    class Lossy(builder.Line):
        quantity = property(lambda self: 0, lambda self, value: None)
    monkeypatch.setattr(builder, "Line", Lossy)
    report = read(one([10, 20, 30]))
    assert [f["code"] for f in report["validation"]["failures"]] == ["FILE_TOTAL"] and report["status"] == "CHECK FAILED"
    assert report["validation"]["failures"][0]["message"] == (
        "The order lines hold 0 units and the quantities that could not be used 0, but the Totals of the deliveries add up "
        "to 60 (apart from the differences in DELIVERY_TOTAL and the deliveries without a Total).")


# --- items ---------------------------------------------------------------------------------------

def test_a_delivery_without_an_item_number_above_it():
    report = read([Item(rows=False, deliveries=[Delivery([1, 2])]),
                   Item(355909, "PULL ON KHAKI BG", [Delivery([3], "KG2")])])
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["MISSING_ITEM"]
    assert messages(report) == ["No Item Number above 1 delivery, so it has no style: row 15 (contract KG8545774, delivery "
                                "1). Its 3 units are not used."]
    assert [o["po"] for o in report["orders"]] == ["KG2"] and report["validation"]["not_used_quantity"] == 3
    assert report["validation"]["failures"] == []


def test_a_blank_item_number():
    report = read([Item(None, "PULL ON BROWN BG", [Delivery([1, 2]), Delivery([3], "KG2")])])
    assert codes(report, "errors") == ["MISSING_ITEM"] and report["orders"] == []
    assert messages(report)[0] == ("No Item Number above 2 deliveries, so they have no style: row 19 (contract KG8545774, "
                                   "delivery 1): the Item Number of row 10 is blank; row 27 (contract KG2, delivery 1): the "
                                   "Item Number of row 10 is blank. Their 6 units are not used.")


def test_an_item_description_without_its_item_number():
    book, where = workbook([Item(355889, "PULL ON BROWN BG", [Delivery([1])]),
                            Item(355909, "PULL ON KHAKI BG", [Delivery([2], "KG2")])])
    book.active[f"C{where[1]['item']}"] = book.active[f"D{where[1]['item']}"] = None
    report = extract(book)
    assert codes(report, "errors") == ["MISSING_ITEM"] and lines(report) == [
        ("KG8545774", "1", BROWN, "26 S", "355-889-101", "2026-03-02", 1)]
    assert messages(report) == [f"No Item Number above 1 delivery, so it has no style: row {where[1]['data']} (contract KG2, "
                                f"delivery 1): only the Item Description 'PULL ON KHAKI BG' (row {where[1]['item'] + 1}). Its 2 "
                                "units are not used."]


def test_an_item_description_row_without_a_value_or_an_item_number():
    """It is not called a blank Item Number (the file has no Item Number row at all)."""
    book, _ = workbook([Item(rows=False, deliveries=[Delivery([1, 2])])])
    book.active["C11"] = "Item Description"
    report = extract(book)
    assert messages(report) == ["No Item Number above 1 delivery, so it has no style: row 15 (contract KG8545774, delivery "
                                "1): only an Item Description row (row 11), without a value. Its 3 units are not used."]


def test_an_item_without_description():
    report = read([Item(355889, None, [Delivery([1, 2])])])
    assert codes(report, "errors") == ["MISSING_DESCRIPTION"] and report["status"] == "CHECK FAILED"
    assert {(o["style"], o["colour"]) for o in report["orders"]} == {(None, None)}
    error = report["errors"][0]
    assert (error["row"], error["cell"], error["message"]) == (11, "D11", "Item 355889 (row 10) has no Item Description, "
                                                               "so its lines have no style and no colour.")


def test_item_number_rows_deleted():
    """The deliveries of the second item fall under the first one: their Item / Option codes tell."""
    book, where = workbook([Item(355889, "PULL ON BROWN BG", [Delivery([1, 2])]),
                            Item(355909, "PULL ON KHAKI BG", [Delivery([3], "KG2")])])
    for column in "CD":
        for row in (where[1]["item"], where[1]["item"] + 1):
            book.active[f"{column}{row}"] = None
    report = extract(book)
    assert codes(report, "errors") == ["ITEM_MISMATCH"] and {o["style"] for o in report["orders"]} == {BROWN}
    assert messages(report) == ["Row 33 (contract KG2, delivery 1): the Item / Option codes are of item 355909 "
                                "(355-909-101), but the Item Number above the delivery is 355889 (row 10). Were Item Number "
                                "rows deleted? The lines are made with item 355889."]


def test_item_mismatch_is_said_once_per_delivery():
    book, where = workbook([Item(355889, "PULL ON BROWN BG", [Delivery([1, 2])]),
                            Item(355909, "PULL ON KHAKI BG", [Delivery([3, 4, 5], "KG2"), Delivery([6, 7], "KG3", page=True)])])
    for column in "CD":
        for row in (where[1]["item"], where[1]["item"] + 1):
            book.active[f"{column}{row}"] = None
    report = extract(book)
    assert [(e["code"], e["row"]) for e in report["errors"]] == [("ITEM_MISMATCH", where[1]["data"]),
                                                                  ("ITEM_MISMATCH", where[2]["data"])]
    assert len(report["orders"]) == 7 and {o["style"] for o in report["orders"]} == {BROWN}


def test_codes_of_another_form_are_not_checked():
    report = read(one([1, 2], options=["A1", "355889101"]))
    assert (report["status"], [o["item_option"] for o in report["orders"]]) == ("PASS", ["A1", "355889101"])
    report = read([Item("ABC", "PULL ON BROWN BG", [Delivery([1], options=["355-889-101"])])])
    assert report["status"] == "PASS"                                    # the item number has no digits
    report = read([Item(55889, "PULL ON BROWN BG", [Delivery([1], options=["055-889-101"])])])
    assert report["status"] == "PASS"                                    # (a lost leading zero)


def test_one_option_code_with_two_sizes():
    book, where = workbook([Item(355889, "PULL ON BROWN BG", [Delivery([1, 2]),
                                                              Delivery([3, 4], "KG2", options=["355-889-129", "355-889-101"])])])
    report = extract(book)
    heading = where[1]["heading"]
    assert codes(report, "errors") == ["OPTION_CONFLICT"]
    assert messages(report) == [f"Item 355889: the same Item / Option code has two sizes: 355-889-101 is size 26 S (K18) and "
                                f"size 28 S (L{heading}); 355-889-129 is size 28 S (L18) and size 26 S (K{heading})."]
    assert report["errors"][0]["cell"] == f"L{heading}"


def test_a_size_twice_in_a_delivery():
    report = read(one([1, 2, 3], sizes=["26 S", "28 S", "26 S"]))
    assert codes(report, "errors") == ["SIZE_TWICE"] and quantities(report) == [1, 2, 3]
    assert messages(report) == ["Row 19 (contract KG8545774, delivery 1): the same size is in the delivery more than once: "
                                "size 26 S (K19, M19). Each is made a line of its own."]


def test_a_delivery_that_is_there_twice():
    report = read([Item(355889, "PULL ON BROWN BG", [Delivery([1, 2]), Delivery([1, 2])])])
    assert codes(report, "errors") == ["LINE_TWICE"] and len(report["orders"]) == 4
    assert messages(report) == ["The same order line is in the file more than once (a delivery copied?): "
                                f"{BROWN} size 26 S (contract KG8545774, delivery 1): rows 19, 27; {BROWN} size 28 S "
                                "(contract KG8545774, delivery 1): rows 19, 27."]
    assert report["errors"][0]["row"] == 27


# --- missing and odd values ----------------------------------------------------------------------

def test_missing_values():
    report = read(one([1, 2], contract=None, type=None, number=None, day=None))
    assert codes(report, "errors") == ["MISSING_PO", "MISSING_TYPE", "MISSING_DELIVERY_DATE"]
    assert messages(report) == ["Row 19: no Contract No, so the lines of this delivery have no PO.",
                                "Row 19: no Type, so the lines of this delivery have no type.",
                                "Row 19: no Ex-Factory Date, so the lines of this delivery have no delivery date."]
    assert [issue["cell"] for issue in report["errors"]] == ["F19", "C19", "H19"]
    assert {(o["po"], o["type"], o["delivery_no"], o["delivery_date"]) for o in report["orders"]} == {(None, None, None, None)}
    assert report["totals"]["undated_quantity"] == 3 and "; no delivery date. 3 error(s)" in report["message"]
    report = read(one([1, 2], number=None))                              # without a delivery number: no error
    assert (report["status"], {o["delivery_no"] for o in report["orders"]}) == ("PASS", {None})


@pytest.mark.parametrize("days, found, warning", [
    (["02-Mar-2026", "2/3/2026", "15/2/2026", "2026-03-04"], ["2026-03-02", "2026-03-02", "2026-02-15", "2026-03-04"], []),
    (["3/2/2026", "2/15/2026"], ["2026-03-02", "2026-02-15"], ["DATE_READ_MONTH_FIRST"]),        # one order for the file
    ([46083, date(2026, 2, 20)], ["2026-03-02", "2026-02-20"], []),                               # an Excel date number
])
def test_dates(days, found, warning):
    report = read([Item(355889, "PULL ON BROWN BG", [Delivery([1], f"KG{n}", day=day) for n, day in enumerate(days)])])
    assert ([o["delivery_date"] for o in report["orders"]], report["status"], codes(report)) == (found, "PASS", warning)


@pytest.mark.parametrize("value", [44621, DAY])
def test_a_workbook_that_counts_its_dates_from_1904(value):
    """A date kept as a plain number is 1,462 days later there (old Excel for Mac); a date cell needs no care."""
    from openpyxl.utils.datetime import CALENDAR_MAC_1904
    book, _ = workbook(one([1]))
    book.epoch = CALENDAR_MAC_1904
    book.active["H19"] = value
    report = extract(book)
    assert (report["status"], report["orders"][0]["delivery_date"]) == ("PASS", "2026-03-02")


def test_the_date_system_of_excel_365():
    """Excel 2013 and later write an <x15:workbookPr> (without date1904) after the real <workbookPr date1904="1">: the
    date system is still 1904 (round 3 read the last one, and a plain-number date was 1,462 days early)."""
    from openpyxl.utils.datetime import CALENDAR_MAC_1904
    book, _ = workbook(one([1]))
    book.epoch = CALENDAR_MAC_1904
    book.active["H19"] = 44621
    source, out = io.BytesIO(to_bytes(book)), io.BytesIO()
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as new:
        for info in old.infolist():
            data = old.read(info)
            if info.filename == "xl/workbook.xml":
                assert b'date1904="1"' in data
                data = data.replace(b"</workbook>", b'<extLst><ext uri="{140A7094-0E35-4892-8432-C4D2E57EDEB5}" xmlns:'
                                    b'x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"><x15:workbookPr'
                                    b' chartTrackingRefBase="1"/></ext></extLst></workbook>')
            new.writestr(info, data)
    report = extract_orders(out.getvalue(), name="x.xlsx")
    assert (report["status"], report["orders"][0]["delivery_date"]) == ("PASS", "2026-03-02")


def test_dates_that_cannot_be_read():
    report = read(one([1], day="soon"))
    assert codes(report, "errors") == ["INVALID_DATE"] and report["orders"][0]["delivery_date"] is None
    assert messages(report) == ["Row 19: the Ex-Factory Date 'soon' is not a date, so the lines have no delivery date."]
    report = read([Item(355889, "PULL ON BROWN BG", [Delivery([1], f"KG{n}", day=day) for n, day in
                                                     enumerate(["15/2/2026", "2/15/2026", "3/4/2026"])])])
    assert codes(report, "errors") == ["DATE_ORDER"] and report["errors"][0]["row"] == 35
    assert "of row 35 can be read in two ways" in messages(report)[0]


def test_quantities_that_are_no_numbers():
    report = read(one(["abc", -5, 10, "1,200", " 12.5 "], total=1222.5))
    assert codes(report, "errors") == ["INVALID_NUMBER"]
    assert messages(report) == ["2 quantities are not numbers of 0 or more: K19 'abc', L19 '-5'; these sizes are not used."]
    assert [(o["size"], o["quantity"]) for o in report["orders"]] == [("30 S", 10), ("32 S", 1200), ("34 S", 13)]
    assert report["validation"]["failures"] == []


def test_a_total_that_is_no_number():
    report = read(one([10, 20], total="many"))
    assert codes(report, "errors") == ["INVALID_NUMBER"] and codes(report) == [] and quantities(report) == [10, 20]
    assert messages(report) == ["Row 19 (contract KG8545774, delivery 1): the Total 'many' is not a number of 0 or more, so "
                                "it cannot be checked that the sizes add up to it."]


def test_a_quantity_without_a_size():
    report = read(one([10, 20, 30], sizes=["26 S", "28 S"]))
    assert codes(report, "errors") == ["MISSING_SIZE"] and quantities(report) == [10, 20]
    assert messages(report) == ["1 quantity has no size in its column: M19 (30). A Quantity row takes the sizes of the Size "
                                "row (or the heading row) right above it. Its 30 units are not used."]
    assert (report["validation"]["not_used_quantity"], report["validation"]["failures"]) == (30, [])


def test_a_second_quantity_row_under_one_size_row():
    book, where = workbook(one(list(range(1, 16))))
    ws = book.active
    below = where[0]["quantity_rows"][-1] + 1                           # the blank row below the last Quantity row
    ws[f"J{below}"], ws[f"K{below}"] = "Quantity", 7
    ws["I19"] = ws["I19"].value + 7
    report = extract(book)
    assert codes(report, "errors") == ["MISSING_SIZE"] and len(report["orders"]) == 15
    assert messages(report)[0].startswith(f"1 quantity has no size in its column: K{below} (7).")
    assert report["validation"]["failures"] == [] and report["validation"]["not_used_quantity"] == 7


@pytest.mark.parametrize("cell, effect", [
    ("F19", "po"), ("C19", "type"), ("G19", "delivery_no"), ("H19", "delivery_date"), ("I19", "total"), ("K19", "quantity"),
    ("K18", "size"), ("K17", "item_option"), ("D10", "item"), ("D11", "description"), ("D5", "supplier"),
    ("D7", "booking_ref"),
])
def test_an_excel_error_is_not_read_as_a_value(cell, effect):
    report = read(one([10, 20, 30]), errors={cell: "#N/A"})
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["INVALID_VALUE"]
    error = report["errors"][0]
    assert (error["row"], error["cell"]) == (int(cell[1:]), cell) and "shows the Excel error #N/A" in error["message"]
    first = report["orders"][0] if report["orders"] else {}
    failures = [f["code"] for f in report["validation"]["failures"]]
    assert codes(report) == []                                          # no NOT_CHECKED, MISSING_OPTION ...
    if effect in ("po", "type", "delivery_no", "delivery_date", "item_option"):
        assert first[effect] is None and len(report["orders"]) == 3 and failures == []
    elif effect == "total":
        assert quantities(report) == [10, 20, 30] and report["validation"]["file_quantity"] == 0
    elif effect == "quantity":
        assert quantities(report) == [20, 30] and failures == ["DELIVERY_TOTAL"]
    elif effect == "size":
        assert quantities(report) == [20, 30] and report["validation"]["not_used_quantity"] == 10 and failures == []
    elif effect == "item":
        assert report["orders"] == [] and report["validation"]["not_used_quantity"] == 60
    elif effect in ("supplier", "booking_ref"):
        assert report[effect] is None and len(report["orders"]) == 3 and failures == []
        assert error["message"].endswith(f"; the report has no {'supplier' if effect == 'supplier' else 'booking ref'}.")
    else:
        assert (first["style"], first["colour"]) == (None, None)


def test_sizes_without_an_item_option_code():
    report = read(one([1, 2], options=None))
    assert (report["status"], codes(report)) == ("PASS", ["MISSING_OPTION"])
    assert {o["item_option"] for o in report["orders"]} == {None}
    assert messages(report, "warnings") == ["2 sizes (row 17) have no Item / Option code above them, so their lines have no "
                                            "item option."]


# --- the sheet and the file ----------------------------------------------------------------------

def test_hidden_rows_are_read():
    plain = read(one(list(range(1, 16))))
    report = read(one(list(range(1, 16))), hidden=[19, 23])
    assert (codes(report), report["source"]["hidden_rows"], report["orders"]) == (["HIDDEN_ROWS"], 2, plain["orders"])
    assert messages(report, "warnings") == [f"2 of the 2 Quantity rows are hidden in sheet '{SHEET}' (rows 19, 23: a filter, "
                                            "or hidden rows). They are read like the other rows."]
    report = read(one([1]), hidden=[10, 11])                            # only the Quantity rows count
    assert (codes(report), report["source"]["hidden_rows"]) == ([], 0)


def test_another_report_sheet_is_not_read_in_silence():
    summary = [["Item", "Desc.", "Contarct", "Qty", "Ex-Fty"], [355909, "KG8545787-1", "PULL ON KHAKI BG", 1050, OTHER_DAY]]
    report = read(one([1]), more={"Sheet1": summary, "Copy": [["Type", "Destination", "Contract No", "Ex-Factory Date",
                                                               "Size"]]})
    assert codes(report) == ["OTHER_SHEETS"] and report["source"]["sheet"] == SHEET
    assert messages(report, "warnings") == [f"Only sheet '{SHEET}' is read, but 'Copy' is a Contract Confirmation Report too."]
    assert codes(read(one([1]), more={"Sheet1": summary})) == []        # the merchandiser's summary is no report


def test_a_hidden_sheet_is_not_read_before_the_visible_one():
    book, _ = workbook(one([1, 2]), merge=False)
    old = book.copy_worksheet(book.active)
    old.title, old["D10"], old.sheet_state = "old", 999999, "hidden"
    book.move_sheet(old, -1)
    report = extract(book)
    assert {o["style"] for o in report["orders"]} == {BROWN} and codes(report) == ["OTHER_SHEETS"]


def test_any_sheet_name():
    report = read(one([1]), sheet="D01234 Other Supplier")
    assert (report["status"], report["source"]["sheet"]) == ("PASS", "D01234 Other Supplier")


def test_an_old_xls_file(monkeypatch):
    monkeypatch.setattr(excel.Workbook, "is_xls", property(lambda self: True))
    monkeypatch.setattr(excel.Workbook, "hidden_rows", lambda self, sheet: None)
    report = read(one([1]))
    assert (report["status"], codes(report), report["source"]["hidden_rows"]) == ("PASS", ["XLS_FILE"], None)


def test_the_head_of_the_report():
    report = read(one([1, 2]), supplier=None, booking=None)
    assert (report["supplier"], report["booking_ref"]) == (None, None)
    assert report["message"].startswith("Next contract confirmation: 2 order lines, 3 units")
    book, where = workbook(one([1]), booking=None)
    book.active["C30"], book.active["D30"] = "Booking Ref:", "NXTB999"          # below the first item: not the head
    assert extract(book)["booking_ref"] is None


def test_no_order_lines():
    for report in (read(one([0, 0, 0])), read(one([]))):
        assert (report["status"], codes(report, "errors"), report["orders"]) == ("CHECK FAILED", ["NO_ORDER_LINES"], [])
        assert messages(report) == [f"Sheet '{SHEET}' has no delivery with a quantity."]
        assert report["message"] == ("Booking NXTB1373244: no order lines, the file has no usable delivery. 1 error(s), see "
                                     "errors.")


def test_not_a_next_report():
    book = openpyxl.Workbook()
    book.active.append(["Shipment", "Colorway", "Supplier Confirmed Qty"])
    data = to_bytes(book)
    assert not is_order_file(data) and not is_order_file(b"not a workbook") and is_order_file(report_file(one([1])))
    with pytest.raises(InputFileError, match=r"^No sheet of 'order.xlsx' is a Next Contract Confirmation Report: none has a "
                                             r"heading row with Type, Contract No, Ex-Factory Date, Size\. Sheets: 'Sheet'\.$"):
        extract_orders(data, name="order.xlsx")
    book.active.append(["Type", "Contract No", "Size"])
    with pytest.raises(InputFileError, match="The closest is sheet 'Sheet': it lacks Ex-Factory Date."):
        extract_orders(to_bytes(book), name="order.xlsx")
    with pytest.raises(InputFileError, match="as an Excel workbook"):
        extract_orders(b"not a workbook")


def test_is_order_file_wants_an_item_number_near_the_top():
    book, _ = workbook(one([1]), merge=False)
    book.active.insert_rows(1, 80)                                      # the report starts at row 83
    data = to_bytes(book)
    assert not is_order_file(data)
    report = extract_orders(data)                                       # (it is still read when asked for)
    assert (report["status"], quantities(report)) == ("PASS", [1])


# --- cells ---------------------------------------------------------------------------------------

@pytest.mark.parametrize("value, number", [
    (39.9, "39.9"), (121.80000000000001, "121.8"), (1575.0, "1575"), (7, "7"), ("1,152.5", "1152.5"), ("1,22,764", "122764"),
    (" 12 ", "12"), ("0", "0"), (".5", "0.5"), (-0.0, "0"), ("+3", "3"),
])
def test_parse_number(value, number):
    assert parse_number(value) == Decimal(number)


@pytest.mark.parametrize("value", ["abc", -5, "-5", "1,5", "1.5.2", "1e3", True, None, "", "  ", float("nan"), float("inf"),
                                   1e300, date(2026, 3, 2), "1 200"])
def test_not_a_number(value):
    with pytest.raises(ValueError):
        parse_number(value)


def test_number_text():
    assert [number_text(Decimal(v)) for v in ("1575.000000", "136.500000", "0.000000", "1234567.25")] == [
        "1,575", "136.5", "0", "1,234,567.25"]
    assert number_text(23625) == "23,625"
