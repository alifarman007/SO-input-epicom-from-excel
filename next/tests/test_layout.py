"""Rows that are not read: a delivery's Quantity label lost or renamed, a heading row or a Quantity row deleted, Item /
Option codes left without sizes, an item without any delivery. Each is an error: no delivery may vanish while the status
stays PASS (with 10 sizes or fewer a delivery has no second Quantity row that would give it away)."""

import io
import re
import zipfile
from datetime import datetime

import pytest

from helpers import Delivery, Item, codes, quantities, report_file, to_bytes, workbook
from next_so import InputFileError, extract_orders, is_order_file


def extract(book):
    return extract_orders(to_bytes(book), name="x.xlsx")


def messages(report):
    return [issue["message"] for issue in report["errors"]]


def two_items():
    """Two items of one delivery each (3 sizes): the second delivery is in rows 31 (Item / Option) to 33 (Quantity)."""
    return [Item(355889, "PULL ON BROWN BG", [Delivery([10, 20, 30])]),
            Item(355909, "PULL ON KHAKI BG", [Delivery([5, 6, 7], "KG2")])]


# --- a Quantity row that is not read ----------------------------------------------------------------

@pytest.mark.parametrize("label, shown", [(None, "blank"), ("Qty", "'Qty'"), ("Quantities", "'Quantities'")])
def test_a_quantity_label_lost_or_renamed(label, shown):
    book, where = workbook(two_items())
    row = where[1]["data"]
    book.active[f"J{row}"] = label
    report = extract(book)
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["UNREAD_ROW"] and codes(report) == []
    assert messages(report) == [f"Row {row} is not read, although it holds Contract No KG2, Delivery 1, Ex-Factory Date "
                                f"2026-03-02, Total 18 and 3 quantities: its cell J{row} (the column of 'Quantity') is "
                                f"{shown}, not 'Quantity'. Its 18 units are not used."]
    assert (report["errors"][0]["row"], report["errors"][0]["cell"]) == (row, f"J{row}")
    assert [o["po"] for o in report["orders"]] == ["KG8545774"] * 3           # the first delivery is still read


def test_a_quantity_label_that_shows_an_excel_error():
    _, where = workbook(two_items())
    row = where[1]["data"]
    report = extract_orders(report_file(two_items(), errors={f"J{row}": "#N/A"}), name="x.xlsx")
    assert codes(report, "errors") == ["INVALID_VALUE"]
    assert messages(report) == [f"Row {row}: the label cell J{row} shows the Excel error #N/A; the row is not read, so its "
                                "delivery is lost."]


def test_the_quantity_label_of_a_delivery_of_fifteen_sizes():
    """Its second Quantity row is not read either (it is not made a delivery without a Contract No and a date)."""
    book, _ = workbook([Item(355889, "PULL ON BROWN BG", [Delivery(list(range(1, 16)))])])
    book.active["J19"] = None
    report = extract(book)
    assert (report["status"], report["orders"], codes(report, "errors")) == ("CHECK FAILED", [], ["UNREAD_ROW", "UNREAD_ROW"])
    assert messages(report)[1] == "Row 23 is not read either: it goes on with the delivery of row 19, which is not read. " \
                                  "Its 65 units are not used."
    book, _ = workbook([Item(355889, "PULL ON BROWN BG", [Delivery(list(range(1, 16)))])])
    book.active["J23"] = "Qty"                                          # the second Quantity row: its Total tells too
    report = extract(book)
    assert codes(report, "errors") == ["UNREAD_ROW"] and [f["code"] for f in report["validation"]["failures"]] == [
        "DELIVERY_TOTAL"]
    assert len(report["orders"]) == 10


def test_a_deleted_heading_row_above_the_first_delivery():
    """No heading row is known yet, so only a row with a 'Quantity' label and numbers right of it counts."""
    book, where = workbook(two_items(), merge=False)
    book.active.delete_rows(where[0]["heading"])
    report = extract(book)
    assert codes(report, "errors") == ["UNREAD_ROW"] and quantities(report) == [5, 6, 7]
    assert messages(report) == ["Row 18 is not read, although it holds 3 quantities: no heading row (Type, Contract No, "
                                "Ex-Factory Date, Size) is above it. Its 60 units are not used. Was the heading row deleted?"]


# --- a heading row or Size row without its Quantity row ---------------------------------------------

def test_a_deleted_quantity_row():
    book, where = workbook(two_items(), merge=False)
    book.active.delete_rows(where[1]["data"])
    report = extract(book)
    assert codes(report, "errors") == ["MISSING_QUANTITY_ROW"] and quantities(report) == [10, 20, 30]
    assert messages(report) == [f"Row {where[1]['heading']}: no Quantity row below this heading row takes its 3 sizes (26 S, "
                                "28 S, 30 S), so its delivery is not read. Was the Quantity row deleted?"]
    assert report["errors"][0]["cell"] == f"K{where[1]['heading']}"


def test_a_deleted_second_quantity_row():
    book, _ = workbook([Item(355889, "PULL ON BROWN BG", [Delivery(list(range(1, 16)))])], merge=False)
    book.active.delete_rows(23)
    report = extract(book)
    assert codes(report, "errors") == ["MISSING_QUANTITY_ROW"] and len(report["orders"]) == 10
    assert messages(report)[0] == ("Row 22: no Quantity row below this Size row takes its 5 sizes (36 R, 30 L, 32 L … 36 L), "
                                   "so they are not read. Was the Quantity row deleted?")
    assert [f["code"] for f in report["validation"]["failures"]] == ["DELIVERY_TOTAL"]


# --- a delivery without a heading row of its own ---------------------------------------------------

def test_a_deleted_heading_row_of_a_later_delivery():
    """Its Item / Option row is left: the codes have no sizes, and the delivery would take the sizes of the one above."""
    items = [Item(355889, "PULL ON BROWN BG", [Delivery([1, 2, 3]), Delivery([4, 5, 6], "KG2", sizes=["S", "M", "L"])])]
    book, where = workbook(items, merge=False)
    book.active.delete_rows(where[1]["heading"])
    report = extract(book)
    assert codes(report, "errors") == ["MISSING_HEADING"]
    assert messages(report) == ["Row 26 (contract KG2, delivery 1): this delivery has no heading row of its own, and the "
                                "Item / Option codes of row 25 above it (355-889-101, 355-889-129 … 355-889-138) have no "
                                "heading row or Size row below them. Its quantities are read against the sizes of row 18 (26 "
                                "S, 28 S, 30 S), which may not be its sizes. Was its heading row deleted?"]


def test_a_delivery_that_would_take_the_sizes_of_a_size_row():
    """The sizes of the delivery above end with a Size row (sizes 11 to 15): a new delivery is never read against them."""
    items = [Item(355889, "PULL ON BROWN BG", [Delivery(list(range(1, 16))),
                                               Delivery([4, 5, 6], "KG2", sizes=["S", "M", "L"], options=None)])]
    book, where = workbook(items, merge=False)
    book.active.delete_rows(where[1]["heading"])
    report = extract(book)
    assert codes(report, "errors") == ["MISSING_HEADING"]
    assert messages(report)[0].startswith("Row 29 (contract KG2, delivery 1): this delivery has no heading row of its own, "
                                          "and the sizes above it are those of the Size row of the delivery above.")


def test_item_option_codes_without_sizes():
    """A delivery's heading row and Quantity row deleted: only its Item / Option row is left."""
    items = [Item(355889, "PULL ON BROWN BG", [Delivery([1, 2, 3]), Delivery([4, 5, 6], "KG2")]),
             Item(355909, "PULL ON KHAKI BG", [Delivery([7], "KG3")])]
    book, where = workbook(items, merge=False)
    book.active.delete_rows(where[1]["heading"], 2)
    report = extract(book)
    assert codes(report, "errors") == ["MISSING_HEADING"] and quantities(report) == [1, 2, 3, 7]
    assert messages(report) == [f"Row {where[1]['options']}: the Item / Option codes (355-889-101, 355-889-129 … "
                                "355-889-138) have no heading row or Size row below them, so they are not used. Was a row "
                                "deleted?"]


def test_a_page_break_inside_a_delivery():
    """The notes of a new page between the first Quantity row and the sizes after the 10th: no error, the same lines."""
    items = [Item(355889, "PULL ON BROWN BG", [Delivery(list(range(1, 16)))])]
    plain = extract_orders(report_file(items, merge=False), name="x.xlsx")
    book, _ = workbook(items, merge=False)
    book.active.insert_rows(21, 3)
    book.active["C22"] = "IMPORTANT POINTS TO NOTE REGARDING THIS ORDER:"
    report = extract(book)
    assert (report["status"], report["errors"], report["warnings"]) == ("PASS", [], [])
    assert report["orders"] == plain["orders"] and len(report["orders"]) == 15


def test_a_quantity_row_with_a_contract_no_under_the_same_heading_row_is_still_a_delivery():
    """Two deliveries under one heading row, as the rules allow (see test_edge_cases): no error."""
    book, where = workbook([Item(355889, "PULL ON BROWN BG", [Delivery([10, 20])])])
    row = where[0]["quantity_rows"][-1] + 1
    for column, value in zip("CFGHIJKL", ["Retail", "KG9", 2, "2026-02-20", 7, "Quantity", 3, 4]):
        book.active[f"{column}{row}"] = value
    report = extract(book)
    assert (report["status"], report["errors"], len(report["orders"])) == ("PASS", [], 4)


# --- an item without a delivery --------------------------------------------------------------------

def test_an_item_number_without_a_delivery():
    report = extract_orders(report_file([Item(355889, "PULL ON BROWN BG", []), Item(355909, "PULL ON KHAKI BG",
                                                                                     [Delivery([7], "KG3")])]))
    assert codes(report, "errors") == ["MISSING_DELIVERY"] and quantities(report) == [7]
    assert messages(report) == ["Item 355889 (row 10) has no delivery: no Quantity row below it is read, so it has no order "
                                "lines. Were its rows deleted?"]
    assert (report["errors"][0]["row"], report["errors"][0]["cell"]) == (10, "D10")


def test_an_item_whose_rows_are_not_read_is_said_once():
    """The UNREAD_ROW error is enough: no MISSING_DELIVERY (nor MISSING_HEADING for its Item / Option row) as well."""
    book, where = workbook(two_items(), merge=False)
    book.active.delete_rows(where[0]["heading"])
    assert codes(extract(book), "errors") == ["UNREAD_ROW"]


def test_the_sample_layout_has_none_of_these_errors(sample):
    report = extract_orders(sample)
    assert (report["status"], report["errors"], codes(report)) == ("PASS", [], ["QUANTITY_ROUNDED"])


# --- rows below a delivery that are no Quantity row ------------------------------------------------

ONE = [Item(355889, "PULL ON BROWN BG", [Delivery([10, 20, 30])])]      # rows 17-19, the Fabric Contract No row 21


@pytest.mark.parametrize("cells, warned", [
    ({"T23": 1}, True),                                             # a page number
    ({"S23": "Page", "T23": 2}, True),
    ({"I23": "Page 1 of 4"}, False),                                # text in the column of the Total
    ({"H23": datetime(2026, 12, 22)}, False),                       # a print date in the column of the Ex-Factory Date
    ({"F23": "Confidential"}, False),                               # text in the column of the Contract No
    ({"C23": "Grand Total", "I23": 60}, False),                     # a grand total
    ({"J23": "Total", "K23": 10, "L23": 20, "M23": 30}, True),      # the sizes added up
    ({"C20": "Item Total", "I20": 60}, False),                      # between the Quantity row and the Fabric Contract No
    ({"F23": "________", "H23": "Date:"}, False),                   # a signature line
    ({"F21": "FC-12345"}, False), ({"G21": "FC-12345"}, False),     # a Fabric Contract No under Contract No / Delivery
    # round 3: a totals row with the sizes added up AND the Total, a footer with a print date and a page number, a
    # signature with a date and a number: one sign of a delivery only (UNREAD_ROW gave CHECK FAILED)
    ({"C23": "Grand Total", "I23": 60, "K23": 10, "L23": 20, "M23": 30}, True),
    ({"J23": "Total", "I23": 60, "K23": 10, "L23": 20, "M23": 30}, True),
    ({"J23": "Delivery Total", "I23": "60", "K23": 10, "L23": 20}, True),
    ({"H23": datetime(2026, 12, 22), "T23": 2}, True),
    ({"C23": "Signed", "H23": datetime(2026, 12, 22), "K23": 2}, True),
])
def test_rows_below_a_delivery_that_are_no_quantity_row(cells, warned):
    """Its sizes are taken: such a row is no lost Quantity row (UNREAD_ROW gave CHECK FAILED with every line right).
    Numbers right of the label column give a warning (STRAY_NUMBERS); text and dates do not matter."""
    plain = extract_orders(report_file(ONE), name="x.xlsx")
    book, _ = workbook(ONE)
    for ref, value in cells.items():
        book.active[ref] = value
    report = extract(book)
    assert (report["status"], report["errors"], report["orders"]) == ("PASS", [], plain["orders"])
    assert codes(report) == (["STRAY_NUMBERS"] if warned else [])


def test_stray_numbers():
    book, _ = workbook(ONE)
    for ref, value in {"J23": "Total", "K23": 10, "L23": 20, "M23": 30}.items():
        book.active[ref] = value
    found = extract(book)["warnings"][0]
    assert found["message"] == ("Row 23 is not read: it holds 3 numbers right of the label column J (K23: 10, L23: 20, "
                                "M23: 30), but its cell J23 is 'Total', not 'Quantity', and no Size row above it waits "
                                "for quantities. Check that they are not quantities.")
    assert (found["code"], found["row"], found["cell"]) == ("STRAY_NUMBERS", 23, "K23")


@pytest.mark.parametrize("cells, lost", [
    ({"C": "Retail", "F": "KG9", "H": "2026-02-20", "I": 7}, True),     # a delivery's Type, Contract No, date and Total
    ({"H": "2026-02-20", "I": 7}, True),                                 # two signs of a delivery are enough
    ({"C": "Retail", "F": "KG9", "I": 7}, True),
    ({"C": "Retail", "F": "KG9", "H": "2026-02-20"}, True),
    ({"I": 7}, False),                                                   # one is not: a totals row ...
    ({"H": "2026-02-20"}, False),                                        # ... a footer with a print date
])
def test_a_lost_quantity_label_needs_two_signs_of_a_delivery(cells, lost):
    """Round 3: where no Quantity row is due, a row with quantities is a delivery whose label is lost (UNREAD_ROW) when
    it holds two of a Total, an Ex-Factory Date and a Type with a Contract No; with one, its numbers are a warning."""
    book, where = workbook([Item(355889, "PULL ON BROWN BG", [Delivery([10, 20])])], merge=False)
    row = where[0]["quantity_rows"][-1] + 1
    for column, value in {**cells, "K": 3, "L": 4}.items():
        book.active[f"{column}{row}"] = value
    report = extract(book)
    assert quantities(report) == [10, 20]
    if lost:
        assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["UNREAD_ROW"]
    else:
        assert report["status"] == "PASS" and codes(report, "errors") == [] and codes(report) == ["STRAY_NUMBERS"]


def test_a_lost_quantity_label_of_a_delivery_under_the_heading_row_of_another():
    """No Quantity row is due there, but the row holds quantities and a Total (or an Ex-Factory Date): a delivery."""
    book, where = workbook([Item(355889, "PULL ON BROWN BG", [Delivery([10, 20])])], merge=False)
    row = where[0]["quantity_rows"][-1] + 1
    for column, value in zip("CFGHIKL", ["Retail", "KG9", 2, "2026-02-20", 7, 3, 4]):      # J (Quantity) left blank
        book.active[f"{column}{row}"] = value
    report = extract(book)
    assert codes(report, "errors") == ["UNREAD_ROW"] and quantities(report) == [10, 20]
    assert messages(report) == [f"Row {row} is not read, although it holds Contract No KG9, Delivery 2, Ex-Factory Date "
                                f"2026-02-20, Total 7 and 2 quantities: its cell J{row} (the column of 'Quantity') is "
                                "blank, not 'Quantity'. Its 7 units are not used."]


# --- a delivery that would take the sizes of another delivery ---------------------------------------

def test_a_deleted_heading_row_of_a_delivery_without_item_option_rows():
    """No Item / Option codes give it away, and the sizes above it are those of a heading row: but a Fabric Contract No
    row lies between the two deliveries, so they do not share that heading row (PASS with sizes moved, before)."""
    items = [Item(355889, "PULL ON BROWN BG", [Delivery([1, 2, 3], options=None),
                                               Delivery([4, 5, 6], "KG2", sizes=["S", "M", "L"], options=None)])]
    book, where = workbook(items, merge=False)
    book.active.delete_rows(where[1]["heading"])
    report = extract(book)
    assert codes(report, "errors") == ["MISSING_HEADING"]
    assert messages(report) == ["Row 24 (contract KG2, delivery 1): this delivery has no heading row of its own, and the "
                                "sizes above it are those of the delivery of row 18 (its heading row 17), and rows that "
                                "are not blank lie between that delivery and this one. Its quantities are read against the "
                                "sizes of row 17 (26 S, 28 S, 30 S), which may not be its sizes. Was its heading row "
                                "deleted?"]


def test_two_deliveries_under_one_heading_row_with_a_blank_row_between():
    book, where = workbook([Item(355889, "PULL ON BROWN BG", [Delivery([10, 20])])], merge=False)
    row = where[0]["quantity_rows"][-1] + 2                         # (where the Fabric Contract No row was)
    book.active[f"D{row}"] = None
    for column, value in zip("CFGHIJKL", ["Retail", "KG9", 2, "2026-02-20", 7, "Quantity", 3, 4]):
        book.active[f"{column}{row}"] = value
    report = extract(book)
    assert (report["status"], report["errors"], quantities(report)) == ("PASS", [], [10, 20, 3, 4])


# --- a sheet that cannot be read --------------------------------------------------------------------

def replaced(data: bytes, part: str, change) -> bytes:
    """The workbook with the ZIP part ``part`` changed by ``change(xml)``."""
    buffer = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as old, zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as new:
        for info in old.infolist():
            content = old.read(info)
            new.writestr(info.filename, change(content) if info.filename == part else content)
    return buffer.getvalue()


def test_another_sheet_that_cannot_be_read_is_passed_over():
    """Sheet1 (the merchandiser's sheet, never read) refers to a shared string that is not there: calamine cannot read
    it. is_order_file passed it over already; extract_orders gave an InputFileError."""
    def bad_string(xml: bytes) -> bytes:                            # the first text cell: shared string 999
        damaged, done = re.subn(rb'<c r="([A-Z]+[0-9]+)" t="inlineStr"><is><t>[^<]*</t></is>', rb'<c r="\1" t="s"><v>999</v>',
                                xml, count=1)
        assert done == 1
        return damaged

    damaged = replaced(report_file(ONE, more={"Sheet1": [["summary"]]}), "xl/worksheets/sheet2.xml", bad_string)
    assert is_order_file(damaged)
    report = extract_orders(damaged, name="x.xlsx")
    assert (report["status"], report["errors"], len(report["orders"])) == ("PASS", [], 3)
    only = replaced(report_file(ONE), "xl/worksheets/sheet1.xml", bad_string)
    with pytest.raises(InputFileError, match=r"^No sheet of 'x.xlsx' is a Next Contract Confirmation Report that can be "
                                             r"read\. Sheet 'D05273 NSL Bangladesh' cannot be read: Cell string index "):
        extract_orders(only, name="x.xlsx")


# --- a delivery without its Delivery number -----------------------------------------------------------

def test_a_delivery_without_its_number_when_other_deliveries_of_its_contract_have_one():
    """Two deliveries of a contract on the same day are told apart by their Delivery number only: a cleared cell (or
    heading) left one of them null with no word. (A contract with one delivery may well have none.)"""
    items = [Item(355889, "PULL ON BROWN BG", [Delivery([1, 2], "KG1"), Delivery([3, 4], "KG1", number=None),
                                               Delivery([5], "KG2", number=None)])]
    report = extract_orders(report_file(items), name="x.xlsx")
    assert report["status"] == "PASS" and codes(report) == ["MISSING_DELIVERY_NO"]
    assert [o["delivery_no"] for o in report["orders"]] == ["1", "1", None, None, None]
    found = report["warnings"][0]
    assert found["message"] == ("Row 27: the delivery has no Delivery number, although other deliveries of its contract "
                                "have one (contract KG1: row 19), so its lines have no delivery number. Check it.")
    assert (found["row"], found["cell"]) == (27, "G27")
