"""Small workbooks built in memory: merged and repeated cells, odd size breakdowns, missing values, totals."""

import io
from datetime import date

import openpyxl
import pytest

from helpers import DAY, OTHER_DAY, SUB, TOP, codes, colour, lines, order_file, to_bytes
from kiabi_so import InputFileError, extract_orders, is_order_file
from kiabi_so import builder
from kiabi_so.builder import parse_sizes, size_order

TWO = [("005", DAY, [colour("GREY", "34:1; 36:2"), colour("BLUE", "34:3")]), ("006", OTHER_DAY, [colour("GREY", "34:4")])]
TWO_LINES = [("005", "GREY", "34", "2027-02-02", 1), ("005", "GREY", "36", "2027-02-02", 2),
             ("005", "BLUE", "34", "2027-02-02", 3), ("006", "GREY", "34", "2027-03-04", 4)]


def read(shipments, **kwargs):
    return extract_orders(order_file(shipments, **kwargs), name="x.xlsx", style="ST1")


def load(shipments, **kwargs) -> openpyxl.Workbook:
    """The order file opened again, to change it as a user does in Excel; then extract(book)."""
    return openpyxl.load_workbook(io.BytesIO(order_file(shipments, **kwargs)))


def extract(book: openpyxl.Workbook):
    return extract_orders(to_bytes(book), name="x.xlsx", style="ST1")


# --- shipments and their date -------------------------------------------------------------------

@pytest.mark.parametrize("kwargs", [{}, {"merge": False}, {"repeat": True}, {"blank_row": True}, {"report": None}])
def test_the_date_goes_with_every_colour_of_its_shipment(kwargs):
    report = read(TWO, **kwargs)
    assert (report["status"], lines(report), report["warnings"]) == ("PASS", TWO_LINES, [])


def test_a_shipment_without_a_date_does_not_take_the_one_above():
    report = read([TWO[0], ("006", None, [colour("GREY", "34:4"), colour("BLUE", "34:5")])])
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["MISSING_DELIVERY_DATE"]
    assert report["errors"][0]["message"].startswith("Rows 6-7: ")
    assert [line[3] for line in lines(report)[3:]] == [None, None] and report["totals"]["undated_quantity"] == 9


@pytest.mark.parametrize("texts, days, found", [
    (["02-Feb-2027", "3/2/2027", "15/2/2027"], ["2027-02-02", "2027-02-03", "2027-02-15"], []),    # day first
    (["3/2/2027", "3/4/2027"], ["2027-02-03", "2027-04-03"], []),                                  # nothing tells: day first
    (["3/2/2027", "2/15/2027"], ["2027-03-02", "2027-02-15"], ["DATE_READ_MONTH_FIRST"]),          # one order for the file
])
def test_dates_as_text(texts, days, found):
    report = read([(str(n), day, [colour("GREY", "34:1")]) for n, day in enumerate(texts)])
    assert ([line[3] for line in lines(report)], report["status"], codes(report)) == (days, "PASS", found)


def test_dates_that_cannot_be_read():
    report = read([("4", "soon", [colour("GREY", "34:1")])])
    assert codes(report, "errors") == ["INVALID_DATE"] and "'soon' of shipment 4" in report["errors"][0]["message"]
    report = read([(str(n), day, [colour("GREY", "34:1")]) for n, day in enumerate(["15/2/2027", "2/15/2027", "3/4/2027"])])
    assert codes(report, "errors") == ["DATE_ORDER"] and "of row 6 can be read in two ways" in report["errors"][0]["message"]


def test_a_colour_with_its_own_date_keeps_its_shipment():
    book = load(TWO)
    book.active.unmerge_cells("D4:D5")
    book.active["D5"] = date(2027, 5, 5)
    report = extract(book)
    assert (report["status"], report["warnings"]) == ("PASS", [])
    assert lines(report)[2] == ("005", "BLUE", "34", "2027-05-05", 3) and lines(report)[3:] == TWO_LINES[3:]


def test_a_row_below_two_dates_of_its_shipment():
    book = load([("005", DAY, [colour("GREY", "34:1"), colour("BLUE", "34:2"), colour("RED", "34:3")])])
    book.active.unmerge_cells("D4:D6")
    book.active["D5"] = date(2027, 5, 5)
    report = extract(book)
    assert codes(report, "errors") == ["MISSING_DELIVERY_DATE"] and "Row 6: no FCR" in report["errors"][0]["message"]
    assert [line[3] for line in lines(report)] == ["2027-02-02", "2027-05-05", None]


# --- files changed in Excel before the upload -----------------------------------------------------

def test_the_first_row_of_a_shipment_deleted_leaves_an_empty_merged_block():
    """Excel keeps the merged cells of the rows left, but empties them (as real Excel does; tried there)."""
    book = load([TWO[1], TWO[0]])                                    # 006 in row 4, 005 in the rows 5 and 6
    for cell in ("A5", "B5", "C5", "D5", "J5", "K5"):
        book.active[cell] = None
    report = extract(book)
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["MISSING_DELIVERY_DATE"]
    assert lines(report)[1:] == [(None, "GREY", "34", None, 1), (None, "GREY", "36", None, 2), (None, "BLUE", "34", None, 3)]


@pytest.mark.parametrize("order", [["005 GREY", "006 GREY", "005 BLUE"], ["006 GREY", "005 BLUE"]])
def test_unmerged_and_sorted_or_a_first_row_deleted(order):
    """The rows that lost their shipment get the one above: its own total tells (4 units, not 7)."""
    book = load(TWO, merge=False)
    ws = book.active
    rows = {f"{n} {c}": [cell.value for cell in ws[r]] for r, n, c in ((4, "005", "GREY"), (5, "005", "BLUE"), (6, "006", "GREY"))}
    ws.delete_rows(4, 3)
    for name in order:
        ws.append(rows[name])
    report = extract(book)
    failure, = report["validation"]["failures"]
    assert report["status"] == "CHECK FAILED" and failure["code"] == "SHIPMENT_TOTAL"
    assert "of 1 shipment add up to more than 'Supplier Confirmed Total Qty': shipment 006 (rows " in failure["message"]
    assert "): 7 units, not 4. " in failure["message"]


@pytest.mark.parametrize("merge", [True, False])
def test_rows_that_are_in_the_file_twice(merge):
    """Pasted again further down: each place fits its total, but the shipment does not."""
    report = read([TWO[0], TWO[1], TWO[0]], merge=merge, report=10)
    failure, = report["validation"]["failures"]
    assert (report["status"], failure["code"]) == ("CHECK FAILED", "SHIPMENT_TOTAL")
    assert "shipment 005 (rows 4-5, 7-8): 12 units, not 6." in failure["message"]
    assert codes(report, "errors") == ["ROW_TWICE"]
    assert report["errors"][0]["message"].endswith("more than once: rows 4, 7 (shipment 005, GREY); rows 5, 8 (shipment 005, "
                                                   "BLUE).")
    asked = [w["message"] for w in report["warnings"] if w["code"] == "REPORT_TOTAL_DIFFERS"]
    assert asked == ["The total row 3 says 10 units, but the rows add up to 16. Are rows in the file twice?"]


def test_a_row_twice_is_seen_when_the_total_still_fits():
    book = load([("005", DAY, [colour("GREY", "34:1"), colour("BLUE", "34:2"), colour("GREY", "34:1")])])
    book.active["J4"] = 50                                            # (other rows of the shipment were deleted)
    report = extract(book)
    assert (report["status"], codes(report, "errors"), report["validation"]["failures"]) == ("CHECK FAILED", ["ROW_TWICE"], [])


def test_rows_deleted_in_a_file_whose_cells_are_not_merged():
    """Nothing but its place says whose row it is, and the shipment above is not whole: it may be the rest of another one."""
    shipments = [("005", DAY, [colour("GREY", "34:1"), colour("BLUE", "34:2"), colour("RED", "34:9")]),
                 ("006", OTHER_DAY, [colour("GREY", "34:4"), colour("BLUE", "34:5")])]
    book = load(shipments, merge=False)
    book.active.delete_rows(6, 2)                                     # RED of 005 and GREY of 006: BLUE of 006 is under 005
    report = extract(book)
    failure, = report["validation"]["failures"]
    assert (report["status"], failure["code"]) == ("CHECK FAILED", "SHIPMENT_TOTAL")
    assert "add up to less than 'Supplier Confirmed Total Qty': shipment 005 (rows 4-6): 8 units, not 12." in failure["message"]
    book = load(shipments, repeat=True)                               # every row has its number and date: nothing to guess
    book.active.delete_rows(6, 2)
    report = extract(book)
    assert (report["status"], codes(report)) == ("PASS", ["REPORT_TOTAL_DIFFERS"]) and lines(report)[2][0] == "006"


def test_a_shipment_whose_rows_are_in_several_places():
    """Filled down and sorted by colour: every row has its number and date. Each shipment is checked as a whole."""
    book = load([("005", DAY, [colour("GREY", "34:1")]), ("006", OTHER_DAY, [colour("GREY", "34:4")]),
                 ("005", DAY, [colour("BLUE", "34:3")])])
    book.active["J4"] = book.active["J6"] = 4                         # the total of the whole shipment 005 on both rows
    report = extract(book)
    assert (report["status"], report["warnings"]) == ("PASS", []) and len(report["orders"]) == 3
    book.active["J4"] = None                                          # ... or on one of them
    assert extract(book)["warnings"] == []


def test_one_row_left_of_a_shipment_does_not_join_the_one_above():
    """Rows deleted in both: the row left has no merged block any more, and its units would fit under the total above."""
    book = load([("005", DAY, [colour("GREY", "34:1"), colour("BLUE", "34:2"), colour("RED", "34:9")]),
                 ("006", OTHER_DAY, [colour("GREY", "34:4"), colour("BLUE", "34:5")])])
    ws = book.active
    for area in [a for a in ws.merged_cells.ranges if a.min_row in (4, 7)]:
        ws.unmerge_cells(str(area))
    ws.delete_rows(6, 2)                                              # RED of 005 and GREY of 006
    for column in "ABCDJK":
        ws.merge_cells(f"{column}4:{column}5")
    report = extract(book)
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["MISSING_DELIVERY_DATE"]
    assert "Row 6: the shipment has no" in report["errors"][0]["message"]
    assert lines(report)[2] == (None, "BLUE", "34", None, 5)


def test_colour_rows_deleted():
    book = load([("005", DAY, [*TWO[0][2], colour("RED", "34:9")]), TWO[1]])
    ws = book.active
    for area in [a for a in ws.merged_cells.ranges if a.min_row == 4]:
        ws.unmerge_cells(str(area))
    ws.delete_rows(5, 2)                                             # BLUE and RED: one row of 005 is left
    report = extract(book)
    assert (report["status"], codes(report)) == ("PASS", ["REPORT_TOTAL_DIFFERS"])
    assert lines(report) == [TWO_LINES[0], TWO_LINES[1], TWO_LINES[3]]


@pytest.mark.parametrize("extra", [
    {7: {"G": 10}}, {7: {"G": 10, "H": 10}}, {7: {"A": "Total", "G": 10}}, {7: {"A": "Grand Total", "G": 10}},
    {7: {"F": "Total", "G": 10}}, {8: {"E": "TOTAL:", "G": 10}}, {7: {"F": "Total", "H": 2331}}, {7: {"H": 2331}}])
def test_a_total_row_added_below(extra):
    book = load(TWO)
    for row, cells in extra.items():
        for column, value in cells.items():
            book.active[f"{column}{row}"] = value
    report = extract(book)
    assert (report["status"], lines(report), report["warnings"]) == ("PASS", TWO_LINES, [])


@pytest.mark.parametrize("labels", [("005 Total", "006 Total"), ("Total", "Total"), (None, None)])
def test_subtotal_rows(labels):
    book = load(TWO, merge=False)
    ws = book.active
    ws.insert_rows(6)
    ws["A6"], ws["G6"] = labels[0], 6
    ws["A8"], ws["G8"] = labels[1], 4
    report = extract(book)
    assert (report["status"], lines(report), report["warnings"]) == ("PASS", TWO_LINES, [])


def test_a_colour_named_total_is_not_a_total_row():
    report = read([("005", DAY, [colour("NOIR TOTAL", "34:1"), colour("GREY", "34:2"), colour("BLANC TOTAL", None, 9)])])
    assert lines(report)[0][1] == "NOIR TOTAL" and codes(report, "errors") == ["MISSING_SIZES"]


def test_a_row_of_a_shipment_is_no_total_row():
    """No colour, no sizes and the same units as the row above: inside the shipment's merged cells it is an order row."""
    report = read([("005", DAY, [colour("GREY", "34:3"), colour(None, None, 3)])])
    assert codes(report, "errors") == ["MISSING_VALUE"] and "Row 5: 3 units" in report["errors"][0]["message"]


def test_a_hidden_sheet_is_not_read_before_the_visible_one():
    book = load(TWO)
    old = book.copy_worksheet(book.active)
    old.title, old["A4"], old.sheet_state = "old", "OLD", "hidden"
    book.move_sheet(old, -1)
    report = extract(book)
    assert (lines(report), report["source"]["sheet"], codes(report)) == (TWO_LINES, "Sheet", ["OTHER_SHEETS"])


def test_two_shipments_of_the_same_day_stay_apart():
    report = read([("011", DAY, [colour("GREY", "34:1")]), ("012", DAY, [colour("GREY", "34:2")])])
    assert lines(report) == [("011", "GREY", "34", "2027-02-02", 1), ("012", "GREY", "34", "2027-02-02", 2)]


def test_rows_without_a_shipment_number():
    report = read([(None, DAY, [colour("GREY", "34:1")])])
    assert lines(report) == [(None, "GREY", "34", "2027-02-02", 1)] and codes(report) == ["MISSING_SHIPMENT"]


# --- sizes and quantities -------------------------------------------------------------------------

@pytest.mark.parametrize("cell, sizes", [
    ("34:190; 40:278", [("34", 190), ("40", 278)]), ("34:190;40:278;", [("34", 190), ("40", 278)]),
    (" 10A : 2,099 \n 3/6M:5", [("10A", 2099), ("3/6M", 5)]), ("XS:0", [("XS", 0)]), ("", []),
])
def test_parse_sizes(cell, sizes):
    assert parse_sizes(cell) == sizes


@pytest.mark.parametrize("cell", ["34", "34:", ":190", "34:x", "34:1.5", "34:-1", "34:190, 40:278", "34:1:2", 34.0])
def test_a_wrong_size_breakdown_is_an_error(cell):
    with pytest.raises(ValueError):
        parse_sizes(cell)
    report = read([("005", DAY, [colour("GREY", cell, 468), colour("BLUE", "34:3")])])
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["INVALID_SIZES"]
    assert lines(report) == [("005", "BLUE", "34", "2027-02-02", 3)]
    assert report["validation"]["not_used_quantity"] == 468 and report["validation"]["failures"] == []


def test_size_order():
    for sizes in (["XS", "S", "M", "L", "XL", "XXL"], ["34", "36", "40", "44"], ["3A", "4A", "10A", "14A"],
                  ["3M", "18M", "2A", "3A"], ["S", "38", "TU"]):
        assert sorted(sorted(sizes), key=size_order) == sizes


def test_the_sizes_must_add_up_to_what_the_supplier_confirmed():
    report = read([("005", DAY, [colour("GREY", "34:1; 36:2", 5), colour("BLUE", "34:3")])])
    assert report["status"] == "CHECK FAILED" and report["errors"] == [] and report["warnings"] == []
    failure, = report["validation"]["failures"]
    assert failure["code"] == "ROW_TOTAL" and "of 1 row do not" in failure["message"]
    assert "'Supplier Confirmed Qty': row 4 GREY: sizes 3, confirmed 5." in failure["message"]
    assert lines(report)[0] == ("005", "GREY", "34", "2027-02-02", 1)               # the sizes as the file has them
    assert (report["totals"]["quantity"], report["totals"]["confirmed_quantity"]) == (6, 8)
    assert "3 order lines, 6 units (supplier confirmed: 8), 1 shipment" in report["message"]


def test_nothing_confirmed_is_no_order_whatever_the_sizes_say():
    report = read([("005", DAY, [colour("GREY", "34:1; 36:2", 0), colour("BLUE", "34:3")]),
                   ("006", "TBC", [colour("GREY", "34:40", 0), colour(None, "oops", 0), colour("RED", None, None)])])
    assert (report["status"], lines(report)) == ("PASS", [("005", "BLUE", "34", "2027-02-02", 3)])
    assert codes(report) == ["NOT_CONFIRMED"] and report["totals"]["confirmed_quantity"] == 3
    assert report["warnings"][0]["message"] == ("Rows 4, 6-8: 'Supplier Confirmed Qty' is 0 or empty, so no order lines "
                                                "(their size breakdown, 43 units, is not used).")


def test_a_date_that_no_order_line_uses_does_not_matter():
    """The date on every row: the row with nothing confirmed has none yet, the other one has its own."""
    book = load([("005", DAY, [colour("GREY", "34:1", 0), colour("BLUE", "34:3")])], repeat=True)
    book.active["D4"] = "TBC"
    report = extract(book)
    assert (report["status"], lines(report)) == ("PASS", [("005", "BLUE", "34", "2027-02-02", 3)])
    book.active["D5"] = None                                          # now it is the only date there is
    assert codes(extract(book), "errors") == ["INVALID_DATE"]


def test_the_plan_columns_are_never_read():
    book = load(TWO)
    ws = book.active
    for row in (4, 5, 6):
        ws[f"H{row}"] = "#PLAN"
    ws["K4"] = -5
    assert (extract(book)["status"], lines(extract(book))) == ("PASS", TWO_LINES)
    ws["H2"], ws["K1"], ws["C1"] = None, None, None                                 # the columns are not needed either
    report = extract(book)
    assert (report["status"], lines(report), report["warnings"]) == ("PASS", TWO_LINES, [])
    assert "Supply Plan" not in str(report)


def test_rows_that_wait_for_the_supplier():
    """The file marks them: their sizes go with a change that is not accepted yet. A marked row that fits says nothing."""
    report = read([("005", DAY, [colour("GREY", "34:1", 9, "Y"), colour("BLUE", None, 8, "Y"), colour("RED", "34:3", 0, "Y"),
                                 colour("PINK", "34:4", pending="Y"), colour("TEAL", "34:5", 6, "N")])])
    pending, = [w for w in report["warnings"] if w["code"] == "PENDING_ACCEPT"]
    assert pending["message"].startswith("3 of the 5 rows do not fit 'Supplier Confirmed Qty' and are marked 'Pending For "
                                         "Supplier Accept' in the file (rows 4-6): ")
    assert codes(read([("005", DAY, [colour("PINK", "34:4", pending="Y")])])) == []


def test_confirmed_units_without_sizes_and_sizes_without_a_confirmed_quantity():
    report = read([("005", DAY, [colour("GREY", None, 7), colour("BLUE", None, 2), colour("RED", "34:0; 36:0", 1)])])
    assert codes(report, "errors") == ["MISSING_SIZES"] and report["orders"] == []
    assert report["errors"][0]["message"].startswith("Rows 4-5: 9 units in 'Supplier Confirmed Qty' but no size breakdown")
    assert "row 6 RED: sizes 0, confirmed 1" in report["validation"]["failures"][0]["message"]
    assert read([("005", DAY, [colour("RED", "34:0; 36:0", 1)])])["errors"] == []     # (the check failure says it all)
    report = read([("005", DAY, [colour("GREY", "34:4", None), colour("BLUE", "34:3")])])
    assert codes(report, "errors") == ["MISSING_VALUE"] and lines(report) == [("005", "BLUE", "34", "2027-02-02", 3)]
    assert "GREY has sizes but no 'Supplier Confirmed Qty'" in report["errors"][0]["message"]


def test_a_size_twice_and_a_colour_twice():
    report = read([("005", DAY, [colour("GREY", "34:1; 34:2"), colour("GREY", "34:4")])])
    assert lines(report) == [("005", "GREY", "34", "2027-02-02", 7)] and report["status"] == "PASS"
    assert codes(report) == ["DUPLICATE_SIZE", "DUPLICATE_ROWS"]
    assert report["warnings"][1]["message"].endswith("added up per size: rows 4-5 (shipment 005, GREY).")


def test_units_without_a_colour():
    report = read([("005", DAY, [colour(None, "34:9"), colour(None, None, 6)])])
    assert codes(report, "errors") == ["MISSING_VALUE", "MISSING_VALUE"] and report["orders"] == []
    assert report["validation"]["not_used_quantity"] == 15 and report["validation"]["failures"] == []


@pytest.mark.parametrize("cell, code", [("D6", "INVALID_DATE"), ("I5", "INVALID_SIZES"), ("F5", "INVALID_VALUE"),
                                        ("A6", "INVALID_VALUE"), ("G5", "INVALID_NUMBER")])
def test_an_excel_error_is_not_read_as_a_value(cell, code):
    report = read(TWO, errors={cell: "#N/A"})
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == [code]
    assert "#N/A" in report["errors"][0]["message"] and report["errors"][0]["cell"] == cell


def test_units_that_the_reader_would_lose_do_not_go_unseen(monkeypatch):
    """The lines are compared with the whole column, added up on its own (here the lines lose what is added to them)."""
    class Lossy(builder.Line):
        quantity = property(lambda self: 0, lambda self, value: None)
    monkeypatch.setattr(builder, "Line", Lossy)
    report = read(TWO)
    assert [f["code"] for f in report["validation"]["failures"]] == ["FILE_TOTAL"] and report["status"] == "CHECK FAILED"
    assert "column 'Supplier Confirmed Qty' adds up to 10." in report["validation"]["failures"][0]["message"]


def test_without_the_confirmed_columns():
    book = load(TWO)
    book.active["J1"] = "Else"
    report = extract(book)
    assert (report["status"], lines(report), codes(report)) == ("PASS", TWO_LINES, ["NOT_CHECKED"])
    assert "no column 'Supplier Confirmed Total Qty'" in report["warnings"][0]["message"]
    no_figures = read(TWO, totals=False)                              # the column is there, but it is empty
    assert (no_figures["status"], lines(no_figures), codes(no_figures)) == ("PASS", TWO_LINES, ["NOT_CHECKED"])
    assert no_figures["warnings"][0]["message"].startswith("Rows 4-6: no 'Supplier Confirmed Total Qty', so it could not")
    book.active["G2"] = "Something"
    with pytest.raises(InputFileError, match="it lacks Supplier Confirmed Qty"):
        extract(book)


# --- the total row, hidden rows ------------------------------------------------------------------

def test_rows_removed_by_hand():
    report = read(TWO, report=99)
    assert (report["status"], codes(report)) == ("PASS", ["REPORT_TOTAL_DIFFERS"])
    assert "The total row 3 says 99 units, but the rows add up to 10." in report["warnings"][0]["message"]


def test_a_heading_that_is_there_twice():
    book = load(TWO)
    book.active["M2"] = "Supplier Confirmed Qty"
    report = extract(book)
    assert (report["status"], lines(report), codes(report)) == ("PASS", TWO_LINES, ["HEADING_TWICE"])
    assert report["warnings"][0]["message"] == ("'Supplier Confirmed Qty' is the heading of columns G and M; column G is "
                                                "read.")


def test_hidden_rows_are_read():
    report = read(TWO, hidden=[5, 6])
    assert (codes(report), report["source"]["hidden_rows"], lines(report)) == (["HIDDEN_ROWS"], 2, TWO_LINES)


# --- the sheet ------------------------------------------------------------------------------------

def test_a_second_order_sheet_is_not_read_in_silence():
    report = read(TWO, more={"Notes": [["hello"]], "Other style": [TOP, SUB]})
    assert codes(report) == ["OTHER_SHEETS"] and "'Other style'" in report["warnings"][0]["message"]


def test_not_a_kiabi_file():
    data = order_file([], report=None)
    assert codes(extract_orders(data, style="ST1"), "errors") == ["NO_ORDER_LINES"] and is_order_file(data)
    book = openpyxl.Workbook()
    book.active.append(["Shipment", "Colorway", "Qty"])
    data = to_bytes(book)
    assert not is_order_file(data) and not is_order_file(b"not a workbook")
    for style in ("ST1", None):                                      # (said before a style is asked for)
        with pytest.raises(InputFileError, match=r"it lacks Purchase Plan Size Breakdown Qty, FCR Negotiated Date \(\*\), Sup"):
            extract_orders(data, name="order.xlsx", style=style)
    with pytest.raises(InputFileError, match="as an Excel workbook"):
        extract_orders(b"not a workbook", style="ST1")
