"""Small synthetic workbooks: the user's rules, the sheet and its columns, quantities, dates, repeated rows."""

import io
import re
from datetime import date, datetime

import openpyxl
import pytest

from academy_so import InputFileError, excel, extract_orders
from academy_so.builder import is_total_label, row_list, size_rank
from academy_so.excel import column_letter, column_number, parse_date, parse_quantity
from helpers import DAY, HEADER, SHEET, change_part, codes, order, pack, single, units, without, workbook

SHEET_XML = "xl/worksheets/sheet1.xml"                     # the part of the first sheet in the .xlsx


def run(rows, **kwargs):
    return extract_orders(order(rows, **kwargs), name="t.xlsx")


# --- the rules: which columns, what is added up -------------------------------------------------------------------

def test_pack_and_non_pack_rows_are_added():
    report = run([pack("SMALL", 1, 160), pack("MEDIUM", 2, 160), single("SMALL", 96), single("MEDIUM", 144)])
    assert report["status"] == "PASS" and codes(report) == []
    assert report["orders"] == [
        {"po": "13356579", "style": "190512", "colour": "WINE PLAID", "size": "SMALL", "delivery_date": "2027-06-09",
         "quantity": 256},
        {"po": "13356579", "style": "190512", "colour": "WINE PLAID", "size": "MEDIUM", "delivery_date": "2027-06-09",
         "quantity": 464}]
    assert report["message"] == ("2 order lines, 720 units (240 non-pack + 480 in packs): 1 style, 1 PO; delivery date "
                                 "2027-06-09. No errors (0 warning(s)).")
    assert (report["source"]["pack_rows"], report["source"]["pack_quantity"]) == (2, 480)


def test_rows_with_the_same_quantity_are_not_duplicates():
    report = run([pack("SMALL", 1, 96), single("SMALL", 96), pack("SMALL", 1, 96, number="P002")])
    assert units(report) == [("SMALL", 288)] and codes(report) == []


def test_the_style_is_the_component_and_never_the_pack():
    report = run([pack("SMALL", 1, 10, number="P001"), pack("SMALL", 1, 10, number="P002")])
    assert [line["style"] for line in report["orders"]] == ["190512"] and units(report) == [("SMALL", 20)]


def test_uop_qty_is_never_the_quantity():
    rows, header = without([pack("MEDIUM", 2, 160)], "Total Item Eaches")
    with pytest.raises(InputFileError, match=re.escape("lacks the column(s) Total Item Eaches")):
        run(rows, header=header)


def test_vpn_is_never_the_style():
    rows, header = without([single()], "VPN (Component)")
    with pytest.raises(InputFileError, match=re.escape("it lacks the column(s) VPN (Component). Is this the Academy")):
        run(rows, header=header)


@pytest.mark.parametrize("other", [{"po": 13356580}, {"style": "191178"}, {"colour": "BLACK"}, {"day": date(2027, 7, 7)}])
def test_each_part_of_the_group_makes_a_line_of_its_own(other):
    report = run([single("SMALL", 10), single("SMALL", 5, **other), single("SMALL", 3, **other, item="x")])
    assert units(report) == [("SMALL", 10), ("SMALL", 8)] and report["status"] == "PASS"


def test_the_sizes_come_in_size_order_and_the_blocks_in_file_order():
    rows = [pack(size, 1, 4, po=2) for size in ("XLARGE", "SMALL")] + [single("XSMALL", 9, po=1), single("XSMALL", 8, po=2)]
    report = run(rows)
    assert [(line["po"], line["size"], line["quantity"]) for line in report["orders"]] == [
        ("2", "XSMALL", 8), ("2", "SMALL", 4), ("2", "XLARGE", 4), ("1", "XSMALL", 9)]


def test_size_rank():
    order_of = ["XXSMALL", "XSMALL", "SMALL", "MEDIUM", "LARGE", "XLARGE", "XXLARGE", "3XLARGE"]
    assert sorted(reversed(order_of), key=size_rank) == order_of
    assert sorted(["2XL", "M", "XS", "L"], key=size_rank) == ["XS", "M", "L", "2XL"]
    assert {size_rank(size) for size in ("32X30", "8", "ONE SIZE", "SMALL/MEDIUM", "XMEDIUM", "")} == {1000}
    assert units(run([single("34"), single("32"), single("LARGE")])) == [("LARGE", 24), ("34", 24), ("32", 24)]


def test_numbers_and_spaces_in_the_texts():
    report = run([single(style=190512.0, po=" 13356579 ", colour=" WINE   PLAID\n", size=" SMALL ", item="a"),
                  single(style="190512", item="b")])
    assert units(report) == [("SMALL", 48)]
    assert report["orders"][0]["style"] == "190512" and report["orders"][0]["colour"] == "WINE PLAID"


# --- the sheet and its header -------------------------------------------------------------------------------------

def test_the_pivot_and_every_other_sheet_are_ignored():
    data = workbook({"Pivot": [HEADER, single(quantity=999)], "Old": [HEADER, single(quantity=5)],
                     SHEET: [HEADER, single(quantity=24)]})
    report = extract_orders(data)
    assert report["totals"]["quantity"] == 24 and report["source"]["sheet"] == SHEET


def test_a_renamed_sheet_is_found_by_its_columns_but_never_the_pivot():
    report = extract_orders(workbook({"Pivot": [HEADER, single(quantity=999)], "F27": [HEADER, single(quantity=24)]}))
    assert report["totals"]["quantity"] == 24 and report["source"]["sheet"] == "F27"
    with pytest.raises(InputFileError) as info:
        extract_orders(workbook({"Pivot": [HEADER, single()], "Notes": [["PURCHASE ORDER", "DIFF 2"]]}), name="t.xlsx")
    message = str(info.value)
    assert message.startswith("'t.xlsx' has no sheet 'Complex Pack Item Details', and no other sheet has a header row")
    assert "Sheets: 'Pivot', 'Notes'. The closest is sheet 'Notes': it lacks the column(s) VPN (Component), " in message


def test_an_order_in_several_sheets_is_refused_and_not_guessed():
    """One sheet per style, or an old and a revised copy, and none has the right name: units would be missing."""
    sheets = {"190512": [HEADER, single(quantity=24)], "Pivot": [HEADER, single()], "191178": [HEADER, single(quantity=9)]}
    with pytest.raises(InputFileError) as info:
        extract_orders(workbook(sheets), name="t.xlsx")
    assert str(info.value) == (
        "'t.xlsx' has no sheet 'Complex Pack Item Details', and 2 other sheets have the order columns: '190512', "
        "'191178'. Put the whole order in one sheet, name it 'Complex Pack Item Details' and use the file again.")
    assert extract_orders(workbook({**sheets, SHEET: [HEADER, single(quantity=7)]}))["totals"]["quantity"] == 7


def hide(data, sheet):
    book = openpyxl.load_workbook(io.BytesIO(data))
    book[sheet].sheet_state = "hidden"
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


def test_a_hidden_copy_is_named_as_hidden():
    data = hide(workbook({"Old": [HEADER, single()], "New": [HEADER, single()]}), "Old")
    with pytest.raises(InputFileError, match=re.escape("order columns: 'Old' (hidden), 'New'. Put the whole order")):
        extract_orders(data)


def test_a_sheet_with_another_name_is_said_when_there_are_more():
    """The new quantities have a heading of their own ("Revised Qty"): the hidden old copy is the only sheet that fits."""
    data = workbook({"Old": [HEADER, single(quantity=24)], "Pivot": [], "New": [[*HEADER[:-1], "Revised Qty"], single()]})
    report = extract_orders(hide(data, "Old"))
    assert report["status"] == "PASS" and report["totals"]["quantity"] == 24
    warning, = report["warnings"]
    assert warning["code"] == "OTHER_SHEET" and warning["message"] == (
        "There is no sheet 'Complex Pack Item Details': 'Old' (hidden) was read, the only one with the order columns. Not "
        "read: 'New'.")
    alone = workbook({"F27": [HEADER, single()], "Pivot": []})
    assert codes(extract_orders(alone)) == [] and codes(extract_orders(hide(alone, "F27"))) == ["OTHER_SHEET"]


def test_the_named_sheet_without_the_columns_is_an_error():
    data = workbook({SHEET: [["a", "b"]], "Copy": [HEADER, single()]})
    with pytest.raises(InputFileError, match="Sheet 'Complex Pack Item Details' of 't.xlsx' has no header row"):
        extract_orders(data, name="t.xlsx")
    with pytest.raises(InputFileError, match="has no header row"):
        extract_orders(workbook({SHEET: []}), name="t.xlsx")


def test_headings_in_another_order_case_and_row():
    heads = [heading.lower().replace(" ", "  ") for heading in reversed(HEADER)]
    report = run([list(reversed(single("SMALL", 7)))], header=heads, top=[["Academy"], []],
                 sheet="complex pack item details ")
    assert units(report) == [("SMALL", 7)] and report["source"]["header_row"] == 3


def test_a_heading_twice_is_an_error_when_the_columns_differ():
    """The quantities copied to a second column and revised there: which of the two is right is not guessed."""
    rows = [[*row, row[-1]] for row in (single("SMALL", 10), single("LARGE", 5))] + [[*total_row("Total", "ID", 15), None]]
    report = run(rows, header=[*HEADER, "Total Item Eaches"])
    assert report["status"] == "PASS" and codes(report) == []                  # the same in every row of the order
    rows[1][-1] = 8
    report = run(rows, header=[*HEADER, "Total Item Eaches"])
    assert report["status"] == "CHECK FAILED" and units(report) == [("SMALL", 10), ("LARGE", 5)]
    error, = report["errors"]
    assert (error["code"], error["cell"]) == ("HEADING_TWICE", "Q1")
    assert error["message"] == (
        "'Total Item Eaches' is the heading of columns Q and R, and they are not the same (row 3: 5 and 8). Column Q is "
        "read. Delete the column that is not to be used, or give it another heading.")


def test_a_column_pasted_as_values_says_the_same():
    """9 June 2027 is 46547 then, and a quantity may be a text."""
    rows = [[*row, 46547, str(row[-1])] for row in (single("SMALL", 1152), single("LARGE", 5))]
    header = [*HEADER, "NOT BEFORE", "Total Item Eaches"]
    assert codes(run(rows, header=header), "errors") == []
    rows[1][-2] += 1
    assert codes(run(rows, header=header), "errors") == ["HEADING_TWICE"]


def test_a_pivot_table_beside_the_order_is_not_read():
    """Its "Grand Total" stands beside a real row, which stays an order line."""
    rows = [[*single("SMALL", 10), None, "190512", 10], [*single("LARGE", 5), None, "Grand Total", 15]]
    report = run(rows, header=[*HEADER, None, "Row Labels", "Sum of Total Item Eaches"])
    assert units(report) == [("SMALL", 10), ("LARGE", 5)] and codes(report) == codes(report, "errors") == []


def test_a_column_copied_beside_the_table_is_compared_too():
    rows = [[*single("SMALL", 10), None, 10], [*single("LARGE", 5), None, 8]]
    report = run(rows, header=[*HEADER, None, "Total Item Eaches"])
    assert codes(report, "errors") == ["HEADING_TWICE"]
    assert "columns Q and S, and they are not the same (row 3: 5 and 8)" in report["errors"][0]["message"]


def test_a_second_table_beside_the_first_is_an_error():
    for right in (10, 12):                                     # the same row or a revised one; and one more, only there
        report = run([[*single("SMALL", 10), None, *single("SMALL", right)], [None] * 18 + single("LARGE", 7)],
                     header=[*HEADER, None, *HEADER])
        assert codes(report, "errors") == ["HEADING_TWICE"] and units(report) == [("SMALL", 10)]
    assert "a second table with the order columns beside the first (from column T on)" in report["errors"][0]["message"]


def test_a_file_without_the_columns_that_are_only_checked():
    rows, header = without([pack("SMALL", 1, 160), single("SMALL", 96)], "LOCATION", "PACK INDICATOR", "PACK ITEM",
                           "PACK QTY BREAKOUT", "ITEM", "Pack Order Packs", "UOP QTY", "VPN", "ID", "NOT AFTER", "DIFF 1")
    assert header == ["PURCHASE ORDER", "NOT BEFORE", "DIFF 2", "SUPP DIFF 1", "VPN (Component)", "Total Item Eaches"]
    report = run(rows, header=header)
    assert report["status"] == "PASS" and units(report) == [("SMALL", 256)] and codes(report) == []
    assert report["message"].startswith("1 order line, 256 units: 1 style, 1 PO;") and report["source"]["not_used"] == []


# --- rows ---------------------------------------------------------------------------------------------------------

def total_row(label, column, quantity):
    row = [None] * len(HEADER)
    row[HEADER.index(column)], row[-1] = label, quantity
    return row


@pytest.mark.parametrize("column", ["ID", "PURCHASE ORDER", "DIFF 2", "SUPP DIFF 1", "VPN (Component)", "PACK ITEM"])
@pytest.mark.parametrize("label", ["Grand Total", "13356579 Total", "TOTAL:", "Total Eaches"])
def test_total_rows_are_not_counted(column, label):
    report = run([single("SMALL", 10), [], [None, "  "], total_row(label, column, 10)])
    assert report["status"] == "PASS" and units(report) == [("SMALL", 10)]
    assert report["validation"]["file_quantity"] == 10 and report["source"]["rows"] == 1


@pytest.mark.parametrize("field, label", [("size", "TOTAL"), ("size", "Sub Total"), ("size", "TTL"), ("size", "TOTAL QTY."),
                                          ("size", "Total 6 sizes"), ("size", "SUM"), ("size", "GRANDTOTAL"),
                                          ("po", "13356579 Total"), ("po", "TOTAL_PCS"), ("style", "190512 Total"),
                                          ("colour", "WINE PLAID TTL:")])
def test_a_total_typed_into_a_full_row_is_not_counted_and_said(field, label):
    """The sum of a PO typed below its sizes, with the PO, style, colour and date filled in as in an order line."""
    total = single(**{"size": "LARGE", "quantity": 15, field: label})
    report = run([single("SMALL", 10), single("LARGE", 5), total])
    assert units(report) == [("SMALL", 10), ("LARGE", 5)] and report["status"] == "PASS"
    warning, = report["warnings"]
    assert (warning["code"], warning["cell"]) == ("TOTAL_ROWS", "Q4")
    assert warning["message"] == ("1 row(s) with a style, colour or size are totals, not order lines, and are not counted "
                                  f"(row 4; 15 units). Row 4 says '{label}'.")
    assert report["validation"]["file_quantity"] == 15 and report["source"]["rows"] == 2


@pytest.mark.parametrize("column", ["ID", "LOCATION", "NOT AFTER", "VPN", "PACK INDICATOR", "ITEM", "UOP QTY"])
@pytest.mark.parametrize("size", ["LARGE", None, 2])
def test_a_total_label_in_any_column_makes_a_total_row(column, size):
    """Excel's Subtotal with the blanks filled from above, or TOTAL typed in a column that the order lines do not use. The
    size may be there, may be left out, or may hold a count (the Total Row of an Excel table)."""
    total = single(size, 15)
    total[HEADER.index(column)] = "711 Total"
    report = run([single("SMALL", 10), single("LARGE", 5), total])
    assert units(report) == [("SMALL", 10), ("LARGE", 5)] and report["status"] == "PASS"
    warning, = report["warnings"]
    assert warning["code"] == "TOTAL_ROWS" and "(row 4; 15 units). Row 4 says '711 Total'." in warning["message"]


@pytest.mark.parametrize("column, label", [("ID", "TOTAL ORDER QTY"), ("ID", "Total (pcs)"), ("ID", "GRANDTOTAL"),
                                           ("PACK INDICATOR", "Sum"), ("Total Item Eaches", "TOTAL 15 PCS")])
def test_the_word_is_enough_in_a_row_without_an_item(column, label):
    total = total_row(None, "ID", 15)
    total[HEADER.index(column)] = label
    report = run([single("SMALL", 10), single("LARGE", 5), total])
    assert report["status"] == "PASS" and codes(report) == [] and report["totals"]["quantity"] == 15


def test_a_style_or_a_colour_may_have_the_word_in_it():
    report = run([single(colour="TOTAL ECLIPSE PLAID", style="SUM-24"), single("SUMMER 8", colour="TEAL")])
    assert report["totals"]["quantity"] == 48 and codes(report) == []


def test_a_sum_without_a_label_is_an_error_with_a_hint():
    report = run([single("SMALL", 10), total_row(None, "ID", 10)])
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["MISSING_VALUE"]
    assert report["errors"][0]["message"] == (
        "Row 3: no PURCHASE ORDER, no VPN (Component), no SUPP DIFF 1, no DIFF 2 for 10 units; the row is not used. If it "
        "is a total row, write 'Total' in it or remove it.")
    assert report["validation"]["not_used_quantity"] == 10 and report["validation"]["failures"] == []


@pytest.mark.parametrize("field, heading, column", [("po", "PURCHASE ORDER", "B"), ("style", "VPN (Component)", "J"),
                                                    ("colour", "SUPP DIFF 1", "H"), ("size", "DIFF 2", "G")])
def test_a_row_that_lacks_a_value_is_not_used_and_said(field, heading, column):
    report = run([single("SMALL", 10), single(**{"size": "MEDIUM", "quantity": 5, field: None}, item="x")])
    assert report["status"] == "CHECK FAILED" and units(report) == [("SMALL", 10)]
    error, = report["errors"]
    assert error["code"] == "MISSING_VALUE" and error["cell"] == f"{column}3"
    assert error["message"] == f"Row 3: no {heading} for 5 units; the row is not used."


def test_quantities():
    report = run([single("SMALL", 0), single("MEDIUM", None), single("LARGE", "1,152"), single("XLARGE", 3.0)])
    assert units(report) == [("LARGE", 1152), ("XLARGE", 3)] and report["status"] == "PASS"
    assert codes(report) == ["BLANK_QUANTITY"]
    assert report["warnings"][0]["message"] == ("1 row(s) have a style, colour and size but no quantity (row 3): no units "
                                                "are counted for them.")
    for bad in ("abc", -1, 1.5, "1,5", True, DAY):
        report = run([single("SMALL", 10), single("LARGE", bad)])
        assert codes(report, "errors") == ["INVALID_NUMBER"] and report["errors"][0]["cell"] == "Q3", bad
        assert report["status"] == "CHECK FAILED" and units(report) == [("SMALL", 10)]
    assert codes(run([single("SMALL", 0)]), "errors") == ["NO_ORDER_LINES"]
    assert codes(run([]), "errors") == ["NO_ORDER_LINES"]


def test_a_size_that_excel_made_a_date_of_is_an_error():
    report = run([single("SMALL", 10), single(date(2026, 10, 12), 5)])            # typed as 10-12
    assert report["status"] == "CHECK FAILED" and units(report) == [("SMALL", 10)]
    error, = report["errors"]
    assert (error["code"], error["cell"]) == ("INVALID_SIZE", "G3")
    assert error["message"] == ("Row 3: the size is a date (2026-10-12), as Excel makes of a size like 10-12; the row "
                                "(5 units) is not used. Type the size again as a text.")
    assert report["validation"]["not_used_quantity"] == 5 and report["validation"]["failures"] == []
    report = run([single("SMALL", 10), single(46307, 5)])                          # the same, pasted as a value
    assert codes(report, "errors") == ["INVALID_SIZE"] and "the size is a date (46307)" in report["errors"][0]["message"]
    assert units(run([single("10-12", 5), single(32, 4), single(8.5, 3), single(3032, 2)])) == [
        ("10-12", 5), ("32", 4), ("8.5", 3), ("3032", 2)]


def test_excel_errors_are_no_blank_cells():
    report = run([single("SMALL", 10), single("MEDIUM", 10), single("LARGE", 10)], errors={"Q2": "#N/A", "D3": "#REF!",
                                                                                          "J4": "#N/A"})
    assert codes(report, "errors") == ["INVALID_NUMBER", "INVALID_DATE", "MISSING_VALUE"]
    assert "'#N/A'" in report["errors"][0]["message"] and report["errors"][2]["cell"] == "J4"
    assert report["orders"] == [{"po": "13356579", "style": "190512", "colour": "WINE PLAID", "size": "MEDIUM",
                                 "delivery_date": None, "quantity": 10}]


def test_hidden_rows_are_read_and_said():
    report = run([single("SMALL", 10), single("LARGE", 5)], hidden=[3])
    assert report["totals"]["quantity"] == 15 and codes(report) == ["HIDDEN_ROWS"]
    assert report["source"]["hidden_rows"] == 1 and report["status"] == "PASS"


# --- rows that are there twice, packs that do not add up ------------------------------------------------------------

def test_a_row_pasted_twice_is_counted_with_a_warning():
    rows = [pack("SMALL", 1, 160), single("SMALL", 96), single("LARGE", 24)]
    report = run([*rows, *rows[:2]])
    assert units(report) == [("SMALL", 512), ("LARGE", 24)] and report["status"] == "PASS"
    warning, = report["warnings"]
    assert warning["code"] == "DUPLICATE_ROWS" and warning["row"] == 5
    assert warning["message"].startswith("2 row(s) have the same PO, location, pack and item as a row above them (rows 5-6; "
                                         "256 units). They are counted")


@pytest.mark.parametrize("other", [{"location": 701}, {"day": date(2027, 7, 7)}, {"po": 13356580}, {"item": "x"}])
def test_the_same_item_somewhere_else_is_no_repeat(other):
    assert codes(run([single(), single(**other)])) == []


@pytest.mark.parametrize("column", ["PACK ITEM", "LOCATION", "ITEM"])
def test_no_row_is_called_a_repeat_without_the_columns_that_tell(column):
    """Without PACK ITEM a pack row looks like the item's own row: both are real, and nobody is told to delete one."""
    rows, header = without([pack("SMALL", 1, 96), single("SMALL", 96), single("SMALL", 96, location=701)], column)
    report = run(rows, header=header)
    assert units(report) == [("SMALL", 288)] and codes(report) == []


def test_a_pack_row_that_does_not_add_up_is_a_warning():
    report = run([pack("SMALL", 2, 150, quantity=320), pack("LARGE", 2, 150), pack("MEDIUM", None, 5, quantity=7)])
    assert report["status"] == "PASS" and units(report) == [("SMALL", 320), ("MEDIUM", 7), ("LARGE", 300)]
    warning, = report["warnings"]
    assert warning["code"] == "PACK_QUANTITY" and warning["cell"] == "Q2"
    assert "(row 2; row 2: 320, not 2 x 150 = 300)" in warning["message"]


# --- dates --------------------------------------------------------------------------------------------------------

def test_dates():
    serial = (DAY - date(1899, 12, 30)).days
    for value in (DAY, datetime(2027, 6, 9, 13, 30), serial, "2027-06-09", "9-Jun-27", "June 9, 2027"):
        report = run([single(day=value)])
        assert report["orders"][0]["delivery_date"] == "2027-06-09" and codes(report) == [], value
    assert run([single(day=serial - 1462)], mac_1904=True)["orders"][0]["delivery_date"] == "2027-06-09"


def test_a_text_date_is_read_month_first_and_said():
    report = run([single("SMALL", day="06/09/2027"), single("LARGE", day="6/9/27"), single("MEDIUM", day="6/25/2027")])
    assert [line["delivery_date"] for line in report["orders"]] == ["2027-06-09", "2027-06-09", "2027-06-25"]
    warning, = report["warnings"]
    assert warning["code"] == "DATE_READ_MONTH_FIRST" and report["status"] == "PASS"
    assert "rows 2-3 is a text" in warning["message"] and "'06/09/2027' is 2027-06-09" in warning["message"]


def test_a_text_date_that_is_not_month_first_is_an_error():
    report = run([single(day="25/06/2027")])
    assert codes(report, "errors") == ["INVALID_DATE"] and report["orders"][0]["delivery_date"] is None
    assert report["status"] == "CHECK FAILED" and report["totals"]["undated_quantity"] == 24


@pytest.mark.parametrize("day", [date(1927, 6, 9), datetime(2207, 6, 9), date(1900, 1, 1), "6/9/1927", "9-Jun-2207",
                                 112164, 1.25])
def test_a_date_with_a_wrong_year_is_an_error(day):
    report = run([single(day=day)])
    assert codes(report, "errors") == ["INVALID_DATE"] and report["orders"][0]["delivery_date"] is None
    assert "is not a date from 1970 to 2099" in report["errors"][0]["message"]


def test_a_missing_date_is_an_error():
    report = run([single(day=None), single("LARGE")])
    assert codes(report, "errors") == ["MISSING_DELIVERY_DATE"] and report["status"] == "CHECK FAILED"
    assert [line["delivery_date"] for line in report["orders"]] == [None, "2027-06-09"]


def test_parse_date():
    assert parse_date("6/6/2027") == (date(2027, 6, 6), False)              # the same either way
    assert parse_date("6/9/2027 12:00 AM") == (DAY, True)
    assert [parse_date(day)[0] for day in (25569, 73050.9, date(1970, 1, 1), date(2099, 12, 31))] == [
        date(1970, 1, 1), date(2099, 12, 31), date(1970, 1, 1), date(2099, 12, 31)]
    for bad in ("13/13/2027", "soon", "2027-02-30", True, 5, 25568, 73051, -1, 1e300, float("inf"), float("nan"), None):
        assert parse_date(bad) == (None, False), bad


def test_parse_quantity():
    assert [parse_quantity(value) for value in ("1,152", " 7 ", 7.0, "12,345,678")] == [1152, 7, 7, 12345678]
    for bad in ("1,22,764", "", None, "7 pcs", float("inf")):
        with pytest.raises(ValueError):
            parse_quantity(bad)


# --- files that cannot be read ------------------------------------------------------------------------------------

def test_a_stray_value_far_away_is_an_error_and_not_a_crash():
    """calamine would ask for 550 GB and end the whole process (the portal)."""
    far = b'<row r="1048576"><c r="XFD1048576"><v>1</v></c></row></sheetData>'
    data = change_part(order([single()]), SHEET_XML, lambda xml: xml.replace(b"</sheetData>", far))
    with pytest.raises(InputFileError, match="too big to read: its cells reach column XFD and row 1,048,576"):
        extract_orders(data, name="t.xlsx")


def test_a_far_cell_that_only_has_a_format_is_no_value():
    far = b'<row r="1048576"><c r="XFD1048576" s="1"/><c r="XFE1048576" s="1"></c></row></sheetData>'
    data = change_part(order([single()]), SHEET_XML, lambda xml: xml.replace(b"</sheetData>", far))
    assert extract_orders(data)["totals"]["quantity"] == 24


def test_a_sheet_that_cannot_be_measured_is_read_all_the_same(monkeypatch):
    monkeypatch.setattr(excel, "_sheet_xml", lambda data, sheet: 1 / 0)
    report = run([single()], hidden=[2])
    assert report["totals"]["quantity"] == 24 and report["source"]["hidden_rows"] is None


def test_not_an_excel_file_and_a_missing_file(tmp_path):
    with pytest.raises(InputFileError, match="Cannot read 'x.xlsx' as an Excel workbook"):
        extract_orders(b"not a workbook", name="x.xlsx")
    with pytest.raises(InputFileError, match="File not found"):
        extract_orders(tmp_path / "nope.xlsx")


def test_small_helpers():
    assert row_list([5, 9, 10, 11, 20]) == "rows 5, 9-11, 20" and row_list([4]) == "row 4"
    assert row_list(list(range(1, 100, 2))).endswith("and 30 more")
    assert [column_number(letters) for letters in ("A", "Z", "AA", "XFD")] == [1, 26, 27, 16384]
    assert all(column_number(column_letter(n)) == n + 1 for n in range(0, 16384, 37))
    assert all(is_total_label(label) for label in ("Grand Total", "TTL", "TTL Qty", "13356579 TTL", "subtotal:"))
    assert not any(is_total_label(label) for label in ("Total Eclipse Plaid", "LITTL", "TTLX", "Totally Teal", 5, None))
