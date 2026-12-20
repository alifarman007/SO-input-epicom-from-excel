"""Small synthetic workbooks: header search, quantities, dates, duplicates, hidden rows, errors."""

import re
import time
from datetime import date

import pytest

from dockers_so import AccountError, InputFileError, excel, extract_orders, liverpool
from dockers_so.excel import parse_quantity
from dockers_so.liverpool import is_total_label, row_list
from helpers import HEADER, change_part, codes, data_row, epic, workbook

SHEET_XML = "xl/worksheets/sheet1.xml"                     # the part of the first sheet in the .xlsx


def run(rows, **kwargs):
    return extract_orders(epic(rows, **kwargs), name="t.xlsx")


def test_a_simple_file_passes():
    report = run([data_row(quantity=10), data_row("A2", "RED", 3032, 5, po="PO2")])
    assert report["status"] == "PASS" and codes(report) == []
    assert report["orders"][1] == {"po": "PO2", "style": "A2", "upc": "100000003032", "colour": "RED",
                                   "size": "3032", "delivery_date": "2026-09-30", "quantity": 5}
    assert report["totals"]["quantity"] == 15 and report["source"]["hidden_rows"] == 0


def test_header_on_another_row_and_other_column_order():
    header = ["Qty", "Colour", "Delivery Date", "Size", "Style No", "PO Number", "UPC Code"]
    rows = [[7, "NAVY", date(2026, 10, 1), "3030", "A1", "PO9", 5]]
    report = run(rows, header=header, top=[["title"], [], ["x"]])
    assert report["orders"] == [{"po": "PO9", "style": "A1", "upc": "5", "colour": "NAVY", "size": "3030",
                                 "delivery_date": "2026-10-01", "quantity": 7}]
    assert report["source"]["header_row"] == 4 and report["source"]["columns"]["style"] == {
        "header": "Style No", "column": "E"}


def test_delivery_date_spelled_right_and_qty_before_final_qty():
    header = ["Style", "QTY", "Color", "SIZE", "Delivery Date", "Final QTY"]
    report = run([["A1", 99, "NAVY", 3030, date(2026, 9, 30), 4]], header=header)
    assert report["orders"][0]["quantity"] == 4
    assert report["orders"][0]["po"] is None and report["orders"][0]["upc"] is None
    assert report["source"]["columns"]["quantity"]["header"] == "Final QTY"


def test_no_po_column_and_no_upc_column():
    header = ["Style", "Color", "SIZE", "Delivery Date", "Final QTY"]
    report = run([["A1", "NAVY", 3030, date(2026, 9, 30), 4]], header=header)
    assert report["status"] == "PASS" and codes(report) == []
    assert "po" not in report["source"]["columns"] and "upc" not in report["source"]["columns"]
    assert report["orders"][0]["po"] is None and report["orders"][0]["upc"] is None
    assert report["source"]["not_used"] == [] and report["totals"]["pos"] == 0


def test_size_1_is_not_the_size():
    report = run([data_row(size=3030)])
    assert report["orders"][0]["size"] == "3030"


def test_another_sheet_is_read_only_when_there_is_no_sheet_epic():
    other = extract_orders(epic([data_row()], sheet="Orders"), name="t.xlsx")
    assert other["source"]["sheet"] == "Orders"
    both = workbook({"Summary": [["a", "b"]], "Orders": [HEADER, data_row(quantity=1)],
                     " epic ": [HEADER, data_row(quantity=2)]})
    assert extract_orders(both)["source"]["sheet"] == " epic "
    # sheet EPIC has no colour column, and an old copy has every column: the copy is not read in its place
    broken = workbook({"EPIC": [[], [h for h in HEADER if h != "Color"], data_row()],
                       "EPIC (2)": [[], HEADER, data_row(quantity=99)]})
    with pytest.raises(InputFileError) as info:
        extract_orders(broken, name="t.xlsx")
    message = str(info.value)
    assert message.startswith("Sheet 'EPIC' of 't.xlsx' has no header row") and "EPIC (2)" not in message
    assert "it lacks the column(s) Color. The other sheets are not read." in message


def test_missing_required_column_is_an_input_error():
    header = [h for h in HEADER if h != "Color"]
    with pytest.raises(InputFileError) as info:
        extract_orders(epic([], header=header), name="t.xlsx")
    message = str(info.value)
    assert "t.xlsx" in message and "'EPIC'" in message and "Color" in message and message.endswith(
        "Is this the Dockers Liverpool order file (sheet 'EPIC')?")


def test_the_error_says_why_no_header_row_was_found():
    with pytest.raises(InputFileError, match="Sheet 'EPIC' of 't.xlsx' has no header row .* in its first 30 rows"):
        extract_orders(epic([data_row()], top=[["title"]] * 30), name="t.xlsx")        # the header is on row 31
    with pytest.raises(InputFileError, match="Sheet 'EPIC' of 't.xlsx' is empty"):
        extract_orders(workbook({"EPIC": []}), name="t.xlsx")
    other = workbook({"Summary": [["a"]], "Orders": [["Style", "Color", "SIZE"], ["A1", "NAVY", 3030]]})
    with pytest.raises(InputFileError) as info:
        extract_orders(other, name="t.xlsx")
    message = str(info.value)
    assert message.startswith("'t.xlsx' has no sheet 'EPIC', and no other sheet has a header row")
    assert "Sheets: 'Summary', 'Orders'. The closest is sheet 'Orders': it lacks the column(s) Delivery Date, " \
           "Final QTY." in message


def test_blank_rows_and_a_grand_total_row_are_skipped():
    total = [None, None, None, None, "Grand Total", None, None, None, None, None, None, 999]
    report = run([data_row(quantity=3), [], [None, " "], total, data_row(quantity=4, size=3032), total])
    assert report["status"] == "PASS" and report["totals"]["quantity"] == 7
    assert report["validation"]["file_quantity"] == 7 and report["source"]["rows"] == 2


@pytest.mark.parametrize("column", [0, 1, 4, 5, 6, 10])               # File, Style, PO, Color, PC9, SIZE
@pytest.mark.parametrize("label", ["Grand Total", "0032D-0001 Total", "TOTAL", "Sub Total:", "Total Qty"])
def test_a_total_row_with_its_label_in_any_column(column, label):
    total = [None] * 14
    total[column], total[11], total[13] = label, 15, 99                # the label, the sum of Final QTY, of Booking Qty
    report = run([data_row(quantity=10, booking=1), data_row(quantity=5, size=3032, booking=2), total])
    assert report["status"] == "PASS" and codes(report, "errors") == [] and len(report["orders"]) == 2
    check = report["validation"]
    assert (check["file_quantity"], check["order_quantity"], check["not_used_quantity"]) == (15, 15, 0)
    assert report["source"]["rows"] == 2 and report["source"]["not_used"][1]["quantity"] == 3


def test_a_text_with_the_word_total_in_it_is_no_total_row():
    lost = data_row(style=None, colour=None, size=None, quantity=40)
    lost[3] = "Total Comfort Chino"                                    # the product name
    report = run([data_row(quantity=10), lost, data_row("Total Comfort", "TOTAL ECLIPSE", 3032, 2)])
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["MISSING_VALUE"]
    assert report["errors"][0]["row"] == 4 and report["orders"][1]["style"] == "Total Comfort"
    check = report["validation"]
    assert (check["file_quantity"], check["order_quantity"], check["not_used_quantity"]) == (52, 12, 40)


def test_a_sum_without_a_label_is_an_error_with_a_hint():
    report = run([data_row(quantity=10), [None] * 11 + [10]])
    assert codes(report, "errors") == ["MISSING_VALUE"] and report["validation"]["not_used_quantity"] == 10
    assert report["errors"][0]["message"] == ("Row 4: no style, no colour, no size for 10 units; the row is not "
                                              "used. If it is a total row, write 'Total' in it or remove it.")


def test_total_labels():
    for label in ("Total", "TOTAL", " grand  total ", "Sub Total", "Subtotal", "Sub-total", "Totals", "Total:",
                  "0032D-0001 Total", "Total Qty", "total units"):
        assert is_total_label(label), label
    for other in ("Total Comfort Chino", "TOTAL ECLIPSE", "Totally", "Subtotal of rows", "Tot", "", None, 15):
        assert not is_total_label(other), other


def test_quantity_zero_blank_and_bad_values():
    report = run([data_row(quantity=0), data_row(quantity=None, size=3032), data_row(quantity="1,152", size=3034),
                  data_row(quantity=5, size=3036)])
    assert [line["quantity"] for line in report["orders"]] == [1152, 5]
    assert codes(report) == ["BLANK_QUANTITY"] and report["status"] == "PASS"
    assert "(row 4)" in report["warnings"][0]["message"]
    for bad in ("abc", -3, 1.5, True, date(2026, 1, 1), "1,5"):
        report = run([data_row(quantity=bad), data_row(quantity=2, size=3032)])
        assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["INVALID_NUMBER"]
        assert report["errors"][0]["cell"] == "L3" and report["totals"]["quantity"] == 2


def test_a_comma_in_a_quantity_is_read_only_as_a_thousands_separator():
    good = ("1,152", "12,345,678", " 7 ", "1,152.0", 1152.0, "1,22,764", "12,34,567")      # the last two: lakh style
    assert [parse_quantity(value) for value in good] == [1152, 12345678, 7, 1152, 1152, 122764, 1234567]
    for bad in ("1,5", "0,001", "12,34", "1,1520", ",152", "1,,152", "1,152.5", "123,45,678"):      # 1,5 may mean 1.5
        with pytest.raises(ValueError):
            parse_quantity(bad)


def test_an_excel_error_in_the_quantity_or_the_date_is_an_error():
    rows = [data_row(size=3030), data_row(size=3032), data_row(size=3034), [], [None] * 12]
    report = run(rows, errors={"H3": "#N/A", "L4": "#DIV/0!", "J5": "#N/A", "L7": "#N/A"})
    assert codes(report, "errors") == ["INVALID_NUMBER", "INVALID_DATE"] and codes(report) == ["MISSING_UPC"]
    number, day = report["errors"]
    assert (number["cell"], number["message"]) == ("L4", "Row 4: the quantity '#DIV/0!' is not a whole number of "
                                                         "0 or more.")
    assert (day["cell"], day["message"]) == ("J5", "Row 5: the delivery date '#N/A' is not a date.")
    assert [line["size"] for line in report["orders"]] == ["3030", "3034"] and report["orders"][0]["upc"] is None
    assert report["source"]["rows"] == 3                   # row 7 has nothing but the error: it is no data row
    assert report["validation"]["file_quantity"] == 20 == report["validation"]["order_quantity"]


def test_a_long_cell_text_is_cut_in_the_message():
    report = run([data_row(quantity="x" * 5000), data_row(day="y" * 5000, size=3032)])
    assert codes(report, "errors") == ["INVALID_NUMBER", "INVALID_DATE"]
    assert all("…" in error["message"] and len(error["message"]) < 150 for error in report["errors"])


def test_missing_style_colour_or_size_with_a_quantity():
    report = run([data_row(style=None, quantity=6), data_row(colour=None, size=None, quantity=4),
                  data_row(quantity=1, size=3032)])
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["MISSING_VALUE", "MISSING_VALUE"]
    assert "no style" in report["errors"][0]["message"] and "no colour, no size" in report["errors"][1]["message"]
    check = report["validation"]
    assert (check["file_quantity"], check["order_quantity"], check["not_used_quantity"]) == (11, 1, 10)
    assert check["failures"] == []


def test_dates():
    rows = [data_row(day=None, size=3030), data_row(day="soon", size=3032), data_row(day="15/10/2026", size=3034),
            data_row(day="2026-10-16", size=3036), data_row(day="17 Oct 2026", size=3038),
            data_row(day="10/15/2026", size=3040), data_row(day=46310, size=3042)]
    report = run(rows)
    assert [line["delivery_date"] for line in report["orders"]] == [
        None, None, "2026-10-15", "2026-10-16", "2026-10-17", "2026-10-15", "2026-10-15"]
    assert sorted(codes(report, "errors")) == ["INVALID_DATE", "MISSING_DELIVERY_DATE"]
    assert codes(report) == ["DATE_READ_MONTH_FIRST"] and "row 8" in report["warnings"][0]["message"]
    assert report["totals"]["undated_quantity"] == 20 and report["totals"]["delivery_dates"] == 3
    assert report["status"] == "CHECK FAILED" and "2 error(s), see errors." in report["message"]


def test_a_month_name_date_with_a_year_of_two_digits():
    report = run([data_row(day="30-Sep-26"), data_row(day="Sep 30, 26", size=3032)])       # Excel's d-mmm-yy
    assert [line["delivery_date"] for line in report["orders"]] == ["2026-09-30", "2026-09-30"]
    assert report["status"] == "PASS" and codes(report) == []


def test_a_date_kept_as_a_number_in_a_workbook_that_counts_from_1904():
    rows = [data_row(day=date(2026, 9, 30)), data_row(day=46295 - 1462, size=3032)]        # both are 30 Sep 2026
    assert [line["delivery_date"] for line in run(rows, mac_1904=True)["orders"]] == ["2026-09-30", "2026-09-30"]
    # the same number in a normal workbook is another day
    assert [line["delivery_date"] for line in run(rows)["orders"]] == ["2026-09-30", "2022-09-29"]


def test_duplicate_rows_are_added_up():
    report = run([data_row(quantity=3), data_row("B", quantity=1, upc=999), data_row(quantity=4)])
    assert [(l["style"], l["quantity"]) for l in report["orders"]] == [("A1", 7), ("B", 1)]
    assert codes(report) == ["DUPLICATE_ROWS"]
    duplicate = next(w for w in report["warnings"] if w["code"] == "DUPLICATE_ROWS")
    assert duplicate["row"] == 3 and "rows 3, 5" in duplicate["message"] and "3 + 4 = 7" in duplicate["message"]
    assert report["validation"]["order_quantity"] == 8 == report["validation"]["file_quantity"]


def test_upc_conflict():
    report = run([data_row(upc=222, size=3030), data_row(upc=222, size=3032), data_row(upc=333, size=3034)])
    assert codes(report) == ["UPC_CONFLICT"]
    assert report["warnings"][0]["cell"] == "H3" and "UPC 222" in report["warnings"][0]["message"]


def test_the_same_upc_on_two_pos_is_no_conflict():
    report = run([data_row(po="PO1"), data_row(po="PO2")])
    assert codes(report) == [] and len(report["orders"]) == 2


def test_upc_as_text_keeps_its_leading_zero_and_a_number_loses_the_point_zero():
    report = run([data_row(upc="012345678905"), data_row(upc=198627125845.0, size=3032, style=59409)])
    assert report["orders"][0]["upc"] == "012345678905"
    assert report["orders"][1]["upc"] == "198627125845" and report["orders"][1]["style"] == "59409"


def test_a_style_as_text_and_as_number_is_one_style():
    report = run([data_row(style="59409"), data_row(style=59409, size=3032)])
    assert report["totals"]["styles"] == 1


def test_missing_upc_is_one_warning():
    report = run([data_row(upc=None, size=3030), data_row(upc=None, size=3032), data_row(upc=None, size=3036)])
    assert codes(report) == ["MISSING_UPC"]
    assert report["warnings"][0]["message"] == "3 order lines have no UPC (rows 3-5)."


def test_hidden_rows():
    report = extract_orders(epic([data_row(size=3030), data_row(size=3032), data_row(size=3034)], hidden=[3, 5, 1]))
    assert report["source"]["hidden_rows"] == 2 and codes(report) == ["HIDDEN_ROWS"]
    assert report["warnings"][0]["message"].startswith("2 of the 3 data rows are hidden in sheet 'EPIC'")
    assert len(report["orders"]) == 3


def test_hidden_rows_in_a_sheet_whose_tags_have_a_prefix():
    data = epic([data_row(size=3030), data_row(size=3032), data_row(size=3034)], hidden=[3, 5])
    written: list[bytes] = []

    def with_prefix(xml: bytes) -> bytes:                  # <row r="3"> becomes <x:row r="3">, as some tools write it
        xml = re.sub(rb"<(/?)([A-Za-z]+)([ >/])", rb"<\1x:\2\3", xml)
        written.append(xml.replace(b'xmlns="http://schemas', b'xmlns:x="http://schemas'))
        return written[0]

    report = extract_orders(change_part(data, SHEET_XML, with_prefix))
    assert b"<x:row " in written[0] and b"<row " not in written[0]
    assert report["source"]["hidden_rows"] == 2 and codes(report) == ["HIDDEN_ROWS"] and len(report["orders"]) == 3


def test_hidden_rows_are_unknown_when_a_row_has_no_number():
    data = epic([data_row(size=3030), data_row(size=3032)], hidden=[3])
    changed = change_part(data, SHEET_XML, lambda xml: re.sub(rb'(<row\b[^>]*?) r="\d+"', rb"\1", xml))
    report = extract_orders(changed)
    assert report["source"]["hidden_rows"] is None and codes(report) == [] and len(report["orders"]) == 2


def test_hidden_rows_are_unknown_when_the_scan_fails(monkeypatch):
    def boom(*args):
        raise RuntimeError("odd workbook")

    monkeypatch.setattr(excel, "_scan_sheet", boom)
    report = run([data_row()])
    assert report["source"]["hidden_rows"] is None and codes(report) == [] and report["status"] == "PASS"


def test_hidden_rows_and_error_cells_are_unknown_for_an_old_xls_file():
    old = excel.Workbook("old.xls", ["EPIC"], None, b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1" + bytes(600))   # no ZIP
    assert old.hidden_rows("EPIC") is None and old.error_cells("EPIC") == {} and old.date_1904 is False


def test_file_total_fails_when_the_lines_do_not_hold_every_unit_of_the_column(monkeypatch):
    add_up = liverpool._column_quantity
    assert add_up([["Final QTY"], [5], ["1,152"], ["x"], [None], [2.0], [-1], [7]], 1, 0, {8}) == 5 + 1152 + 2
    monkeypatch.setattr(liverpool, "_column_quantity", lambda *args: add_up(*args) + 5)     # as if a row was lost
    report = run([data_row(quantity=10), data_row(quantity=4, size=3032)])
    assert report["status"] == "CHECK FAILED" and report["errors"] == [] and len(report["orders"]) == 2
    assert report["validation"]["file_quantity"] == 19 and report["validation"]["order_quantity"] == 14
    failure, = report["validation"]["failures"]
    assert failure["code"] == "FILE_TOTAL" and failure["message"] == (
        "The order lines hold 14 units and the unused rows 0, but column 'Final QTY' of the file adds up to 19.")


def test_no_order_lines():
    report = run([data_row(quantity=0), []])
    assert report["status"] == "CHECK FAILED" and codes(report, "errors") == ["NO_ORDER_LINES"]
    assert report["errors"][0]["message"] == "Sheet 'EPIC' has no row with a quantity."
    assert report["orders"] == [] and report["message"].startswith("No order lines")


def test_not_an_excel_file_and_a_missing_file(tmp_path):
    with pytest.raises(InputFileError):
        extract_orders(b"this is not a workbook")
    with pytest.raises(InputFileError, match="File not found"):
        extract_orders(tmp_path / "missing.xlsx")


def test_accounts():
    data = epic([data_row()])
    for good in ("Liverpool", " LIVERPOOL ", "liverpool", " Liver pool", None, "", "  "):      # case and spaces ignored
        assert extract_orders(data, account=good)["account"] == "liverpool"
    for bad in ("IAC", "retro", "Nobody"):
        with pytest.raises(AccountError):
            extract_orders(data, account=bad)
    with pytest.raises(AccountError):                      # checked before the file is opened
        extract_orders(b"not a workbook", account="IAC")


def test_row_list():
    assert row_list([54, 55, 56]) == "rows 54-56"
    assert row_list([5, 9, 10, 11, 20]) == "rows 5, 9-11, 20"
    assert row_list([7]) == "row 7"
    assert row_list(list(range(1, 100, 2))).endswith("and 30 more")


def test_fifty_thousand_rows_are_fast():
    rows = [data_row(f"S{i % 50}", f"C{i % 7}", 3000 + i, 1 + i % 9, po=f"PO{i % 30}", upc=10**11 + i)
            for i in range(50000)]
    data = epic(rows)
    start = time.perf_counter()
    report = extract_orders(data)
    assert time.perf_counter() - start < 15 and len(report["orders"]) == 50000
