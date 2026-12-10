from datetime import date, datetime

import pytest

from helpers import FG_HEADERS, RM_HEADERS, codes, fg_book, fg_row, rm_book, rm_row
from uniqlo_so import InputFileError, extract_orders
from uniqlo_so.cli import main


def run(rm_rows, fg_rows, **kwargs):
    return extract_orders(rm_book(rm_rows), fg_book(fg_rows), raw_material_name="rm.xlsx",
                          finished_goods_name="fg.xls", **kwargs)


def lines(report):
    return [(l["order_plan_number"], l["style"], l["colour"], l["size"], l["delivery_date"], l["quantity"])
            for l in report["orders"]]


def test_join_takes_style_colour_date_from_rm_and_size_quantity_from_fg():
    report = run([rm_row(103184788.0, "DARK GRAY", 30.0, style="60337N031B", etd=date(2027, 4, 19))],
                 [fg_row(103184788, "DARK GRAY", "S", 10.0, etd=date(2027, 4, 1)),
                  fg_row(103184788, "DARK GRAY", "M", 12.0, etd=date(2027, 4, 1)),
                  fg_row(103184788, "DARK GRAY", "L", 8.0, etd=date(2027, 4, 1))])
    assert report["status"] == "PASS"
    assert lines(report) == [("103184788", "60337N031B", "DARK GRAY", s, "2027-04-19", q)
                             for s, q in (("S", 10), ("M", 12), ("L", 8))]
    assert report["totals"] == {"lines": 3, "quantity": 30, "order_plans": 1, "styles": 1, "delivery_dates": 1}
    assert report["comparison"]["same_quantity"] == 1
    assert "ETD_DIFFERS" in codes(report)          # FG ETD 2027-04-01, the RM one is used
    assert report["errors"] == []
    assert list(report)[:5] == ["status", "message", "file", "files", "orders"]


def test_cancelled_rows_are_skipped_in_both_files():
    report = run([rm_row(1, "BROWN", 132, status="Cancel", order_no="C-001"),
                  rm_row(1, "BROWN", 138, order_no="C-002")],
                 [fg_row(1, "BROWN", "S", 60, status="Cancel", answered="Not Required"),
                  fg_row(1, "BROWN", "M", 72, status="Cancel", answered="Not Required"),
                  fg_row(1, "BROWN", "S", 66, status="Change"), fg_row(1, "BROWN", "M", 72, status="Finalized")])
    assert report["status"] == "PASS"
    assert [(l["size"], l["quantity"]) for l in report["orders"]] == [("S", 66), ("M", 72)]
    assert report["sources"]["raw_material"]["cancelled_rows"] == 1
    assert report["sources"]["finished_goods"]["cancelled_rows"] == 2
    plan = report["order_plans"][0]
    assert plan["rm_order_nos"] == ["C-002"] and plan["rm_quantity"] == 138 and plan["quantity"] == 138
    assert "QTY_DIFFERS" not in codes(report)


def test_order_plan_number_as_float_int_or_text_and_colour_case_spaces_match():
    report = run([rm_row("  103184788 ", "DARK GRAY", 5)], [fg_row(103184788.0, " dark  gray", "S", 5)])
    assert lines(report) == [("103184788", "60337N001A", "DARK GRAY", "S", "2027-01-10", 5)]


def test_quantity_difference_is_a_warning_and_fg_quantities_are_used():
    report = run([rm_row(7, "NAVY", 1000)], [fg_row(7, "NAVY", "S", 400), fg_row(7, "NAVY", "M", 500)])
    assert report["status"] == "PASS"
    assert report["totals"]["quantity"] == 900
    (warning,) = [w for w in report["warnings"] if w["code"] == "QTY_DIFFERS"]
    assert "NAVY RM 1,000 / FG 900 (-100)" in warning["message"] and warning["order_plan_number"] == "7"
    colour = report["order_plans"][0]["colours"][0]
    assert (colour["quantity"], colour["rm_quantity"], colour["difference"]) == (900, 1000, -100)


def test_order_plans_in_only_one_file_are_listed_not_output():
    report = run([rm_row(1, "RED", 10), rm_row(2, "RED", 20)],
                 [fg_row(1, "RED", "S", 10), fg_row(3, "BLUE", "M", 30)])
    assert report["status"] == "PASS"
    assert {l[0] for l in lines(report)} == {"1"}
    assert [p["order_plan_number"] for p in report["unmatched"]["no_fg_po"]] == ["2"]
    assert report["unmatched"]["no_fg_po"][0]["rm_quantity"] == 20
    assert [p["order_plan_number"] for p in report["unmatched"]["not_in_rm"]] == ["3"]
    assert report["unmatched"]["not_in_rm"][0]["fg_quantity"] == 30
    assert {"NO_FG_PO", "NOT_IN_RM"} <= set(codes(report))


def test_fg_colour_missing_in_rm_is_an_error_rm_colour_missing_in_fg_a_warning():
    report = run([rm_row(1, "RED", 10, code="15"), rm_row(1, "GREEN", 5, code="55")],
                 [fg_row(1, "RED", "S", 10, code="15"), fg_row(1, "BLACK", "S", 7, code="09")])
    assert report["status"] == "CHECK FAILED"
    assert codes(report, "errors") == ["COLOUR_NOT_IN_RM"]
    assert "COLOUR_NOT_IN_FG" in codes(report)
    assert lines(report) == [("1", "60337N001A", "RED", "S", "2027-01-10", 10)]   # the other lines still come out


def test_duplicate_fg_size_row_is_an_error_and_added_up():
    report = run([rm_row(1, "RED", 20)], [fg_row(1, "RED", "S", 10), fg_row(1, "RED", "S", 10, order_no="P-2")])
    assert report["status"] == "CHECK FAILED"
    assert codes(report, "errors") == ["DUPLICATE_SIZE_ROW"]
    assert report["orders"][0]["quantity"] == 20
    assert report["order_plans"][0]["fg_order_nos"] == ["P6027-000001-001", "P-2"]


def test_two_active_rm_rows_for_one_colour():
    same = run([rm_row(1, "RED", 10, order_no="C-1"), rm_row(1, "RED", 15, order_no="C-2")],
               [fg_row(1, "RED", "S", 25)])
    assert same["status"] == "PASS" and "SEVERAL_COLOUR_ORDERS" in codes(same)
    assert same["order_plans"][0]["colours"][0]["rm_quantity"] == 25
    conflict = run([rm_row(1, "RED", 10), rm_row(1, "RED", 15, etd=date(2027, 2, 1))], [fg_row(1, "RED", "S", 25)])
    assert codes(conflict, "errors") == ["CONFLICTING_COLOUR_ORDERS"]


@pytest.mark.parametrize("qty", ["abc", 5.5, -3])
def test_invalid_fg_quantity_is_an_error_and_the_row_is_not_used(qty):
    report = run([rm_row(1, "RED", 10)], [fg_row(1, "RED", "S", qty), fg_row(1, "RED", "M", 10)])
    assert codes(report, "errors") == ["INVALID_NUMBER"]
    assert report["errors"][0]["row"] == 3 and report["errors"][0]["cell"] == "L3"
    assert [l["size"] for l in report["orders"]] == ["M"]


def test_numbers_and_dates_stored_as_text():
    report = run([rm_row("1", "RED", "1,200", etd="2027-01-10")], [fg_row("1", "RED", "S", "1,200")])
    assert report["status"] == "PASS"
    assert lines(report) == [("1", "60337N001A", "RED", "S", "2027-01-10", 1200)]
    assert report["comparison"]["same_quantity"] == 1


def test_missing_rm_delivery_date_is_an_error_and_the_lines_have_none():
    report = run([rm_row(1, "RED", 10, etd=None, etd_info=None)], [fg_row(1, "RED", "S", 10)])
    assert codes(report, "errors") == ["MISSING_DELIVERY_DATE"]
    assert report["orders"][0]["delivery_date"] is None


def test_the_detail_contracted_etd_is_used_and_a_different_order_info_etd_is_reported():
    report = run([rm_row(1, "RED", 10, etd=date(2027, 3, 1), etd_info=date(2027, 2, 1))],
                 [fg_row(1, "RED", "S", 10, etd=date(2027, 3, 1))])
    assert report["orders"][0]["delivery_date"] == "2027-03-01"
    assert codes(report) == ["ETD_COLUMNS_DIFFER"]


def test_zero_quantity_size_has_no_line():
    report = run([rm_row(1, "RED", 10)], [fg_row(1, "RED", "S", 0), fg_row(1, "RED", "M", 10)])
    assert [l["size"] for l in report["orders"]] == ["M"]


def test_size_that_excel_turned_into_a_date_is_an_error():
    report = run([rm_row(1, "RED", 10)], [fg_row(1, "RED", datetime(2027, 6, 8), 10), fg_row(1, "RED", "M", 10)])
    assert codes(report, "errors") == ["INVALID_SIZE"]


def test_sorted_by_date_style_order_plan_colour_code_and_size_code():
    report = run([rm_row(2, "NAVY", 4, code="69", etd=date(2027, 1, 1)), rm_row(2, "OFF WHITE", 2, code="01",
                                                                                  etd=date(2027, 1, 1)),
                  rm_row(1, "RED", 3, etd=date(2027, 2, 1))],
                 [fg_row(2, "NAVY", "L", 1, code="69"), fg_row(2, "NAVY", "XS", 1, code="69"),
                  fg_row(2, "NAVY", "3XL", 2, code="69"), fg_row(2, "OFF WHITE", "M", 2, code="01"),
                  fg_row(1, "RED", "S", 3)])
    assert [(l["order_plan_number"], l["colour"], l["size"]) for l in report["orders"]] == [
        ("2", "OFF WHITE", "M"), ("2", "NAVY", "XS"), ("2", "NAVY", "L"), ("2", "NAVY", "3XL"), ("1", "RED", "S")]


def test_not_answered_po_is_a_warning_and_its_lines_are_included():
    report = run([rm_row(1, "RED", 10)], [fg_row(1, "RED", "S", 10, answered="Not Answered")])
    assert report["status"] == "PASS" and "PO_NOT_ANSWERED" in codes(report)
    assert report["totals"]["lines"] == 1


def test_files_given_the_other_way_round_are_swapped():
    rm, fg = rm_book([rm_row(1, "RED", 10)]), fg_book([fg_row(1, "RED", "S", 10)])
    report = extract_orders(fg, rm, raw_material_name="fg.xls", finished_goods_name="rm.xlsx")
    assert report["files"] == {"raw_material": "rm.xlsx", "finished_goods": "fg.xls"}
    assert codes(report) == ["FILES_SWAPPED"] and report["totals"]["lines"] == 1


def test_wrong_files_and_missing_columns_raise_input_file_error():
    rm, fg = rm_book([rm_row(1, "RED", 10)]), fg_book([fg_row(1, "RED", "S", 10)])
    with pytest.raises(InputFileError, match="ExcelOut\\(PO\\)"):
        extract_orders(rm, rm, raw_material_name="a.xlsx", finished_goods_name="b.xlsx")
    no_size = fg_book([], headers=[h if h != "Size" else "Measure" for h in FG_HEADERS])
    with pytest.raises(InputFileError, match="'Size'"):
        extract_orders(rm, no_size)
    no_status = rm_book([], headers=[h if h != "Document Status" else "State" for h in RM_HEADERS])
    with pytest.raises(InputFileError, match="'Document Status'"):
        extract_orders(no_status, fg)
    with pytest.raises(InputFileError, match="Excel workbook"):
        extract_orders(b"not an excel file", fg)
    with pytest.raises(InputFileError, match="File not found"):
        extract_orders("does-not-exist.xlsx", fg)


def test_cli_writes_json_and_exit_codes(tmp_path, capsys):
    rm, fg = tmp_path / "rm.xlsx", tmp_path / "fg.xls"
    rm.write_bytes(rm_book([rm_row(1, "RED", 10)]))
    fg.write_bytes(fg_book([fg_row(1, "RED", "S", 10), fg_row(1, "BLACK", "S", 3)]))
    out = tmp_path / "out.json"
    assert main([str(rm), str(fg), "-o", str(out)]) == 0
    assert '"order_plan_number": "1"' in out.read_text(encoding="utf-8")
    assert "Status  : CHECK FAILED" in capsys.readouterr().out
    assert main([str(rm), str(fg), "--stdout", "-q", "--fail-on-check"]) == 2
    assert capsys.readouterr().out.lstrip().startswith("{")
    assert main([str(rm), str(tmp_path / "missing.xls"), "-q"]) == 1
