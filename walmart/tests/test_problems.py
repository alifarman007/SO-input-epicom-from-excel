"""Problems: the real file's extraction is changed in memory, then the report is built again."""

import openpyxl
import pytest

from walmart_so import InputFileError, extract_orders
from walmart_so.aex import extract
from walmart_so.builder import build_report
from walmart_so.cli import main


@pytest.fixture
def changed(aex_file):
    """build(change) -> report of the real file after change(extraction)."""
    content = aex_file.read_bytes()

    def build(change):
        ex = extract(content)
        change(ex)
        return build_report("changed.xlsx", ex)
    return build


def codes(items):
    return [item["code"] for item in items]


def statuses(report):
    return {c["check"]: c["status"] for c in report["validation"]["checks"]}


def test_store_list_gives_more_packs_than_planned(changed):
    def one_pack_more(ex):
        store = ex.store_list[0]
        store.packs[next(iter(store.packs))] += 1
    report = changed(one_pack_more)
    assert report["status"] == "CHECK FAILED"
    assert codes(report["errors"]) == ["PLAN_MISMATCH"]
    assert report["totals"]["undated_quantity"] > 0          # kept, without a date
    assert {k: v for k, v in statuses(report).items() if v == "FAIL"} == {"a": "FAIL", "b": "FAIL", "e": "FAIL"}


def test_missing_repl_date(changed):
    report = changed(lambda ex: setattr(ex.repl_tables[1], "repl_date", None))
    assert codes(report["errors"]) == ["MISSING_REPL_DATE"]
    assert report["totals"]["undated_quantity"] == 55_488
    assert statuses(report)["e"] == "FAIL" and report["status"] == "CHECK FAILED"


def test_repl_total_row_disagrees(changed):
    report = changed(lambda ex: setattr(ex.repl_tables[0], "stated_qty", 1))
    assert [f["check"] for f in report["validation"]["failures"]] == ["d"]
    assert report["errors"] == [] and report["status"] == "CHECK FAILED"


def test_pack_of_two_items_is_not_dated(changed):
    def mix(ex):
        ex.is_tables[0].lines[0].style = ex.is_tables[1].lines[0].style
        ex.is_tables[0].lines[0].colour = ex.is_tables[1].lines[0].colour
    report = changed(mix)
    assert "MIXED_PACK" in codes(report["errors"])
    assert report["totals"]["quantity"] == 313_072          # no unit lost


def test_without_item_info_sizes_are_kept_and_flagged(changed):
    report = changed(lambda ex: setattr(ex, "item_info", None))
    assert statuses(report)["g"] == "NOT CHECKED" and report["status"] == "PASS"
    assert any(o["size"] == "LP(10/12) PLUS" for o in report["orders"])
    assert "SIZE_SPELLING" in codes(report["warnings"])


def test_not_an_excel_file(tmp_path):
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a workbook")
    with pytest.raises(InputFileError, match="not an .xlsx"):
        extract_orders(bad)
    assert main([str(bad)]) == 1


def test_missing_file(tmp_path):
    with pytest.raises(InputFileError, match="File not found"):
        extract_orders(tmp_path / "missing.xlsx")


def test_workbook_without_store_summary(tmp_path):
    wb = openpyxl.Workbook()
    wb.active["A1"] = "hello"
    path = tmp_path / "plain.xlsx"
    wb.save(path)
    with pytest.raises(InputFileError, match="Store Summary"):
        extract_orders(path)
