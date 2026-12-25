"""The three sample files (Oct Buy, then the PO files 2507 and 2506): the numbers the user's specification gives."""

from __future__ import annotations

import io
import json
from collections import Counter

import pytest
from python_calamine import CalamineWorkbook

from helpers import row_of, sizes
from kontoor_so import TabError, extract_orders, file_kind, month_tabs

CVC = ("201WAAL", "203WAAL", "206WAAL", "75201AA", "75204PP", "75932PP", "75951PP", "76201AA", "76204PP", "76932PP",
       "76951PP")


@pytest.fixture(scope="module")
def steps(files):
    """The reports after the master file, after PO file 2507 and after PO file 2506."""
    master, po_2507, po_2506 = files
    first = extract_orders(master, name="master.xlsx", tab="Oct Buy")
    second = extract_orders(po_2507, name="2507.xls", saved={"SO": first})
    return first, second, extract_orders(po_2506, name="2506.xls", saved={"SO": second})


def test_the_kind_of_each_file(files):
    assert [file_kind(data) for data in files] == ["master", "po", "po"]


def test_the_month_tab_must_be_chosen(files):
    assert month_tabs(files[0]) == [
        {"name": "Sep Buy", "title": "Carryover Buy - Sep (Season: Sum 27)", "styles": 40, "quantity": 115900},
        {"name": "Oct Buy", "title": "Carryover Buy - Oct (Season: Sum 27)", "styles": 36, "quantity": 209400}]
    with pytest.raises(TabError) as error:
        extract_orders(files[0])
    assert [tab["name"] for tab in error.value.tabs] == ["Sep Buy", "Oct Buy"]


def test_step_1_the_master_file(steps):
    report = steps[0]
    assert (report["status"], report["warnings"], report["not_used"]) == ("PASS", [], [])
    assert (len(report["orders"]), report["totals"]["quantity"]) == (36, 209400)
    assert {line["size"] for line in report["orders"]} == {None}
    assert Counter(line["delivery_date"] for line in report["orders"]) == {"2027-02-25": 23, "2027-03-11": 13}
    first = report["orders"][0]
    assert (first["style"], first["master_style"], first["colour"]) == ("201WAAL", "10201WAAL", None)
    by_style = {line["style"]: line for line in report["orders"]}
    assert (by_style["112324431"]["master_style"], by_style["MS70119"]["master_style"]) == ("112324431", "10MS70119")
    # the colour is the style, but for the exception styles; 71105BK has a CVC fabric but is no exception
    assert {line["style"] for line in report["orders"] if line["colour"] is None} == {*CVC, "75098AA", "75098AS"}
    assert by_style["71105BK"]["colour"] == "71105BK"


def test_step_2_the_first_po_file(steps):
    report = steps[1]
    assert (report["status"], report["not_used"], report["based_on"]) == ("PASS", [], "SO")
    assert (len(report["pos"]), sum(po["quantity"] for po in report["pos"])) == (13, 112900)
    assert {line["delivery_date"] for po in report["pos"] for line in po["lines"]} == {"2027-03-11"}
    assert (report["totals"]["sized_styles"], report["totals"]["unsized_styles"]) == (13, 23)
    before = {line["style"]: line for line in steps[0]["orders"]}
    waiting = [line for line in report["orders"] if line["size"] is None]
    assert waiting == [before[line["style"]] for line in waiting] and len(waiting) == 23      # the others stay as they are


def test_step_2_after_both_po_files(steps):
    report = steps[2]
    assert (report["status"], report["not_used"], report["warnings"]) == ("PASS", [], [])
    added = [po for po in report["pos"] if po["file"] == "2506.xls"]
    assert (len(added), sum(po["quantity"] for po in added)) == (23, 102100)
    totals = report["totals"]
    assert (totals["styles"], totals["sized_styles"], totals["quantity"], totals["pos"]) == (36, 36, 215000, 36)
    assert (totals["lines"], totals["master_quantity"], totals["difference"]) == (262, 209400, 5600)
    differ = {item["style"]: (item["master_quantity"], item["quantity"]) for item in report["styles"] if item["difference"]}
    assert differ == {"206WAAL": (1500, 3000), "76932PP": (4100, 8200)}
    assert None not in {line["size"] for line in report["orders"]}


def test_the_order_of_the_po_files_does_not_matter(files, steps):
    master, po_2507, po_2506 = files
    first = extract_orders(po_2506, saved={"SO": extract_orders(master, tab="Oct Buy")})
    assert extract_orders(po_2507, saved={"SO": first})["orders"] == steps[2]["orders"]


def test_every_size_against_an_independent_reading(files, steps):
    """The sizes read by their fixed columns (F, P, AV, BO), without this package."""
    expected: Counter = Counter()
    for data in files[1:]:
        book = CalamineWorkbook.from_filelike(io.BytesIO(data))
        for sheet in book.sheet_names:
            style, inside = "", False
            for row in book.get_sheet_by_name(sheet).to_python(skip_empty_area=False):
                if len(row) < 67:
                    continue
                if str(row[10]).startswith("Style : "):
                    style = str(row[10])[8:]
                if str(row[5]).startswith(("Color : ", "Total for Color")):
                    inside = str(row[5]).startswith("Color")
                elif inside and row[5]:
                    size = row[15] or row[5]
                    if style == "70127MW":
                        size = f"{str(row[15])[:2]}{'.5' if len(str(row[15])) == 3 else ''}/{row[5]}"
                    month, day, year = str(row[66]).split("/")
                    expected[(style, size, f"{year}-{month}-{day}")] += int(float(str(row[47]).replace(",", "")))
    found = Counter({(line["style"], line["size"], line["delivery_date"]): line["quantity"] for line in steps[2]["orders"]})
    assert found == expected and len(found) == 262


def test_the_three_size_patterns(steps):
    report = steps[2]
    assert list(sizes(report, "201WAAL")) == ["XXS", "XS", "S", "M", "L", "XL"]
    assert sizes(report, "201WAAL")["XL"] == 239 and row_of(report, "201WAAL")["colour_codes"] == ["A1367"]
    flannel = [line for line in report["orders"] if line["style"] == "75098AA"]
    assert [(line["size_group"], line["size"]) for line in flannel] == [
        ("REG", "S"), ("REG", "M"), ("REG", "L"), ("REG", "XL"), ("REG", "XXL"), ("TAL", "XLT"), ("TAL", "3XT"), ("BIG", "4X")]
    dress = sizes(report, "70127MW")
    assert len(dress) == 24 and list(dress)[:4] == ["14.5/32", "14.5/33", "15/32", "15/33"] and dress["18/36"] == 142
    assert sum(dress.values()) == row_of(report, "70127MW")["quantity"]


def test_sep_buy_is_not_touched_by_these_po_files(files):
    master, po_2507, _ = files
    sep, oct_ = (extract_orders(master, tab=tab) for tab in ("Sep Buy", "Oct Buy"))
    assert (len(sep["orders"]), sep["totals"]["quantity"]) == (40, 115900)
    assert extract_orders(po_2507, saved={"SEP": sep, "OCT": oct_})["based_on"] == "OCT"
    alone = extract_orders(po_2507, saved={"SEP": sep})                    # 32 styles are in both months
    assert alone["status"] == "CHECK FAILED" and alone["errors"][0]["code"] == "NO_MASTER"


def test_the_report_is_json(steps):
    for report in steps:
        assert json.loads(json.dumps(report, allow_nan=False)) == report
