"""The real sample exports of 2026-12-10 (RM report 13:23:45 and FG list (97))."""

import re
from collections import Counter

from uniqlo_so import extract_orders


def by_code(report, kind="warnings"):
    return Counter(issue["code"] for issue in report[kind])


def test_totals_and_status(real_report):
    report = real_report
    assert report["status"] == "PASS" and report["errors"] == []
    assert report["totals"] == {"lines": 1821, "quantity": 1_178_502, "order_plans": 127, "styles": 73,
                                "delivery_dates": 52}
    assert report["sources"]["raw_material"]["cancelled_rows"] == 38
    assert report["sources"]["finished_goods"]["cancelled_rows"] == 103
    comparison = report["comparison"]
    assert (comparison["colours"], comparison["same_quantity"], comparison["order_plans_with_other_etd"]) == \
           (314, 130, 23)
    assert (comparison["rm_quantity"], comparison["fg_quantity"]) == (1_184_878, 1_178_502)
    no_fg, not_in_rm = report["unmatched"]["no_fg_po"], report["unmatched"]["not_in_rm"]
    assert (len(no_fg), sum(p["rm_quantity"] for p in no_fg)) == (38, 431_107)
    assert (len(not_in_rm), sum(p["fg_quantity"] for p in not_in_rm)) == (39, 191_952)
    assert by_code(report) == {"QTY_DIFFERS": 84, "ETD_DIFFERS": 23, "PO_NOT_ANSWERED": 2, "NO_FG_PO": 1,
                               "NOT_IN_RM": 1}


def test_every_line_is_complete_and_unique(real_report):
    seen = set()
    for line in real_report["orders"]:
        assert list(line) == ["order_plan_number", "style", "colour", "size", "delivery_date", "quantity"]
        assert line["order_plan_number"].isdigit() and line["style"] and line["colour"] and line["size"]
        assert re.fullmatch(r"\d{4}-\d{2}-\d{2}", line["delivery_date"])
        assert isinstance(line["quantity"], int) and line["quantity"] > 0
        key = (line["order_plan_number"], line["colour"], line["size"])
        assert key not in seen
        seen.add(key)
    assert sum(p["quantity"] for p in real_report["order_plans"]) == real_report["totals"]["quantity"]


def test_fg_sizes_with_rm_date(real_report):
    got = [(l["size"], l["quantity"], l["delivery_date"], l["style"]) for l in real_report["orders"]
           if l["order_plan_number"] == "103184768" and l["colour"] == "DARK GRAY"]
    assert got == [(s, q, "2027-02-20", "60337N031B") for s, q in
                   (("XS", 60), ("S", 1748), ("M", 2838), ("L", 2902), ("XL", 2244), ("XXL", 96), ("3XL", 96))]


def test_cancelled_order_is_not_counted(real_report):
    plan = next(p for p in real_report["order_plans"] if p["order_plan_number"] == "102902185")
    assert plan["rm_order_nos"] == ["C6527-363663-002"]          # -001 is the cancelled one
    assert [(c["colour"], c["quantity"], c["rm_quantity"]) for c in plan["colours"]] == [
        ("BROWN", 138, 138), ("BLUE", 162, 162)]


def test_rm_delivery_date_is_used_when_the_fg_po_differs(real_report):
    dates = {l["delivery_date"] for l in real_report["orders"] if l["order_plan_number"] == "102902184"}
    assert dates == {"2026-12-16"}                                 # the FG PO says 2027-01-02
    (warning,) = [w for w in real_report["warnings"]
                  if w["code"] == "ETD_DIFFERS" and w["order_plan_number"] == "102902184"]
    assert "2027-01-02" in warning["message"]


def test_bytes_and_swapped_files_give_the_same_orders(real_files, real_report):
    rm, fg = real_files
    from_bytes = extract_orders(rm.read_bytes(), fg.read_bytes(), raw_material_name=rm.name,
                                finished_goods_name=fg.name)
    assert from_bytes["orders"] == real_report["orders"]
    swapped = extract_orders(fg, rm)
    assert swapped["orders"] == real_report["orders"]
    assert by_code(swapped)["FILES_SWAPPED"] == 1
