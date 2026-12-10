"""The real Order Commit file with the ASIN master data in data/masters (skipped when they are not there).

Calls build_sales_orders directly: nothing is written into output/.
"""

import pytest

from so_builder import build_sales_orders, size_key


@pytest.fixture(scope="module")
def report(real_files):
    order_file, masters = real_files
    return build_sales_orders(order_file, master=masters)


def test_real_commit_file(report):
    assert report["status"] == "PASS", report["message"]
    assert report["totals"] == {"lines": 10_234, "quantity": 849_163, "styles": 55, "delivery_dates": 21}
    assert report["errors"] == [] and report["warnings"] == []
    v = report["validation"]
    assert (v["status"], v["expected"], v["found"]) == ("PASS", 849_163, 849_163)
    assert (v["sheet"], v["header_row"]) == ("Vendor Central Excel Output", 2)
    assert v["commit_rows"] == v["rows_used"] + v["zero_quantity_rows"] and v["rows_with_errors"] == 0
    assert all(f["sheets"] == ["ASIN Data"] for f in report["master"]["files"])   # 'Sheet1' pivot not read


def test_real_orders_sorted_and_unique(report):
    keys = [(o["delivery_date"], o["style"], o["colour"], size_key(o["size"])) for o in report["orders"]]
    assert keys == sorted(keys)
    assert len({(o["delivery_date"], o["style"], o["colour"], o["size"]) for o in report["orders"]}) == len(keys)
    assert all(o["quantity"] > 0 for o in report["orders"])
