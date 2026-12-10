"""FL 3250 CORE DENIM SHORT: Store IS (2 in-store dates), Store REPL (3 dates), Online REPL (1 date)."""

import json

import pytest

from walmart_so import extract_orders, size_key
from walmart_so.cli import main

# The Type table at the bottom of the Store Summary, and the Online Summary total.
BY_SOURCE_AND_DATE = {
    ("STORE_IS", "2027-03-15"): 256, ("STORE_IS", "2027-03-29"): 81_792,
    ("STORE_REPL", "2027-03-29"): 127_464, ("STORE_REPL", "2027-04-26"): 55_488, ("STORE_REPL", "2027-05-24"): 45_672,
    ("ONLINE_REPL", "2027-03-29"): 2_400,
}


@pytest.fixture(scope="module")
def report(aex_file):
    return extract_orders(aex_file)


def test_real_file_passes(report):
    assert report["status"] == "PASS", report["message"]
    assert report["errors"] == []
    assert [(c["check"], c["status"]) for c in report["validation"]["checks"]] == [
        (letter, "PASS") for letter in "abcdefg"]
    assert report["totals"] == {"lines": 283, "quantity": 313_072, "styles": 16, "delivery_dates": 4,
                                "undated_quantity": 0}
    assert [w["code"] for w in report["warnings"]] == ["SIZE_RENAMED", "SIZE_RENAMED"]
    assert (report["fineline"], report["fineline_description"]) == ("3250", "3250- CORE DENIM SHORT")


def test_units_per_source_and_date(report):
    found = {(s["source"], d["delivery_date"]): d["quantity"] for s in report["sources"] for d in s["delivery_dates"]}
    assert found == BY_SOURCE_AND_DATE


def test_order_lines(report):
    assert list(report["orders"][0]) == ["source", "style", "colour", "size", "delivery_date", "quantity"]
    keys = [(o["source"], o["delivery_date"], o["style"], o["colour"], o["size"]) for o in report["orders"]]
    assert len(set(keys)) == len(keys)
    rank = {"STORE_IS": 0, "STORE_REPL": 1, "ONLINE_REPL": 2}
    assert keys == sorted(keys, key=lambda k: (rank[k[0]], k[1], k[2], k[3], size_key(k[4])))
    assert all(o["quantity"] > 0 and o["delivery_date"] for o in report["orders"])
    assert not any(o["size"].startswith(("LP(", "XLP(")) for o in report["orders"])


def test_plus_sizes_ship_with_their_base_pack(report):
    """Each IS pack holds HQ272801A (6 sizes) + HQ272801AP (2 plus sizes): both get the pack's dates."""
    plus = {(o["delivery_date"], o["size"]): o["quantity"] for o in report["orders"]
            if o["source"] == "STORE_IS" and o["style"] == "HQ272801AP"}
    assert plus == {("2027-03-15", "L(10/12) PLUS"): 4, ("2027-03-15", "XL(14/16) PLUS"): 4,
                    ("2027-03-29", "L(10/12) PLUS"): 1278, ("2027-03-29", "XL(14/16) PLUS"): 1278}


def test_bytes_input_same_result(aex_file, report):
    again = extract_orders(aex_file.read_bytes(), name="upload.xlsx")
    assert again["orders"] == report["orders"] and again["file"] == "upload.xlsx"


def test_cli_writes_json(aex_file, tmp_path, capsys):
    out = tmp_path / "result.json"
    assert main([str(aex_file), "-o", str(out), "--fail-on-check"]) == 0
    assert json.loads(out.read_text(encoding="utf-8"))["totals"]["quantity"] == 313_072
    assert "PASS" in capsys.readouterr().out


def test_cli_stdout(aex_file, capsys):
    assert main([str(aex_file), "--stdout", "-q"]) == 0
    assert json.loads(capsys.readouterr().out)["status"] == "PASS"
