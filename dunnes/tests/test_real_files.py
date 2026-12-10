"""The worked example: Dunnes_order_commit_file.xlsx (style 2517200, POs 87804 GRP and 87808 ONL)."""

import json

from dunnes_so import extract_orders
from dunnes_so.cli import main
from helpers import lines

EXPECTED = [
    ("87804", "DENIM", "8", 274), ("87804", "DENIM", "10", 792), ("87804", "DENIM", "12", 884),
    ("87804", "DENIM", "14", 578), ("87804", "DENIM", "16", 396), ("87804", "DENIM", "18", 122),
    ("87804", "STONE", "8", 196), ("87804", "STONE", "10", 566), ("87804", "STONE", "12", 630),
    ("87804", "STONE", "14", 414), ("87804", "STONE", "16", 282), ("87804", "STONE", "18", 200),
    ("87808", "DENIM", "8", 40), ("87808", "DENIM", "10", 115), ("87808", "DENIM", "12", 130),
    ("87808", "DENIM", "14", 85), ("87808", "DENIM", "16", 60), ("87808", "DENIM", "18", 20),
    ("87808", "STONE", "8", 30), ("87808", "STONE", "10", 85), ("87808", "STONE", "12", 95),
    ("87808", "STONE", "14", 60), ("87808", "STONE", "16", 40), ("87808", "STONE", "18", 15),
]


def test_worked_example(order_file):
    report = extract_orders(order_file)
    assert report["status"] == "PASS"
    assert lines(report) == EXPECTED
    assert list(report["orders"][0]) == ["po", "style", "colour", "size", "delivery_date", "quantity"]
    assert {o["style"] for o in report["orders"]} == {"2517200"}
    assert {o["delivery_date"] for o in report["orders"]} == {None}
    assert report["totals"] == {"lines": 24, "quantity": 6109, "pos": 2}
    assert report["errors"] == [] and report["warnings"] == [] and report["skipped_sheets"] == []


def test_worked_example_checks(order_file):
    report = extract_orders(order_file)
    by_po = {v["po"]: v for v in report["validation"]["pos"]}
    assert by_po["87804"]["po_type"] == "GRP" and by_po["87808"]["po_type"] == "ONL"
    a, b, c, d, e = by_po["87804"]["checks"]
    assert (a["expected"], a["found"], a["row"]) == (5334, 5334, 33)
    assert (b["expected"], b["found"]) == (1967, 1967)
    assert (c["packs_checked"], d["packs_checked"]) == (2, 12)
    assert all(check["status"] == "PASS" for po in by_po.values() for check in po["checks"])
    assert by_po["87804"]["ignored_cells"] == [{"cell": "G34", "value": 310}]   # stray cell below Totals
    a, b, c, *_ = by_po["87808"]["checks"]
    assert (a["found"], b["found"], c["packs_checked"]) == (775, 155, 0)
    pos = {p["po"]: p for p in report["pos"]}
    assert [(c["colour"], c["quantity"]) for c in pos["87804"]["colours"]] == [("DENIM", 3046), ("STONE", 2288)]
    assert [(c["colour"], c["quantity"]) for c in pos["87808"]["colours"]] == [("DENIM", 450), ("STONE", 325)]


def test_bytes_input_same_result(order_file):
    from_path = extract_orders(order_file)
    from_bytes = extract_orders(order_file.read_bytes(), name="upload.xlsx")
    assert from_bytes["orders"] == from_path["orders"] and from_bytes["file"] == "upload.xlsx"


def test_breakdown_workbook_gives_same_orders(order_file, breakdown_file):
    """The reference workbook holds the same PO sheets plus summary sheets (two hidden)."""
    report = extract_orders(breakdown_file)
    assert report["status"] == "PASS"
    assert lines(report) == EXPECTED
    assert [s["sheet"] for s in report["skipped_sheets"]] == ["Chino Short", "Size Breakdown (2)", "Size Breakdown"]


def test_cli_writes_json(order_file, tmp_path, capsys):
    out = tmp_path / "result.json"
    assert main([str(order_file), "-o", str(out)]) == 0
    assert json.loads(out.read_text(encoding="utf-8"))["totals"]["quantity"] == 6109
    assert "PASS" in capsys.readouterr().out


def test_cli_stdout(order_file, capsys):
    assert main([str(order_file), "--stdout", "-q"]) == 0
    assert json.loads(capsys.readouterr().out)["status"] == "PASS"
