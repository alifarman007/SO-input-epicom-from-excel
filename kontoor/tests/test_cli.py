"""The command line."""

from __future__ import annotations

import json

from helpers import FEB, buy, master, po_file, po_tab
from kontoor_so.cli import main


def write(tmp_path):
    first, second = tmp_path / "master.xlsx", tmp_path / "po.xlsx"
    first.write_bytes(master([buy("10A1", 100)], Sep=[buy("10A1", 5, FEB)]))
    second.write_bytes(po_file(po_tab("PO1", [("S", "", 60), ("M", "", 50)], style="A1")))
    return first, second


def test_master_then_po_file(tmp_path, capsys):
    first, second = write(tmp_path)
    out = tmp_path / "so.json"
    assert main([str(first), str(second), "--tab", "Oct Buy", "-o", str(out)]) == 0
    report = json.loads(out.read_text(encoding="utf-8"))
    assert [(line["size"], line["quantity"]) for line in report["orders"]] == [("S", 60), ("M", 50)]
    assert "DIFFERS A1: master 100, POs 110 (+10)" in capsys.readouterr().out


def test_the_tab_must_be_named(tmp_path, capsys):
    first, _ = write(tmp_path)
    assert main([str(first)]) == 1
    error = capsys.readouterr().err
    assert "choose one" in error and '--tab "Sep Buy"  (1 styles, 5 pcs)' in error


def test_a_po_file_alone_fails_the_check(tmp_path, capsys):
    _, second = write(tmp_path)
    assert main([str(second), "--stdout", "--fail-on-check", "-q"]) == 2
    assert json.loads(capsys.readouterr().out)["errors"][0]["code"] == "NO_MASTER"


def test_a_missing_file(tmp_path, capsys):
    assert main([str(tmp_path / "no.xlsx")]) == 1
    assert "File not found" in capsys.readouterr().err
