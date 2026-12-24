"""The command line: next-so FILE [-o FILE | --stdout] [--compact] [--fail-on-check] [-q] [--debug] [--version]."""

import json
import os
import subprocess
import sys
from pathlib import Path

import openpyxl
import pytest

from helpers import Delivery, Item, report_file, to_bytes
from next_so import __version__, cli, extract_orders, format_summary
from next_so.cli import main

SRC = Path(__file__).resolve().parents[1] / "src"


@pytest.fixture
def order(tmp_path):
    path = tmp_path / "NXTB1373244.xlsx"
    path.write_bytes(report_file([Item(355889, "PULL ON BROWN BG", [Delivery([10, 5])])]))
    return path


def test_writes_the_json_and_a_summary(order, tmp_path, capsys):
    out = tmp_path / "out" / "orders.json"
    assert main([str(order), "-o", str(out)]) == 0
    report = json.loads(out.read_text(encoding="utf-8"))
    assert (report["status"], report["totals"]["quantity"], report["file"]) == ("PASS", 15, "NXTB1373244.xlsx")
    printed = capsys.readouterr().out
    assert "Booking : NXTB1373244 (supplier D05273 NSL Bangladesh)\n" in printed
    assert "Orders  : 2 lines, 15 units, 1 styles, 1 POs, 1 deliveries, 1 colours, 1 delivery date(s)" in printed
    assert "Status  : PASS - Booking NXTB1373244: 2 order lines" in printed and f"JSON    : {out}" in printed


@pytest.mark.parametrize("total, shown", [(None, ""), (16, " (Totals: 25)")])
def test_the_summary_shows_the_totals_as_the_message_does(total, shown):
    """Not when the only difference is a delivery without a Total (it is not compared: NOT_CHECKED)."""
    report = extract_orders(report_file([Item(355889, "PULL ON BROWN BG", [Delivery([4, 5]), Delivery([10, 5], "KG2",
                                                                                                        total=total)])]))
    assert f"Orders  : 4 lines, 24 units{shown}, 1 styles" in format_summary(report)
    assert (f"24 units{shown}, 1 style," in report["message"]) and report["totals"]["file_quantity"] == (25 if total else 9)


def test_the_json_on_stdout(order, capsys):
    assert main([str(order), "--stdout", "--compact"]) == 0
    captured = capsys.readouterr()
    assert json.loads(captured.out)["orders"][0]["style"] == "355889-PULL ON BROWN BG"
    assert "\n" not in captured.out.strip() and "Status  : PASS" in captured.err      # the summary goes to stderr
    assert main([str(order), "--stdout", "-q"]) == 0
    captured = capsys.readouterr()
    assert captured.err == "" and json.loads(captured.out)["status"] == "PASS"


def test_the_default_output_file(order, tmp_path, monkeypatch, capsys):
    monkeypatch.chdir(tmp_path)
    monkeypatch.setattr(cli, "PROJECT_ROOT", tmp_path / "elsewhere")
    assert main([str(order), "-q"]) == 0
    assert json.loads((tmp_path / "output" / "NXTB1373244_orders.json").read_text(encoding="utf-8"))["status"] == "PASS"


def test_fail_on_check_and_a_missing_file(tmp_path, capsys):
    path = tmp_path / "bad.xlsx"
    path.write_bytes(report_file([Item(355889, "PULL ON BROWN BG", [Delivery([10, 5], total=99)])]))
    assert main([str(path), "--stdout", "-q"]) == 0
    assert main([str(path), "--stdout", "-q", "--fail-on-check"]) == 2
    assert main([str(tmp_path / "nope.xlsx"), "--stdout"]) == 1
    assert "ERROR: File not found" in capsys.readouterr().err


def test_not_a_next_report(tmp_path, capsys):
    book = openpyxl.Workbook()
    book.active.append(["Shipment", "Colorway"])
    path = tmp_path / "kiabi.xlsx"
    path.write_bytes(to_bytes(book))
    assert main([str(path), "--stdout"]) == 1
    error = capsys.readouterr().err
    assert error.startswith("ERROR: No sheet of 'kiabi.xlsx' is a Next Contract Confirmation Report") and "Traceback" not in error
    assert main([str(path), "--stdout", "--debug"]) == 1
    assert "Traceback" in capsys.readouterr().err


def test_the_json_cannot_be_written(order, tmp_path, capsys):
    assert main([str(order), "-o", str(tmp_path)]) == 1                  # a folder
    assert "ERROR: cannot write" in capsys.readouterr().err


def test_python_dash_m_and_version(order, capsys):
    env = {**os.environ, "PYTHONPATH": os.pathsep.join(filter(None, [str(SRC), os.environ.get("PYTHONPATH")]))}
    done = subprocess.run([sys.executable, "-m", "next_so", str(order), "--stdout", "-q"], capture_output=True, text=True,
                          encoding="utf-8", env=env)
    assert done.returncode == 0 and json.loads(done.stdout)["totals"]["quantity"] == 15, done.stderr
    with pytest.raises(SystemExit):
        main(["--version"])
    assert f"next-so {__version__}" in capsys.readouterr().out
