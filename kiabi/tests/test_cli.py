"""The command line: kiabi-so FILE [--style S] [-o FILE | --stdout] [--fail-on-check]."""

import json
import subprocess
import sys

import pytest

from helpers import DAY, colour, order_file
from kiabi_so import __version__
from kiabi_so.cli import main


@pytest.fixture
def order(tmp_path):
    path = tmp_path / "order.xlsx"
    path.write_bytes(order_file([("005", DAY, [colour("GREY", "34:10; 36:5")])]))
    return path


def test_writes_the_json_and_a_summary(order, tmp_path, capsys):
    out = tmp_path / "out" / "orders.json"
    assert main([str(order), "--style", "fks27sdbrod@EA1601", "-o", str(out)]) == 0
    report = json.loads(out.read_text(encoding="utf-8"))
    assert report["status"] == "PASS" and {o["style"] for o in report["orders"]} == {"FKS27SDBROD"}
    printed = capsys.readouterr().out
    assert "Style   : FKS27SDBROD\n" in printed and "2 lines, 15 units, 1 shipments" in printed and f"JSON    : {out}" in printed


def test_the_style_of_the_file_name(order, tmp_path, capsys):
    assert main([str(order), "--stdout"]) == 1
    assert "ERROR: Kiabi files do not have the style number in them" in capsys.readouterr().err
    named = order.rename(tmp_path / "FSW26PBAGGY.xlsx")
    assert main([str(named), "--stdout", "--compact"]) == 0
    captured = capsys.readouterr()
    assert json.loads(captured.out)["style"] == "FSW26PBAGGY"
    assert "Style   : FSW26PBAGGY (from the file name)" in captured.err


def test_fail_on_check_and_a_missing_file(tmp_path, capsys):
    path = tmp_path / "bad.xlsx"
    path.write_bytes(order_file([("005", None, [colour()])]))
    assert main([str(path), "--style", "ST1", "--stdout", "-q", "--fail-on-check"]) == 2
    assert main([str(tmp_path / "nope.xlsx"), "--style", "ST1", "--stdout"]) == 1
    assert "ERROR: File not found" in capsys.readouterr().err


def test_python_dash_m_and_version(order, capsys):
    done = subprocess.run([sys.executable, "-m", "kiabi_so", str(order), "--style", "ST1", "--stdout", "-q"],
                          capture_output=True, text=True, encoding="utf-8")
    assert done.returncode == 0 and json.loads(done.stdout)["totals"]["quantity"] == 15, done.stderr
    with pytest.raises(SystemExit):
        main(["--version"])
    assert __version__ in capsys.readouterr().out
