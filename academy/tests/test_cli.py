"""The command line: academy-so FILE [-o FILE | --stdout] [--fail-on-check]."""

import json
import subprocess
import sys

import pytest

from academy_so import __version__, cli
from academy_so.cli import main
from helpers import order, single


@pytest.fixture
def order_file(tmp_path):
    path = tmp_path / "orders.xlsx"
    path.write_bytes(order([single("SMALL", 10), single("LARGE", 5)]))
    return path


def read(path):
    return json.loads(path.read_text(encoding="utf-8"))


def test_writes_the_json_and_a_summary(order_file, tmp_path, capsys):
    out = tmp_path / "out" / "orders.json"
    assert main([str(order_file), "-o", str(out)]) == 0
    report = read(out)
    assert report["status"] == "PASS" and report["totals"]["quantity"] == 15
    printed = capsys.readouterr().out
    assert "Orders  : 2 lines, 15 of 15 units, 1 styles, 1 POs, 1 delivery date(s)" in printed
    assert "Status  : PASS" in printed and f"JSON    : {out}" in printed


def test_default_output_file(order_file, tmp_path, monkeypatch):
    monkeypatch.setattr(cli, "PROJECT_ROOT", tmp_path / "project")       # never the real academy/output folder
    monkeypatch.chdir(tmp_path)
    assert main([str(order_file), "-q"]) == 0
    assert (tmp_path / "output" / "orders_orders.json").is_file()


def test_default_output_file_in_the_project_folder_when_it_has_an_output_folder(order_file, tmp_path, monkeypatch):
    project, work = tmp_path / "project", tmp_path / "work"
    (project / "output").mkdir(parents=True)
    work.mkdir()
    monkeypatch.setattr(cli, "PROJECT_ROOT", project)
    monkeypatch.chdir(work)
    assert main([str(order_file), "-q"]) == 0
    assert (project / "output" / "orders_orders.json").is_file() and not (work / "output").exists()


def test_an_output_that_cannot_be_written_is_a_plain_error(order_file, tmp_path, capsys):
    assert main([str(order_file), "-o", str(tmp_path), "-q"]) == 1          # -o is a folder
    printed = capsys.readouterr().err
    assert printed.startswith(f"ERROR: cannot write {tmp_path}: ") and "Traceback" not in printed


def test_stdout_and_compact(order_file, capsys):
    assert main([str(order_file), "--stdout", "--compact"]) == 0
    captured = capsys.readouterr()
    assert json.loads(captured.out)["totals"]["lines"] == 2 and "\n  " not in captured.out
    assert "Status  : PASS" in captured.err


def test_quiet(order_file, capsys):
    assert main([str(order_file), "--stdout", "-q"]) == 0
    assert capsys.readouterr().err == ""


def test_fail_on_check(tmp_path, capsys):
    path = tmp_path / "bad.xlsx"
    path.write_bytes(order([single("SMALL", "abc")]))
    out = tmp_path / "x.json"
    assert main([str(path), "-o", str(out)]) == 0 and read(out)["status"] == "CHECK FAILED"
    assert main([str(path), "-o", str(out), "--fail-on-check"]) == 2
    assert "ERROR INVALID_NUMBER" in capsys.readouterr().out


def test_a_missing_file(tmp_path, capsys):
    assert main([str(tmp_path / "nope.xlsx"), "--stdout"]) == 1
    assert "ERROR: File not found" in capsys.readouterr().err


@pytest.mark.parametrize("argv", [[], ["orders.xlsx", "--nope"], ["EPIC", "GARMENTS.xlsx", "--fail-on-check"]])
def test_a_wrong_command_is_an_error_and_not_a_failed_check(argv, capsys):
    """Exit code 1: argparse's own 2 would say CHECK FAILED (a file name with spaces typed without quotes)."""
    with pytest.raises(SystemExit) as info:
        main(argv)
    assert info.value.code == 1 and "academy-so: error: " in capsys.readouterr().err


def test_version(capsys):
    with pytest.raises(SystemExit) as info:
        main(["--version"])
    assert info.value.code == 0 and __version__ in capsys.readouterr().out


def test_python_dash_m(order_file, tmp_path):
    out = tmp_path / "m.json"
    done = subprocess.run([sys.executable, "-m", "academy_so", str(order_file), "-o", str(out), "-q"],
                          capture_output=True, text=True)
    assert done.returncode == 0, done.stderr
    assert read(out)["status"] == "PASS"
