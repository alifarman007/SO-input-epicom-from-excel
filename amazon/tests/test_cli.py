"""Command line: so-builder ORDER_FILE [-o FILE] [--master PATH] [--stdout] [--compact] [--fail-on-check] [-q]."""

import json

from so_builder import cli
from so_builder.cli import main
from helpers import A1, MASTER, line, write_commit, write_master


def make_files(tmp_path, rows=None):
    masters = tmp_path / "masters"
    write_master(masters, MASTER)
    return write_commit(tmp_path, rows or [line(A1, 5)]), masters


def test_cli_writes_json(tmp_path, capsys):
    commit, masters = make_files(tmp_path, [line(A1, 5), line("B0EXT00001", 2)])
    extra = write_master(tmp_path / "extra", [("B0EXT00001", "ST300", "Grey", "XL")], name="extra.xlsx")
    out = tmp_path / "result" / "orders.json"
    assert main([str(commit), "-o", str(out), "--master", str(masters), "--master", str(extra)]) == 0
    report = json.loads(out.read_text(encoding="utf-8"))
    assert report["status"] == "PASS" and report["totals"]["quantity"] == 7
    assert "PASS" in capsys.readouterr().out


def test_cli_stdout(tmp_path, capsys):
    commit, masters = make_files(tmp_path)
    assert main([str(commit), "--master", str(masters), "--stdout", "--compact"]) == 0
    captured = capsys.readouterr()
    assert captured.out.count("\n") == 1 and json.loads(captured.out)["totals"]["quantity"] == 5
    assert "Status  : PASS" in captured.err                      # with --stdout the summary goes to stderr
    assert main([str(commit), "--master", str(masters), "--stdout", "-q"]) == 0
    captured = capsys.readouterr()
    assert json.loads(captured.out)["status"] == "PASS" and captured.err == ""
    assert not list(tmp_path.rglob("*.json"))                    # nothing written


def test_cli_exit_codes(tmp_path, capsys):
    commit, masters = make_files(tmp_path, [line(A1, 5), line("B0XXX00001", 3)])
    out = str(tmp_path / "x.json")
    assert main([str(commit), "-o", out, "--master", str(masters)]) == 0
    assert main([str(commit), "-o", out, "--master", str(masters), "--fail-on-check"]) == 2
    assert "CHECK FAILED" in capsys.readouterr().out
    assert main([str(tmp_path / "missing.xlsx"), "--master", str(masters)]) == 1
    assert "File not found" in capsys.readouterr().err
    assert main([str(commit), "--master", str(tmp_path / "no masters"), "--debug"]) == 1
    assert "Master data not found" in capsys.readouterr().err


def test_cli_default_output_file(tmp_path, monkeypatch):
    commit, masters = make_files(tmp_path)
    monkeypatch.setattr(cli, "PROJECT_ROOT", tmp_path / "no project")   # never the real project's output/
    monkeypatch.chdir(tmp_path)
    (tmp_path / "output").mkdir()
    assert main([str(commit), "--master", str(masters), "-q"]) == 0
    report = json.loads((tmp_path / "output" / "commit_orders.json").read_text(encoding="utf-8"))
    assert report["status"] == "PASS"
