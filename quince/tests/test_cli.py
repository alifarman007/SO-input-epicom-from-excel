"""The command line: quince-so FILE [--ratio SIZE=PCT,...] [--ratio-file FILE.json] [-o FILE | --stdout]
[--fail-on-check]. Exit codes: 0 done, 1 error (file or size ratio), 2 CHECK FAILED with --fail-on-check."""

import json
import subprocess
import sys

import pytest

from helpers import IMAGE_RATIO, data_row, forecast, pair, titles
from quince_so import __version__
from quince_so.cli import main

RATIO = "XS=10.3,S=29.5,M=32.2,L=19.5,XL=8.5,XXL=0,XXXL=0"         # the mail, as typed on the command line
WHITE = [("XS", 222), ("S", 636), ("M", 695), ("L", 421), ("XL", 183)]


@pytest.fixture
def forecast_file(tmp_path):
    """W-1 White 2,157 and W-2 Black 103 (100 + 3 Open POs) units: 2,260 in all."""
    path = tmp_path / "forecast.xlsx"
    path.write_bytes(forecast(pair("W-1", "White", 2157) + pair("W-2", "Black", 100, 3)))
    return path


def read(path):
    return json.loads(path.read_text(encoding="utf-8"))


def sizes(report, style):
    return [(line["size"], line["quantity"]) for line in report["orders"] if line["style"] == style]


def test_ratio_writes_the_json_and_a_summary(forecast_file, tmp_path, capsys):
    out = tmp_path / "out" / "orders.json"                         # the folder is made
    assert main([str(forecast_file), "--ratio", RATIO, "-o", str(out)]) == 0
    report = read(out)
    assert report["status"] == "PASS" and report["size_ratio"] == {"*": IMAGE_RATIO}
    assert sizes(report, "W-1") == WHITE
    assert sizes(report, "W-2") == [("XS", 11), ("S", 30), ("M", 33), ("L", 20), ("XL", 9)]
    printed = capsys.readouterr().out
    assert "Units   : May 27 (Units) (column L): 2,260  [not used: Apr 27 (Units) 0]" in printed
    assert "Date    : Export Date 1/12/2026 -> 2026-12-01 (day/month/year)" in printed
    assert "Orders  : 10 lines, 2,260 of 2,260 units, 2 styles" in printed
    assert "Status  : PASS" in printed and f"JSON    : {out}" in printed


def test_fail_on_check_exit_codes(forecast_file, tmp_path, capsys):
    out = tmp_path / "x.json"
    assert main([str(forecast_file), "-o", str(out)]) == 0                         # no ratio: written, CHECK FAILED
    assert read(out)["status"] == "CHECK FAILED" and read(out)["orders"] == []
    assert main([str(forecast_file), "-o", str(out), "--fail-on-check"]) == 2
    assert main([str(forecast_file), "-o", str(out), "--fail-on-check", "--ratio", RATIO]) == 0
    printed = capsys.readouterr().out
    assert "Status  : CHECK FAILED" in printed and "  ERROR SIZE_RATIO_MISSING: " in printed


def test_stdout(forecast_file, capsys):
    assert main([str(forecast_file), "--ratio", RATIO, "--stdout", "-q"]) == 0
    captured = capsys.readouterr()
    assert json.loads(captured.out)["totals"]["lines"] == 10 and captured.err == ""
    assert main([str(forecast_file), "--ratio", RATIO, "--stdout", "--compact"]) == 0
    captured = capsys.readouterr()
    assert captured.out.count("\n") == 1 and json.loads(captured.out)["status"] == "PASS"
    assert "Status  : PASS" in captured.err                                          # the summary goes to stderr


def test_ratio_file(forecast_file, tmp_path):
    ratios = tmp_path / "ratios.json"
    ratios.write_text(json.dumps({"w-1": {"S": 50, "M": 50}, "*": IMAGE_RATIO}), encoding="utf-8-sig")  # with a BOM
    out = tmp_path / "out.json"
    assert main([str(forecast_file), "--ratio-file", str(ratios), "-o", str(out), "-q"]) == 0
    report = read(out)
    assert sizes(report, "W-1") == [("S", 1079), ("M", 1078)]
    assert [size for size, _ in sizes(report, "W-2")] == ["XS", "S", "M", "L", "XL"]
    # --ratio sets "*" and keeps the styles of the file
    assert main([str(forecast_file), "--ratio-file", str(ratios), "--ratio", "L=100", "-o", str(out), "-q"]) == 0
    report = read(out)
    assert sizes(report, "W-1") == [("S", 1079), ("M", 1078)] and sizes(report, "W-2") == [("L", 103)]
    assert report["size_ratio"] == {"w-1": {"S": 50, "M": 50}, "*": {"L": 100}}


@pytest.mark.parametrize("ratio", [
    "", " , ", "XS10,S=90", "=10,S=90", "S=50,M=40", "S=abc,M=100", "S=10,3,M=89,7", "S=50;M=50", "S=50,s=50",
    "S=-10,M=110", "S=0,M=0",
])
def test_a_bad_ratio_is_an_error(forecast_file, tmp_path, capsys, ratio):
    out = tmp_path / "out.json"
    assert main([str(forecast_file), "--ratio", ratio, "-o", str(out)]) == 1
    assert not out.exists() and capsys.readouterr().err.startswith("ERROR: ")


def test_a_size_given_twice_in_the_ratio_is_an_error(forecast_file, tmp_path):
    out = tmp_path / "out.json"
    assert main([str(forecast_file), "--ratio", "S=10,M=60,S=40", "-o", str(out)]) == 1
    assert not out.exists()


def test_a_bad_ratio_file_is_an_error(forecast_file, tmp_path, capsys):
    bad_json, a_list, not_100 = tmp_path / "bad.json", tmp_path / "list.json", tmp_path / "not100.json"
    bad_json.write_text("{'*': {'S': 100}}", encoding="utf-8")
    a_list.write_text('[{"S": 100}]', encoding="utf-8")
    not_100.write_text('{"*": {"S": 60, "M": 30}}', encoding="utf-8")
    out = tmp_path / "out.json"
    for path in (tmp_path / "missing.json", bad_json, a_list, not_100):
        assert main([str(forecast_file), "--ratio-file", str(path), "-o", str(out)]) == 1
    assert not out.exists()
    err = capsys.readouterr().err
    assert "cannot read" in err and "is not valid JSON" in err and "must hold an object" in err
    assert "adds up to 90%, not 100%" in err


def test_a_file_that_cannot_be_read_is_an_error(tmp_path, capsys):
    assert main([str(tmp_path / "missing.xlsx"), "--ratio", RATIO]) == 1
    text = tmp_path / "notes.xlsx"
    text.write_text("hello", encoding="utf-8")
    assert main([str(text), "--ratio", RATIO, "--fail-on-check"]) == 1
    err = capsys.readouterr().err
    assert "ERROR: File not found" in err and "as an Excel workbook" in err


def test_default_output_file(forecast_file, tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    (tmp_path / "output").mkdir()
    assert main([str(forecast_file), "--ratio", RATIO, "-q"]) == 0
    assert read(tmp_path / "output" / "forecast_orders.json")["totals"]["quantity"] == 2260


def test_summary_lists_errors_and_warnings(tmp_path, capsys):
    path = tmp_path / "f.xlsx"
    path.write_bytes(forecast(pair("W-1", "Red", 10) + pair("W-1", "Red", 10), top=titles("TBC")))
    assert main([str(path), "--ratio", "S=50,M=50", "-o", str(tmp_path / "o.json")]) == 0
    printed = capsys.readouterr().out
    assert "Date    : Export Date TBC -> none" in printed
    assert "  ERROR INVALID_DATE: The Export Date (the delivery date) is 'TBC', not a date" in printed
    assert "  WARNING DUPLICATE_ROW (x2, first shown): Row 10: " in printed


def test_summary_shows_at_most_15_errors(tmp_path, capsys):
    path = tmp_path / "f.xlsx"
    path.write_bytes(forecast([data_row(f"W-{i}", "Red", "x") for i in range(20)]))
    assert main([str(path), "--ratio", "S=50,M=50", "-o", str(tmp_path / "o.json")]) == 0
    printed = capsys.readouterr().out
    assert printed.count("  ERROR INVALID_NUMBER: ") == 15 and "  ... more errors (see the JSON)" in printed


def test_version(capsys):
    with pytest.raises(SystemExit) as exit_info:
        main(["--version"])
    assert exit_info.value.code == 0 and capsys.readouterr().out.strip() == f"quince-so {__version__}"


def test_python_dash_m(forecast_file):
    done = subprocess.run([sys.executable, "-m", "quince_so", str(forecast_file), "--ratio", RATIO, "--stdout", "-q"],
                          capture_output=True, text=True, encoding="utf-8", timeout=120)
    assert done.returncode == 0, done.stderr
    assert json.loads(done.stdout)["totals"]["quantity"] == 2260


def test_the_sample_with_the_ratio_of_the_mail(sample_file, tmp_path, capsys):
    out = tmp_path / "sample.json"
    assert main([str(sample_file), "--ratio", RATIO, "-o", str(out), "--fail-on-check"]) == 0
    report = read(out)
    assert (report["status"], report["totals"]["lines"], report["totals"]["quantity"]) == ("PASS", 330, 90_388)
    assert "Orders  : 330 lines, 90,388 of 90,388 units, 13 styles" in capsys.readouterr().out
    assert main([str(sample_file), "-o", str(out), "--fail-on-check", "-q"]) == 2      # no ratio yet


def test_a_ratio_file_with_a_key_twice_or_nested_too_deep_is_an_error(forecast_file, tmp_path, capsys):
    twice, deep = tmp_path / "twice.json", tmp_path / "deep.json"
    twice.write_text('{"*": {"S": 60, "M": 40, "S": 0}}', encoding="utf-8")
    deep.write_text('{"*": ' + "[" * 5000 + "]" * 5000 + "}", encoding="utf-8")
    out = tmp_path / "out.json"
    for path in (twice, deep):
        assert main([str(forecast_file), "--ratio-file", str(path), "-o", str(out)]) == 1
    assert not out.exists()
    err = capsys.readouterr().err
    assert 'has "S" twice in the same object' in err and "nested too deep" in err
    assert "Traceback" not in err and "unexpected" not in err
