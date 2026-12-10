"""ASIN master data: which record is used, conflicts, incomplete records, files that cannot be used."""

import pytest

from so_builder import Item, MasterDataError, build_sales_orders, load_master
from helpers import A1, A2, A3, MASTER, codes, line, orders, write_commit, write_master

OLD, NEW = 1_700_000_000, 1_800_000_000      # file modification times


@pytest.mark.parametrize("newest", ["a.xlsx", "b.xlsx"])
def test_newest_master_file_wins(tmp_path, newest):
    masters = tmp_path / "masters"
    colours = {"a.xlsx": "Black", "b.xlsx": "Navy"}
    older = "b.xlsx" if newest == "a.xlsx" else "a.xlsx"
    write_master(masters, [(A1, "ST100", colours[newest], "M")], name=newest, mtime=NEW)
    write_master(masters, [(A1, "ST100", colours[older], "M"), (A2, "ST100", "Grey", "L")], name=older, mtime=OLD)
    report = build_sales_orders(write_commit(tmp_path, [line(A1, 5), line(A2, 1)]), master=masters)
    assert report["status"] == "PASS"
    assert {o[1:] for o in orders(report)} == {("ST100", colours[newest], "M", 5), ("ST100", "Grey", "L", 1)}
    assert [f["file"] for f in report["master"]["files"]] == [newest, older]
    assert [(w["code"], w["c_asin"], w["rows"], w["quantity"]) for w in report["warnings"]] == [
        ("MASTER_CONFLICT", A1, [3], 5)]
    assert older in report["warnings"][0]["message"]


def test_newest_wins_whatever_order_the_files_are_given(tmp_path):
    old = write_master(tmp_path / "m1", [(A1, "ST100", "Black", "M")], mtime=OLD)
    new = write_master(tmp_path / "m2", [(A1, "ST100", "Navy", "M")], mtime=NEW)
    for paths in ([old, new], [new, old]):
        assert load_master(paths).get(A1) == Item("ST100", "Navy", "M")


def test_last_row_wins_within_a_file(tmp_path):
    masters = tmp_path / "masters"
    write_master(masters, [(A1, "ST100", "Black", "M"), (A2, "ST100", "Black", "L"), (A1, "ST100", "Navy", "M"),
                           (A2, "ST100", "Black", "L")])                  # A2 twice with the same values
    report = build_sales_orders(write_commit(tmp_path, [line(A1, 5), line(A2, 1)]), master=masters)
    assert orders(report) == [("2027-01-05", "ST100", "Black", "L", 1), ("2027-01-05", "ST100", "Navy", "M", 5)]
    assert [(w["code"], w["c_asin"]) for w in report["warnings"]] == [("MASTER_CONFLICT", A1)]
    message = report["warnings"][0]["message"]
    assert "Used ST100 / Navy / M ('master.xlsx' sheet 'ASIN Data' row 4)" in message
    assert "ST100 / Black / M ('master.xlsx' sheet 'ASIN Data' row 2)" in message


def test_master_conflict_only_for_ordered_c_asins(tmp_path):
    masters = tmp_path / "masters"
    write_master(masters, [(A1, "ST100", "Black", "M"), (A1, "ST999", "Black", "M"), (A2, "ST100", "Black", "L"),
                           (A2, "ST100", "Navy", "L"), (A3, "ST100", "Navy", "S"), (A3, "ST100", "Grey", "S")])
    report = build_sales_orders(write_commit(tmp_path, [line(A1, 5), line(A2, 0)]), master=masters)  # A3 not in it
    assert [(w["code"], w["c_asin"], w["rows"], w["quantity"]) for w in report["warnings"]] == [
        ("MASTER_CONFLICT", A1, [3], 5)]
    assert report["status"] == "PASS"


def test_complete_record_beats_incomplete_one(tmp_path):
    masters = tmp_path / "masters"
    write_master(masters, [(A1, "ST100", "Black", "")], name="new.xlsx", mtime=NEW)        # newest, but no size
    write_master(masters, [(A1, "ST100", "Black", "M")], name="old.xlsx", mtime=OLD)
    write_master(masters, [(A2, "ST100", "Black", "L"), (A2, "ST100", "", "L")], name="other.xlsx",
                 mtime=OLD - 60)                                          # last row of A2 is incomplete
    report = build_sales_orders(write_commit(tmp_path, [line(A1, 5), line(A2, 1)]), master=masters)
    assert report["status"] == "PASS" and report["errors"] == [] and report["warnings"] == []
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 5), ("2027-01-05", "ST100", "Black", "L", 1)]


def test_hidden_master_sheet_ignored(tmp_path):
    masters = tmp_path / "masters"
    write_master(masters, [(A1, "ST100", "Black", "M")],
                 hidden_records=[(A1, "OLD1", "Red", "M"), ("B0HID00001", "OLD1", "Red", "S")])
    report = build_sales_orders(write_commit(tmp_path, [line(A1, 5), line("B0HID00001", 2)]), master=masters)
    assert orders(report) == [("2027-01-05", "ST100", "Black", "M", 5)]
    assert codes(report["errors"]) == ["C_ASIN_NOT_FOUND"] and report["warnings"] == []
    assert [(f["file"], f["sheets"]) for f in report["master"]["files"]] == [("master.xlsx", ["ASIN Data"])]


def test_master_file_without_the_columns_is_not_used(tmp_path):
    masters = tmp_path / "masters"
    write_master(masters, MASTER, pivot=True)        # 'Sheet1' pivot summary + 'ASIN Data', like the real file
    write_master(masters, [[A1, "ST100", "Navy"]], name="no size.xlsx", header=["C-ASIN", "Model number", "Color Name"])
    write_master(masters, [], name="hidden.xlsx", sheet="Notes", header=["Notes"],
                 hidden_records=[(A1, "ST100", "Navy", "M")])        # its only master sheet is hidden
    write_master(masters / "archive", [(A1, "ST100", "Navy", "M")])   # sub-folders are not read
    (masters / "~$master.xlsx").write_bytes(b"\x00" * 165)            # Excel's lock file while the master is open
    (masters / "notes.txt").write_text("not a master", encoding="utf-8")
    report = build_sales_orders(write_commit(tmp_path, [line(A1, 5)]), master=masters)
    assert report["status"] == "PASS" and orders(report) == [("2027-01-05", "ST100", "Black", "M", 5)]
    not_used = {w["message"].split("'")[1]: w for w in report["warnings"]}
    assert sorted(not_used) == ["hidden.xlsx", "no size.xlsx"]
    assert set(codes(report["warnings"])) == {"MASTER_FILE_NOT_USED"}
    assert "has no Size column" in not_used["no size.xlsx"]["message"]
    assert [(f["file"], f["sheets"]) for f in report["master"]["files"]] == [("master.xlsx", ["ASIN Data"])]


def test_no_usable_master_data(tmp_path):
    empty = tmp_path / "empty"
    empty.mkdir()
    with pytest.raises(MasterDataError, match="No master data file"):
        load_master(empty)
    with pytest.raises(MasterDataError):
        build_sales_orders(write_commit(tmp_path, [line(A1, 5)]), master=empty)

    junk = tmp_path / "junk"
    junk.mkdir()
    (junk / "~$master.xlsx").write_bytes(b"Excel lock file")
    (junk / "notes.txt").write_text("not a master", encoding="utf-8")
    with pytest.raises(MasterDataError):
        load_master(junk)

    with pytest.raises(MasterDataError, match="not found"):
        load_master(tmp_path / "missing")

    unusable = tmp_path / "unusable"
    write_master(unusable, [[A1, "ST100"]], header=["C-ASIN", "Model number"])
    with pytest.raises(MasterDataError, match="master.xlsx"):
        load_master(unusable)

    broken = tmp_path / "broken"
    write_master(broken, MASTER)
    (broken / "copy.xlsx").write_text("not a workbook", encoding="utf-8")   # cannot be opened at all
    with pytest.raises(MasterDataError, match="copy.xlsx"):
        load_master(broken)


def test_master_loaded_once_and_reused(tmp_path):
    masters = tmp_path / "masters"
    write_master(masters, MASTER)
    master = load_master(masters)
    assert len(master) == 4 and master.get("B0NOTHERE1") is None
    assert master.get(A1) == Item("ST100", "Black", "M") and master.get("B0AAA00004") == Item("ST200", "Khaki", "30")
    commit = write_commit(tmp_path, [line(A1, 5), line("B0XXX00001", 1)])
    first, second = build_sales_orders(commit, master=master), build_sales_orders(commit, master=master)
    assert first["orders"] == second["orders"] and first["errors"] == second["errors"]
    assert build_sales_orders(commit, master=[masters / "master.xlsx"])["orders"] == first["orders"]
