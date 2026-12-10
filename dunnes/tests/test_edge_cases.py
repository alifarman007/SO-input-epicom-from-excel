"""Edge cases from the spec, on small generated workbooks."""

import time
from datetime import datetime

import pytest

from dunnes_so import InputFileError, extract_orders
from dunnes_so.cli import main
from helpers import (HEADER, SIZES, add_po_sheet, add_sku_sheet, codes, failed_checks, lines, new_workbook,
                     ratio_pack, save, solid_packs)

DENIM_SOLID = solid_packs(["AG", "AB", "AC", "AD", "AE", "AF"], "DENIM", 2, [87, 296, 342, 189, 148, 11])


def build(tmp_path, *po_sheets, sku=True, **sku_args):
    wb = new_workbook()
    for name, blocks, kwargs in po_sheets:
        add_po_sheet(wb, name, blocks, **kwargs)
    if sku:
        add_sku_sheet(wb, **sku_args)
    return extract_orders(save(wb, tmp_path))


def test_ratio_and_solid_added_per_size(tmp_path):
    report = build(tmp_path, ("100 GRP", [ratio_pack("AA", "DENIM", [1, 2, 2, 2, 1, 1], 100), DENIM_SOLID], {}))
    assert report["status"] == "PASS"
    assert [q for *_, q in lines(report)] == [274, 792, 884, 578, 396, 122]


def test_two_ratio_packs_same_colour_different_ratios(tmp_path):
    report = build(tmp_path, ("100 GRP", [ratio_pack("AA", "DENIM", [1, 2, 2, 2, 1, 1], 10),
                                          ratio_pack("AB", "DENIM", [0, 1, 1, 1, 1, 0], 5)], {}))
    assert report["status"] == "PASS"
    assert [q for *_, q in lines(report)] == [10, 25, 25, 25, 15, 10]


def test_numbers_stored_as_text(tmp_path):
    rows = [["AA", "1081850300259", " DENIM ", "8", "1", "3", "10", "30"],
            [None, None, None, "10", " 2 ", None, None, None]]
    report = build(tmp_path, ("100 GRP", [rows], {"totals": ("10", "30")}))
    assert report["status"] == "PASS"
    assert lines(report) == [("100", "DENIM", "8", 10), ("100", "DENIM", "10", 20)]


def test_zero_quantity_rows_skipped(tmp_path):
    rows = solid_packs(["AG", "AB"], "DENIM", 2, [0, 5])
    report = build(tmp_path, ("100 GRP", [rows], {}))
    assert report["status"] == "PASS"
    assert lines(report) == [("100", "DENIM", "10", 10)]


def test_letter_sizes_and_new_colour_included_but_flagged(tmp_path):
    rows = solid_packs(["AG", "AH"], "navy", 3, [4, 5], sizes=["S", "XL"]) + solid_packs(["AI"], "DENIM", 1, [7], sizes=["20"])
    report = build(tmp_path, ("100 GRP", [rows], {}))
    assert lines(report) == [("100", "NAVY", "S", 12), ("100", "NAVY", "XL", 15), ("100", "DENIM", "20", 7)]
    assert report["status"] == "CHECK FAILED"
    e = report["validation"]["pos"][0]["checks"][4]
    assert e["status"] == "FAIL" and {f["found"] for f in e["failures"]} == {"DENIM / 20", "NAVY / S", "NAVY / XL"}


def test_po_order_numeric_and_po_type(tmp_path):
    report = build(tmp_path, ("10000 GRP", [DENIM_SOLID], {}), ("9000 ONL", [DENIM_SOLID], {}))
    assert [p["po"] for p in report["pos"]] == ["9000", "10000"]
    assert [p["po_type"] for p in report["pos"]] == ["ONL", "GRP"]
    assert report["orders"][0]["po"] == "9000"


def test_header_found_by_text_in_any_order(tmp_path):
    header = ["No of Packs", "TOTAL UNITS", "size", "Colour", "Packs", "No. in Pack", "Pack Qty", "EAN"]
    order = [HEADER.index(h) for h in ["No of Packs", "Total Units", "Size", "Colour ", "Packs", "No in Pack",
                                       "Pack Qty", "EAN"]]
    rows = [[r[i] for i in order] for r in ratio_pack("AA", "DENIM", [1, 2, 2, 2, 1, 1], 10)]
    wb = new_workbook()
    ws = wb.create_sheet("100 GRP")
    ws.append(["Packing Details"])
    ws.append(header)
    for r in rows:
        ws.append(r)
    ws.append([])
    ws.append([10, 90, None, None, "Totals"])        # 'Totals' under Packs, which is column E here
    add_sku_sheet(wb)
    report = extract_orders(save(wb, tmp_path))
    assert report["status"] == "PASS", report["validation"]["failures"]
    assert [q for *_, q in lines(report)] == [10, 20, 20, 20, 10, 10]


def test_stray_cells_after_totals_ignored(tmp_path):
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID], {"after": [[None, None, None, None, None, None, 310, 9999]]}))
    assert report["status"] == "PASS"
    assert report["validation"]["pos"][0]["ignored_cells"] == [{"cell": "G11", "value": 310},
                                                               {"cell": "H11", "value": 9999}]


def test_non_po_sheet_skipped(tmp_path):
    wb = new_workbook()
    add_po_sheet(wb, "100 GRP", [DENIM_SOLID])
    notes = wb.create_sheet("Notes")
    notes["A1"] = "Size Breakdown"
    notes["A2"], notes["B2"] = "Color", "Style"
    add_sku_sheet(wb)
    report = extract_orders(save(wb, tmp_path))
    assert report["status"] == "PASS"
    assert report["skipped_sheets"] == [{"sheet": "Notes", "reason": "not a PO sheet: no 'Packing Details' title, "
                                                                     "header row or Totals row"}]


def test_hidden_po_sheet_is_read_and_warned(tmp_path):
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID], {}), ("200 ONL", [DENIM_SOLID], {"hidden": True}))
    assert [p["po"] for p in report["pos"]] == ["100", "200"]
    assert codes(report["warnings"]) == ["HIDDEN_PO_SHEET"] and report["status"] == "PASS"


def test_missing_no_in_pack_is_an_error(tmp_path):
    rows = ratio_pack("AA", "DENIM", [1, 2, 2, 2, 1, 1], 10)
    rows[2][4] = None                                   # size 12 has no No in Pack
    report = build(tmp_path, ("100 GRP", [rows], {}))
    assert report["status"] == "CHECK FAILED"
    assert codes(report["errors"]) == ["MISSING_NO_IN_PACK"] and report["errors"][0]["cell"] == "E5"
    assert ("100", "DENIM", "12") not in [l[:3] for l in lines(report)]   # never filled in
    assert ("100", "a") in failed_checks(report) and ("100", "c") in failed_checks(report)


def test_missing_no_of_packs_is_an_error(tmp_path):
    rows = solid_packs(["AG", "AB"], "DENIM", 2, [87, 296])
    rows[0][6] = None
    report = build(tmp_path, ("100 GRP", [rows], {"totals": (383, 766)}))
    assert codes(report["errors"]) == ["MISSING_NO_OF_PACKS"]
    assert lines(report) == [("100", "DENIM", "10", 592)]
    assert set(failed_checks(report)) == {("100", "a"), ("100", "b"), ("100", "d")}


def test_totals_mismatch_fails_with_expected_and_found(tmp_path):
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID], {"totals": (1073, 2000)}))
    assert report["status"] == "CHECK FAILED"
    failure = report["validation"]["failures"][0]
    assert (failure["check"], failure["expected"], failure["found"], failure["row"]) == ("a", 2000, 2146, 10)
    assert lines(report)                                # the table is still output


def test_pack_figures_that_do_not_add_up(tmp_path):
    ratio = ratio_pack("AA", "DENIM", [1, 2, 2, 2, 1, 1], 10)
    ratio[0][5] = 8                                     # Pack Qty 8, but sizes add up to 9
    solid = solid_packs(["AG"], "STONE", 2, [5])
    solid[0][7] = 11                                    # 2 x 5 is 10, not 11
    report = build(tmp_path, ("100 GRP", [ratio, solid], {"totals": (15, 101)}))
    rules = {(f["check"], f["rule"]): (f["expected"], f["found"]) for f in report["validation"]["failures"]
             if f["check"] in "cd"}
    assert rules == {("c", "Sum of No in Pack = Pack Qty"): (8, 9),
                     ("c", "Pack Qty x No of Packs = Total Units"): (90, 80),
                     ("d", "No in Pack x No of Packs = Total Units"): (11, 10)}


def test_continuation_row_with_different_colour_is_an_error(tmp_path):
    rows = ratio_pack("AA", "DENIM", [1, 2, 2, 2, 1, 1], 10)
    rows[3][2] = "STONE"
    report = build(tmp_path, ("100 GRP", [rows], {}))
    assert codes(report["errors"]) == ["CONFLICTING_ROW"]


def test_size_row_after_empty_row_has_no_pack(tmp_path):
    rows = ratio_pack("AA", "DENIM", [1, 2, 2, 2, 1, 1], 10)
    report = build(tmp_path, ("100 GRP", [rows[:3], rows[3:]], {}))   # empty row splits the pack
    assert codes(report["errors"]) == ["NO_PACK_HEADER"] * 3


def test_duplicate_po_sheets_are_added_and_reported(tmp_path):
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID], {}), ("100 GRP (2)", [DENIM_SOLID], {}))
    assert codes(report["errors"]) == ["DUPLICATE_PO"]
    assert report["orders"][0]["quantity"] == 348


def test_no_sku_sheet(tmp_path):
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID], {}), sku=False)
    assert report["style"] is None and report["orders"][0]["style"] is None
    assert codes(report["errors"]) == ["SKU_SHEET_NOT_FOUND"]
    assert failed_checks(report) == [("100", "e")]


def test_delivery_date_on_po_sheet_and_sku_sheet(tmp_path):
    wb = new_workbook()
    po1 = add_po_sheet(wb, "100 GRP", [DENIM_SOLID])
    po1["J1"], po1["K1"] = "Delivery Date", datetime(2027, 10, 1)
    add_po_sheet(wb, "200 ONL", [DENIM_SOLID])
    add_sku_sheet(wb, extra={"E2": "FOB (Date)", "E3": "15/09/2027"})   # below the label, as text
    report = extract_orders(save(wb, tmp_path))
    dates = {p["po"]: p["delivery_date"] for p in report["pos"]}
    assert dates == {"100": "2027-10-01", "200": "2027-09-15"}
    assert {o["po"]: o["delivery_date"] for o in report["orders"]} == dates
    assert codes(report["warnings"]) == ["DELIVERY_DATE_CONFLICT"]   # PO 100 differs from the SKU sheet
    assert report["status"] == "PASS"


def test_delivery_date_inline_and_unreadable(tmp_path):
    wb = new_workbook()
    po = add_po_sheet(wb, "100 GRP", [DENIM_SOLID])
    po["J1"] = "Ship Date: 2027-11-30"
    po["J3"], po["K3"] = "Due Date", "TBC"
    add_sku_sheet(wb)
    report = extract_orders(save(wb, tmp_path))
    assert report["pos"][0]["delivery_date"] == "2027-11-30"
    assert codes(report["warnings"]) == ["DELIVERY_DATE_UNREADABLE"]


def test_formula_without_saved_value_is_explained(tmp_path):
    rows = solid_packs(["AG"], "DENIM", 2, [5])
    rows[0][4] = "=1+1"                                 # openpyxl saves no result for the formula
    report = build(tmp_path, ("100 GRP", [rows], {}))
    assert codes(report["errors"]) == ["MISSING_NO_IN_PACK"]
    assert "formula whose result is empty or was never saved" in report["errors"][0]["message"]


def test_not_a_whole_number_is_an_error(tmp_path):
    rows = solid_packs(["AG"], "DENIM", 2, [5])
    rows[0][6] = 5.5
    report = build(tmp_path, ("100 GRP", [rows], {"totals": (5, 10)}))
    assert codes(report["errors"]) == ["INVALID_NUMBER"] and report["orders"] == []


def test_no_po_sheets(tmp_path):
    report = build(tmp_path)
    assert report["status"] == "CHECK FAILED" and codes(report["errors"]) == ["NO_PO_SHEETS"]


def test_unsupported_file(tmp_path):
    bad = tmp_path / "order.xls"
    bad.write_bytes(b"not a workbook")
    with pytest.raises(InputFileError):
        extract_orders(bad)
    with pytest.raises(InputFileError):
        extract_orders(b"plain text", name="upload.xlsx")


def test_cli_fail_on_check(tmp_path, capsys):
    wb = new_workbook()
    add_po_sheet(wb, "100 GRP", [DENIM_SOLID], totals=(1, 1))
    add_sku_sheet(wb)
    path = save(wb, tmp_path)
    assert main([str(path), "-o", str(tmp_path / "x.json")]) == 0
    assert main([str(path), "-o", str(tmp_path / "x.json"), "--fail-on-check"]) == 2
    assert main([str(tmp_path / "missing.xlsx")]) == 1
    assert "CHECK FAILED" in capsys.readouterr().out


# --- fixes from the independent review ----------------------------------------------------------

def test_style_only_from_the_cell_right_of_the_label(tmp_path):
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID], {}), style=None)     # B2 empty, C2 has the description
    assert report["style"] is None and report["orders"][0]["style"] is None
    assert codes(report["errors"]) == ["STYLE_NOT_FOUND"] and report["errors"][0]["cell"] == "B2"
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID], {}), style="=2517200")   # formula, no saved result
    assert "formula" in report["errors"][0]["message"] and report["status"] == "CHECK FAILED"


def test_po_sheet_without_header_is_an_error(tmp_path):
    wb = new_workbook()
    add_po_sheet(wb, "100 GRP", [DENIM_SOLID])
    ws = wb.create_sheet("200 ONL")
    for row in DENIM_SOLID:
        ws.append(row)
    ws.append(["Totals", None, None, None, None, None, 1073, 2146])
    add_sku_sheet(wb)
    report = extract_orders(save(wb, tmp_path))
    assert codes(report["errors"]) == ["HEADER_NOT_FOUND"] and report["status"] == "CHECK FAILED"


def test_summary_sheet_with_some_po_column_names_is_skipped(tmp_path):
    wb = new_workbook()
    add_po_sheet(wb, "100 GRP", [DENIM_SOLID])
    summary = wb.create_sheet("Summary")
    summary.append(["Colour", "Size", "No of Packs", "Total Units"])
    summary.append(["DENIM", "8", 87, 174])
    add_sku_sheet(wb)
    report = extract_orders(save(wb, tmp_path))
    assert report["status"] == "PASS" and [s["sheet"] for s in report["skipped_sheets"]] == ["Summary"]


def test_subtotal_row_does_not_end_the_data(tmp_path):
    stone = solid_packs(["AU", "AO"], "STONE", 2, [48, 183])
    subtotal = [["Total", None, None, None, None, None, 1073, 2146]]
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID, subtotal, stone], {"totals": (1073 + 231, 2146 + 462)}))
    assert report["status"] == "PASS" and codes(report["warnings"]) == ["SUBTOTAL_ROW"]
    assert report["totals"]["quantity"] == 2146 + 462


def test_pack_rows_after_totals_are_reported(tmp_path):
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID], {"after": [solid_packs(["ZZ"], "STONE", 2, [5])[0]]}))
    assert codes(report["errors"]) == ["DATA_AFTER_TOTALS"] and report["status"] == "CHECK FAILED"


def test_order_follows_the_po_sheet(tmp_path):
    stone = solid_packs(["AU"], "STONE", 2, [5], sizes=["12"])
    ratio = ratio_pack("AA", "DENIM", [2, 2, 1, 1], 10, sizes=["10", "12", "14", "16"])   # starts at 10
    report = build(tmp_path, ("100 GRP", [stone, ratio, DENIM_SOLID], {}))
    assert report["status"] == "PASS"
    assert [(c, s) for _, c, s, _ in lines(report)] == [("STONE", "12")] + [("DENIM", s) for s in SIZES]


def test_colour_written_as_the_sku_code_fails_check_e(tmp_path):
    report = build(tmp_path, ("100 GRP", [solid_packs(["AG"], "DENM", 2, [5])], {}))
    e = report["validation"]["pos"][0]["checks"][4]
    assert e["status"] == "FAIL" and "SKU code of DENIM" in e["failures"][0]["message"]


def test_ratio_sub_rows_with_own_ean_and_units_are_counted(tmp_path):
    rows = ratio_pack("AA", "DENIM", [1, 2, 2, 2, 1, 1], 10)
    for i, row in enumerate(rows[1:], 1):
        row[1] = 5099017980000 + i
        row[7] = row[4] * 10
    report = build(tmp_path, ("100 GRP", [rows], {}))
    assert report["status"] == "PASS" and report["warnings"] == []
    assert [q for *_, q in lines(report)] == [10, 20, 20, 20, 10, 10]


def test_size_case_must_match_the_sku_sheet(tmp_path):
    rows = solid_packs(["AG", "AH"], "DENIM", 2, [5, 3], sizes=["XL", "xl"])
    report = build(tmp_path, ("100 GRP", [rows], {}), sizes=["XL"])
    assert lines(report) == [("100", "DENIM", "XL", 10), ("100", "DENIM", "xl", 6)]
    assert {f["found"] for f in report["validation"]["failures"]} == {"DENIM / xl"}


def test_notes_below_the_sku_list_are_not_colours(tmp_path):
    wb = new_workbook()
    add_po_sheet(wb, "100 GRP", [DENIM_SOLID])
    add_sku_sheet(wb, extra={"A25": "Delivery Date", "B25": datetime(2027, 10, 1)})
    report = extract_orders(save(wb, tmp_path))
    assert [c["colour"] for c in report["sku"]["colours"]] == ["DENIM", "STONE"]
    assert report["pos"][0]["delivery_date"] == "2027-10-01" and report["status"] == "PASS"


def test_delivery_date_below_totals_is_used_not_listed_as_ignored(tmp_path):
    after = [[None], ["Delivery Date", datetime(2027, 10, 1)], [None, None, None, None, None, None, 310]]
    report = build(tmp_path, ("100 GRP", [DENIM_SOLID], {"after": after}))
    assert report["pos"][0]["delivery_date"] == "2027-10-01"
    assert report["validation"]["pos"][0]["ignored_cells"] == [{"cell": "G13", "value": 310}]


def test_far_away_stray_cell_is_fast(tmp_path):
    wb = new_workbook()
    ws = add_po_sheet(wb, "100 GRP", [DENIM_SOLID])
    ws["A1048576"] = 1
    ws["XFD2"] = "x"
    add_sku_sheet(wb)
    path = save(wb, tmp_path)
    started = time.perf_counter()
    report = extract_orders(path)
    assert time.perf_counter() - started < 10 and report["status"] == "PASS"
