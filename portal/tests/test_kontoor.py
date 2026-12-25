"""Kontoor, an order in two steps: the master file (no sizes) is sent first, then the PO files fill in the sizes."""

from __future__ import annotations

import json
import shutil
from pathlib import Path
from typing import Any

import pytest

from conftest import (ACADEMY_FILE, DAY, DOCKERS_FILE, KONTOOR_2506, KONTOOR_2507, KONTOOR_MASTER, NEXT_FILE, error_of,
                      kontoor_master, kontoor_pos, sample, upload, workbook)
from so_portal.config import Settings
from so_portal.epicoms import compare_two_steps

LATER = DAY.replace(month=2)                    # another CRD
OCT = {"10201WAAL": 100, "10A1": 200, "112324431": 300}


@pytest.fixture
def store(tmp_path) -> Path:
    return tmp_path / "store"


@pytest.fixture
def portal(make_client, store, tmp_path):
    """A portal with a store and an exception list of its own (and without the Amazon master data)."""
    return make_client(epicoms_store=store, kontoor_exceptions=tmp_path / "exceptions.json",
                       amazon_master=tmp_path / "no-masters")


def read(client, data: bytes | Path, name: str | None = None, *, tab: str | None = None, customer: str = "kontoor") -> dict:
    """POST /api/extract of a Kontoor file that can be read."""
    form = {"customer": customer} | ({"tab": tab} if tab else {})
    if isinstance(data, Path):
        name, data = data.name, data.read_bytes()
    response = client.post("/api/extract", files={"file": (name or "kontoor.xlsx", data)}, data=form)
    assert response.status_code == 200, response.text
    return response.json()


def check(client, report: dict[str, Any]) -> Any:
    """What the page asks: /api/epicoms/check with the report's lines, based_on, tab and title."""
    return client.post("/api/epicoms/check", json={name: report[name] for name in (
        "customer", "orders", "based_on", "tab", "title")})


def send(client, report: dict[str, Any], so_id: str | None = None, version: int = 1) -> Any:
    return client.post("/api/epicoms/send", json={"so_id": so_id, "version": version, "report": report})


def sent(client, report: dict[str, Any], file_no: str = "EPVN-1") -> dict[str, Any]:
    """Check and send, as the page does: the file numbers given back, the others ``file_no``."""
    answer = check(client, report)
    assert answer.status_code == 200, answer.text
    answer = answer.json()
    carry = answer["carry"] or [None] * len(report["orders"])
    orders = [{**line, "file_no": (had or {}).get("file_no") or file_no} for line, had in zip(report["orders"], carry)]
    response = send(client, {**report, "orders": orders}, answer["so_id"], answer["version"])
    assert response.status_code == 200, response.text
    return answer


def sizes(report: dict[str, Any], style: str) -> dict[str | None, int]:
    return {line["size"]: line["quantity"] for line in report["orders"] if line["style"] == style}


# --- the real files -------------------------------------------------------------------------------

def test_the_real_files_step_by_step(portal):
    master = read(portal, sample(KONTOOR_MASTER), tab="Oct Buy", customer="auto")
    assert (master["customer"], master["detected"], master["kind"], master["based_on"]) == ("kontoor", True, "master", None)
    assert (master["totals"]["styles"], master["totals"]["quantity"]) == (36, 209_400)
    assert {line["size"] for line in master["orders"]} == {None}
    first = sent(portal, master)
    assert (first["found"], first["version"]) == (False, 1)

    after_2507 = read(portal, sample(KONTOOR_2507), customer="auto")
    assert after_2507["based_on"] == {"so_id": "TEST-KONTOOR-0001", "version": 1}
    assert (after_2507["totals"]["pos"], after_2507["validation"]["order_quantity"]) == (13, 112_900)
    second = sent(portal, after_2507, "OTHER")
    assert (second["so_id"], second["version"]) == ("TEST-KONTOOR-0001", 2)
    assert second["summary"] == {"lines_before": 36, "lines_after": 110, "unchanged": 23, "changed": 0, "added": 0,
                                 "removed": 0, "sized": 13, "coloured": 0, "quantity_before": 209_400,
                                 "quantity_after": 215_000, "difference": 5_600}
    assert {had["file_no"] for had in second["carry"]} == {"EPVN-1"}            # every size has its style's file number

    after_2506 = read(portal, sample(KONTOOR_2506), customer="auto")
    assert after_2506["based_on"] == {"so_id": "TEST-KONTOOR-0001", "version": 2}
    assert after_2506["totals"] == {"lines": 262, "quantity": 215_000, "styles": 36, "sized_styles": 36, "unsized_styles": 0,
                                    "pos": 36, "delivery_dates": 2, "master_quantity": 209_400, "difference": 5_600}
    assert {item["style"]: (item["master_quantity"], item["quantity"]) for item in after_2506["styles"]
            if item["difference"]} == {"206WAAL": (1_500, 3_000), "76932PP": (4_100, 8_200)}
    assert after_2506["not_used"] == [] and after_2506["status"] == "PASS"
    third = sent(portal, after_2506)
    assert (third["version"], third["summary"]["sized"], third["summary"]["difference"]) == (3, 23, 0)

    again = read(portal, KONTOOR_2507)                                        # the same file again: nothing changes
    assert again["based_on"]["version"] == 3 and again["totals"] == after_2506["totals"]
    assert check(portal, again).json()["changes"] == []


# --- step 1: the master file ----------------------------------------------------------------------

def test_the_month_tab_must_be_chosen(portal):
    data = kontoor_master(Sep={"10A1": (50, LATER)}, Oct=OCT)
    for tab in (None, "Nov Buy"):
        response = portal.post("/api/extract", files={"file": ("m.xlsx", data)}, data={} if tab is None else {"tab": tab})
        assert response.status_code == 400
        body = response.json()
        assert list(body) == ["status", "error", "customer", "file", "tabs"]
        assert (body["error"]["code"], body["customer"], body["file"]) == ("TAB_MISSING", "kontoor", "m.xlsx")
        assert body["tabs"] == [
            {"name": "Sep Buy", "title": "Carryover Buy - Sep (Season: Sum 27)", "styles": 1, "quantity": 50},
            {"name": "Oct Buy", "title": "Carryover Buy - Oct (Season: Sum 27)", "styles": 3, "quantity": 600}]
    report = read(portal, data, tab=" oct buy ")
    assert report["tab"] == "Oct Buy" and [line["style"] for line in report["orders"]] == ["201WAAL", "A1", "112324431"]
    assert report["orders"][0] == {"po": None, "style": "201WAAL", "master_style": "10201WAAL", "colour": None, "size": None,
                                   "size_group": None, "delivery_date": "2027-01-05", "quantity": 100}
    assert [line["colour"] for line in report["orders"][1:]] == ["A1", "112324431"]


def test_the_field_tab_is_for_kontoor_only(portal):
    data = workbook({"Store Summary": [["x"]]})
    response = portal.post("/api/extract", files={"file": ("w.xlsx", data)}, data={"tab": "Oct Buy"})
    body = error_of(response, 400, "BAD_REQUEST")
    assert body["customer"] == "walmart" and "it is for Kontoor only" in body["error"]["message"]


# --- step 2: a PO file on top of the version sent last ----------------------------------------------

def test_a_po_file_fills_in_sizes_and_the_next_version(portal, store):
    master = read(portal, kontoor_master(Oct=OCT))
    master["orders"][0]["colour"] = "NAVY PLAID"                               # typed on the page
    sent(portal, master)
    report = read(portal, kontoor_pos(("4501", "201WAAL", {"S": 60, "M": 50})), "pos.xlsx")
    assert sizes(report, "201WAAL") == {"S": 60, "M": 50} and sizes(report, "A1") == {None: 200}
    assert {line["colour"] for line in report["orders"] if line["style"] == "201WAAL"} == {"NAVY PLAID"}
    answer = sent(portal, report, "OTHER")
    assert answer["changes"] == [{
        "change": "sized", "lines": [0, 1], "quantity_before": 100, "quantity_after": 110, "difference": 10,
        "file_no_before": "EPVN-1", "key": {"po": "4501", "style": "201WAAL", "master_style": "10201WAAL",
                                            "colour": "NAVY PLAID", "delivery_date": "2027-01-05"}}]
    kept = json.loads((store / "kontoor" / "TEST-KONTOOR-0001" / "v2.json").read_text(encoding="utf-8"))
    assert {line["file_no"] for line in kept["report"]["orders"]} == {"EPVN-1"} and kept["quantity"] == 610
    # the same PO again with other quantities: its lines are replaced
    report = read(portal, kontoor_pos(("4501", "201WAAL", {"S": 60, "M": 40, "L": 5})))
    answer = check(portal, report).json()
    assert (answer["version"], [(c["change"], c["key"]["size"], c["difference"]) for c in answer["changes"]]) == (
        3, [("changed", "M", -10), ("added", "L", 5)])
    assert [had and had["file_no"] for had in answer["carry"]] == ["EPVN-1", "EPVN-1", None, "EPVN-1", "EPVN-1"]


def test_a_po_file_before_the_master_file_cannot_be_sent(portal):
    report = read(portal, kontoor_pos(("4501", "A1", {"S": 60})), customer="auto")
    assert (report["status"], report["errors"][0]["code"], report["based_on"]) == ("CHECK FAILED", "NO_MASTER", None)
    error_of(send(portal, report), 422, "NOT_SENDABLE")


def test_a_file_read_on_top_of_an_older_version_is_refused(portal):
    """Two people, or two files read before the first of them was sent: nothing of the other one may be lost."""
    master = read(portal, kontoor_master(Oct=OCT))
    twice = read(portal, kontoor_master(Oct=OCT))
    sent(portal, master)
    for response in (check(portal, twice), send(portal, twice)):               # the same master was sent meanwhile
        body = error_of(response, 409, "VERSION_CONFLICT")
        assert "it is TEST-KONTOOR-0001, version 1" in body["error"]["message"] and "Run again" in body["error"]["hint"]
    one = read(portal, kontoor_pos(("4501", "201WAAL", {"S": 100})))
    two = read(portal, kontoor_pos(("4502", "A1", {"S": 200})))
    sent(portal, one)
    for response in (check(portal, two), send(portal, two, "TEST-KONTOOR-0001", 2), send(portal, two, "TEST-KONTOOR-0001", 3)):
        body = error_of(response, 409, "VERSION_CONFLICT")
        assert "version 1 of TEST-KONTOOR-0001, but version 2 was sent since" in body["error"]["message"]
    two = read(portal, kontoor_pos(("4502", "A1", {"S": 200})))                 # Run again: both are in it
    assert two["totals"]["sized_styles"] == 2 and sent(portal, two)["version"] == 3


def test_an_order_deleted_from_the_store(portal, store):
    sent(portal, read(portal, kontoor_master(Oct=OCT)))
    report = read(portal, kontoor_pos(("4501", "A1", {"S": 200})))
    shutil.rmtree(store / "kontoor" / "TEST-KONTOOR-0001")
    body = error_of(check(portal, report), 409, "VERSION_CONFLICT")
    assert "no longer in the Epicoms test store" in body["error"]["message"]


def test_two_months_are_two_orders(portal):
    """Also when the months share a style and CRD: Nov Buy is never a version of Oct Buy."""
    data = kontoor_master(Oct=OCT, Nov={"10A1": 40, "10B1": 5, "10B2": 6})
    sent(portal, read(portal, data, tab="Oct Buy"))
    november = read(portal, data, tab="Nov Buy")
    assert november["based_on"] is None and sent(portal, november)["version"] == 1
    assert read(portal, data, tab="Oct Buy")["based_on"] == {"so_id": "TEST-KONTOOR-0001", "version": 1}
    assert read(portal, data, tab="Nov Buy")["based_on"] == {"so_id": "TEST-KONTOOR-0002", "version": 1}


@pytest.mark.parametrize("change", [
    lambda report: report.pop("pos"),
    lambda report: report["orders"].pop(),
    lambda report: report["orders"][0].update(size="S"),
    lambda report: report.update(based_on="TEST-KONTOOR-0001"),
])
def test_only_a_whole_result_is_sent(portal, store, change):
    report = read(portal, kontoor_master(Oct=OCT))
    change(report)
    error_of(send(portal, report), 400, "BAD_REQUEST")
    assert not (store / "kontoor").exists()


def test_a_saved_order_changed_by_hand_is_told(portal, store):
    sent(portal, read(portal, kontoor_master(Oct=OCT)))
    path = store / "kontoor" / "TEST-KONTOOR-0001" / "v1.json"
    kept = json.loads(path.read_text(encoding="utf-8"))
    del kept["report"]["styles"]
    path.write_text(json.dumps(kept), encoding="utf-8")
    response = upload(portal, kontoor_pos(("4501", "A1", {"S": 200})), customer="kontoor")
    assert "TEST-KONTOOR-0001" in error_of(response, 503, "EPICOMS_ERROR")["error"]["message"]


# --- what changed -----------------------------------------------------------------------------------

def line(style: str, size: str | None, quantity: int, colour: str | None = "RED", **more: Any) -> dict[str, Any]:
    return {"po": "1" if size else None, "style": style, "colour": colour, "size": size, "size_group": None,
            "delivery_date": "2027-01-05", "quantity": quantity, **more}


def test_compare_in_two_steps():
    before = [line("A", None, 100, None, file_no="F1"), line("B", "S", 5, file_no="F2"), line("B", "M", 6, file_no="F3"),
              line("C", None, 7), line("D", "S", 1, "BLUE")]
    after = [line("A", "S", 60, "NAVY"), line("A", "M", 50, "NAVY"), line("B", "S", 5, po="1, 2"), line("B", "L", 9),
             line("D", "S", 2, "GREEN"), line("E", None, 3)]
    result = compare_two_steps(before, after)
    assert [(c["change"], c["key"]["style"], c["lines"], c["quantity_before"], c["quantity_after"], c["difference"])
            for c in result["changes"]] == [
        ("coloured", "A", [0, 1], None, None, None), ("sized", "A", [0, 1], 100, 110, 10), ("added", "B", [3], 0, 9, 9),
        ("coloured", "D", [4], None, None, None), ("changed", "D", [4], 1, 2, 1), ("added", "E", [5], 0, 3, 3),
        ("removed", "B", [], 6, 0, -6), ("removed", "C", [], 7, 0, -7)]
    assert (result["changes"][0]["colour_before"], result["changes"][0]["colour_after"]) == (None, "NAVY")
    assert result["summary"] == {"lines_before": 5, "lines_after": 6, "unchanged": 1, "changed": 1, "added": 2, "removed": 2,
                                 "sized": 1, "coloured": 2, "quantity_before": 119, "quantity_after": 129, "difference": 10}
    assert [had and had["file_no"] for had in result["carry"]] == ["F1", "F1", "F2", None, None, None]


def test_a_colour_typed_after_the_first_version(portal):
    master = read(portal, kontoor_master(Oct=OCT))
    sent(portal, master)
    again = read(portal, kontoor_master(Oct=OCT))
    again["orders"][0]["colour"] = "NAVY PLAID"
    answer = check(portal, again).json()
    assert [(c["change"], c["colour_before"], c["colour_after"]) for c in answer["changes"]] == [("coloured", None, "NAVY PLAID")]
    assert (answer["summary"]["coloured"], answer["summary"]["unchanged"]) == (1, 2)


# --- the exception styles ---------------------------------------------------------------------------

def test_the_list_of_exception_styles_can_be_changed(portal, tmp_path):
    first = portal.get("/api/kontoor/exceptions").json()
    assert len(first["styles"]) == 13 and first["styles"] == first["default"] and first["expected"] == 18
    response = portal.post("/api/kontoor/exceptions", json={"styles": ["10201waal", " A1 ", "A1", ""]})
    assert response.status_code == 200 and response.json()["styles"] == ["201WAAL", "A1"]
    assert json.loads((tmp_path / "exceptions.json").read_text(encoding="utf-8")) == {"styles": ["201WAAL", "A1"]}
    report = read(portal, kontoor_master(Oct=OCT))
    assert [item["style"] for item in report["styles"] if item["needs_colour"]] == ["201WAAL", "A1"]
    assert portal.post("/api/kontoor/exceptions", json={"styles": []}).json()["styles"] == []
    assert read(portal, kontoor_master(Oct=OCT))["orders"][0]["colour"] == "201WAAL"


@pytest.mark.parametrize("body", [{}, [], {"styles": "201WAAL"}, {"styles": [201]}, {"styles": ["X" * 41]},
                                  {"styles": ["A\u0007B"]}, {"styles": ["A"] * 501}])
def test_a_bad_list_is_refused(portal, tmp_path, body):
    error_of(portal.post("/api/kontoor/exceptions", json=body), 400, "BAD_REQUEST")
    assert not (tmp_path / "exceptions.json").exists()


def test_a_damaged_list_is_told_and_never_ignored(portal, tmp_path):
    (tmp_path / "exceptions.json").write_text("{", encoding="utf-8")
    error_of(portal.get("/api/kontoor/exceptions"), 503, "EXCEPTIONS_ERROR")
    error_of(upload(portal, kontoor_master(Oct=OCT), customer="kontoor"), 503, "EXCEPTIONS_ERROR")
    assert portal.post("/api/kontoor/exceptions", json={"styles": ["A1"]}).status_code == 200


def test_settings_from_the_environment(tmp_path):
    settings = Settings.from_env({"SO_PORTAL_KONTOOR_EXCEPTIONS": str(tmp_path / "list.json")})
    assert settings.kontoor_exceptions == tmp_path / "list.json"
    assert Settings.from_env({}).kontoor_exceptions.name == "kontoor-exceptions.json"


# --- whose file it is -------------------------------------------------------------------------------

def test_detected_by_its_headings(portal):
    assert read(portal, kontoor_master(Oct=OCT), customer="auto")["detected"] is True
    assert read(portal, kontoor_pos(("4501", "A1", {"S": 1})), customer="auto")["kind"] == "po"
    # sheets with such names, but another content: nobody's file
    for sheets in ({"Sheet1": [["PO", "Style"]]}, {"Oct Buy": [["Style", "Qty"]]}):
        error_of(upload(portal, workbook(sheets)), 422, "CUSTOMER_NOT_DETECTED")
    error_of(upload(portal, workbook({"Sheet1": [["x"]]}), customer="kontoor"), 422, "INVALID_FILE")


def test_chosen_wrongly(portal):
    body = error_of(upload(portal, kontoor_master(Oct=OCT), customer="academy"), 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == ("This file looks like a Kontoor master file or PO file, but Academy was chosen.")
    body = error_of(upload(portal, sample(ACADEMY_FILE), customer="kontoor"), 422, "WRONG_CUSTOMER")
    assert "looks like an Academy Order Commit file" in body["error"]["message"]


@pytest.mark.parametrize("path, customer", [(DOCKERS_FILE, "dockers"), (NEXT_FILE, "next")])
def test_other_customers_with_common_sheet_names_stay_theirs(portal, path, customer):
    assert upload(portal, sample(path)).json()["customer"] == customer
