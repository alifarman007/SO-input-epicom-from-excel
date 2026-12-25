"""Academy (Order Commit file, sheet 'Complex Pack Item Details'): POST /api/extract, whose file it is, Epicoms."""

from __future__ import annotations

import io
import logging
from collections import Counter

import openpyxl
import pytest

from conftest import (ACADEMY_FILE, ACADEMY_HEADER, ACADEMY_ROWS, ACADEMY_SHEET, AMAZON_ORDER, DAY, DOCKERS_FILE,
                      DUNNES_ORDER, KIABI_FSW26, NEXT_FILE, QUINCE_FILE, WALMART_2517, academy_order, error_of, sample,
                      upload, upload2, workbook)
from so_portal import detect
from so_portal.customers import CUSTOMERS
from so_portal.detect import detect_customer

FIRST_LINE = {"po": "13356579", "style": "190512", "colour": "WINDSOR WINE RUSTIC PLAID", "size": "XSMALL",
              "delivery_date": "2027-06-09", "quantity": 192}
LINES = [{"po": "PO1", "style": "ST100", "colour": "WINE PLAID", "size": "XSMALL", "delivery_date": "2027-01-05",
          "quantity": 12},
         {"po": "PO1", "style": "ST100", "colour": "WINE PLAID", "size": "SMALL", "delivery_date": "2027-01-05",
          "quantity": 104},                                     # 80 in packs + 24 on their own
         {"po": "PO2", "style": "ST200", "colour": "NAVY", "size": "SMALL", "delivery_date": "2027-01-05",
          "quantity": 6}]


# --- the sample file ----------------------------------------------------------------------------

@pytest.mark.parametrize("customer", ["academy", "auto", None])
def test_sample_file(client, customer):
    response = upload(client, sample(ACADEMY_FILE), customer=customer)
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body)[:6] == ["customer", "customer_name", "detected", "status", "message", "file"]
    assert (body["customer"], body["customer_name"], body["detected"]) == ("academy", "Academy", customer != "academy")
    assert (body["status"], body["file"]) == ("PASS", ACADEMY_FILE.name)
    assert (body["totals"]["lines"], body["totals"]["quantity"], body["totals"]["pos"]) == (360, 37236, 60)
    assert body["orders"][0] == FIRST_LINE and list(body["orders"][0]) == list(FIRST_LINE)
    assert (body["errors"], body["warnings"], body["validation"]["failures"]) == ([], [], [])


def test_sample_units_per_style(client):
    """The style is VPN (Component): four styles, not the pack numbers of VPN. Pack and non-pack units both count."""
    body = upload(client, sample(ACADEMY_FILE), customer="academy").json()
    units = Counter()
    for line in body["orders"]:
        units[line["style"]] += line["quantity"]
    assert units == {"SGMGWF1520": 7620, "190512": 10416, "191178": 15624, "183943": 3576}
    assert {line["size"] for line in body["orders"]} == {"XSMALL", "SMALL", "MEDIUM", "LARGE", "XLARGE", "XXLARGE"}
    assert body["source"]["columns"]["quantity"]["header"] == "Total Item Eaches"
    assert [c["header"] for c in body["source"]["not_used"]] == ["VPN", "UOP QTY"]


# --- a small workbook ---------------------------------------------------------------------------

def test_synthetic(client, caplog):
    with caplog.at_level(logging.INFO, logger="so_portal"):
        response = upload(client, academy_order(), "academy.xlsx", customer="academy")
    body = response.json()
    assert response.status_code == 200 and body["status"] == "PASS", response.text
    assert body["orders"] == LINES
    lines = [r.getMessage() for r in caplog.records if r.getMessage().startswith("extract ")]
    assert "customer=academy file='academy.xlsx'" in lines[-1] and "result=PASS lines=3 units=122" in lines[-1]


def test_a_problem_in_the_order_is_check_failed(client):
    bad = [*ACADEMY_ROWS, [*ACADEMY_ROWS[-1][:4], "", *ACADEMY_ROWS[-1][5:]]]      # 6 units without a size
    body = upload(client, academy_order(bad), customer="academy").json()
    assert body["status"] == "CHECK FAILED" and body["orders"] == LINES
    assert [e["code"] for e in body["errors"]] == ["MISSING_VALUE"]


# --- files that cannot be read as Academy's -----------------------------------------------------

@pytest.mark.parametrize("heading", ["PURCHASE ORDER", "VPN (Component)", "SUPP DIFF 1", "DIFF 2", "NOT BEFORE",
                                     "Total Item Eaches"])
def test_missing_column(client, heading):
    """VPN is never taken for the style, nor UOP QTY for the quantity, when their own columns are gone."""
    at = ACADEMY_HEADER.index(heading)
    data = academy_order([row[:at] + row[at + 1:] for row in ACADEMY_ROWS],
                         ACADEMY_HEADER[:at] + ACADEMY_HEADER[at + 1:])
    body = error_of(upload(client, data, customer="auto"), 422, "INVALID_FILE")
    assert f"it lacks the column(s) {heading}." in body["error"]["message"]
    assert body["error"]["hint"] == "Check that this is an Academy Order Commit file."
    assert body["customer"] == "academy"


def test_a_stray_cell_far_away_does_not_stop_the_portal(client):
    """The Excel reader would ask for 550 GB (and take the portal down with it): the sheet is not read."""
    book = openpyxl.load_workbook(io.BytesIO(academy_order()))
    book[ACADEMY_SHEET]["XFD1048576"] = "x"
    buffer = io.BytesIO()
    book.save(buffer)
    body = error_of(upload(client, buffer.getvalue(), customer="academy"), 422, "INVALID_FILE")
    assert "is too big to read: its cells reach column XFD and row 1,048,576" in body["error"]["message"]
    assert client.get("/api/health").status_code == 200


def test_not_an_academy_file(client):
    body = error_of(upload(client, workbook({"Sheet1": [["Style", "Units"]]}), customer="academy"), 422, "INVALID_FILE")
    assert "has no sheet 'Complex Pack Item Details'" in body["error"]["message"]
    assert body["error"]["hint"] == "Check that this is an Academy Order Commit file."


@pytest.mark.parametrize("kind", ["xlsb", "ods"])
def test_unsupported_format(client, monkeypatch, kind):
    monkeypatch.setattr(detect, "sniff", lambda data: (kind, None))
    body = error_of(upload(client, academy_order(), f"a.{kind}", customer="academy"), 415, "UNSUPPORTED_FORMAT")
    assert body["error"]["message"].endswith("Academy files can only be read as .xlsx or .xls.")


def test_second_file_refused(client):
    first = ("a.xlsx", academy_order())
    body = error_of(upload2(client, first, ("b.xlsx", academy_order()), customer="academy"), 400, "BAD_REQUEST")
    assert "Academy sends one file" in body["error"]["message"]


@pytest.mark.parametrize("field, value", [("size_ratio", '{"*": {"S": 100}}'), ("account", "liverpool"),
                                          ("style", "190512")])
def test_fields_of_other_customers_are_refused(client, field, value):
    response = client.post("/api/extract", files={"file": ("a.xlsx", academy_order())},
                           data={"customer": "academy", field: value})
    assert f"'{field}'" in error_of(response, 400, "BAD_REQUEST")["error"]["message"]


# --- whose file it is ---------------------------------------------------------------------------

@pytest.mark.parametrize("sheets", [["Pivot", ACADEMY_SHEET], [ACADEMY_SHEET], ["  complex pack  ITEM details "],
                                    # the common names that Quince and Dockers are found by do not count next to it
                                    [ACADEMY_SHEET, "Detail"], ["EPIC", ACADEMY_SHEET], ["Sheet", ACADEMY_SHEET]])
def test_detected_by_its_sheet(sheets):
    detection = detect_customer(sheets)
    assert (detection.customer, detection.candidates) == ("academy", ["academy"])


@pytest.mark.parametrize("sheets", [["Pivot"], ["Pack Item Details"], ["Complex Pack Item Details (2)"]])
def test_not_detected_by_other_sheets(sheets):
    assert detect_customer(sheets).candidates == []


def test_two_customers_in_one_workbook_must_be_chosen(client):
    data = academy_order(more={"Store Summary": [["x"]]})
    body = error_of(upload(client, data), 422, "CUSTOMER_NOT_DETECTED")
    assert body["error"]["message"].startswith("The sheet names fit more than one customer (")
    assert "Academy" in body["error"]["message"]
    assert upload(client, data, customer="academy").json()["orders"] == LINES


@pytest.mark.parametrize("customer", [c for c in CUSTOMERS if c != "academy"])
def test_the_academy_file_with_another_customer(client, customer):
    body = error_of(upload(client, sample(ACADEMY_FILE), customer=customer), 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == (f"This file looks like an Academy Order Commit file, but "
                                        f"{CUSTOMERS[customer].name} was chosen.")
    assert body["error"]["hint"] == "Choose Academy and upload it again."


@pytest.mark.parametrize("path, name", [(AMAZON_ORDER, "Amazon"), (DUNNES_ORDER, "Dunnes Stores"),
                                        (WALMART_2517, "Walmart"), (QUINCE_FILE, "Quince"), (DOCKERS_FILE, "Dockers"),
                                        (KIABI_FSW26, "Kiabi"), (NEXT_FILE, "Next")])
def test_another_customers_file_with_academy(client, path, name):
    body = error_of(upload(client, sample(path), customer="academy"), 422, "WRONG_CUSTOMER")
    assert body["error"]["hint"] == f"Choose {name} and upload it again."


# --- send to Epicoms ----------------------------------------------------------------------------

def test_the_same_order_again_is_the_next_version(make_client, tmp_path):
    portal = make_client(epicoms_store=tmp_path / "store", amazon_master=tmp_path)
    report = upload(portal, sample(ACADEMY_FILE), customer="academy").json()
    sent = portal.post("/api/epicoms/send", json={"so_id": None, "version": 1, "report": report})
    assert sent.status_code == 200 and sent.json()["so_id"] == "TEST-ACADEMY-0001", sent.text
    changed = [{**report["orders"][0], "quantity": 200}, *report["orders"][1:]]
    again = portal.post("/api/epicoms/check", json={"customer": "academy", "orders": changed}).json()
    assert (again["version"], again["summary"]["changed"], again["summary"]["unchanged"]) == (2, 1, 359)
    assert again["changes"][0]["key"] == {key: value for key, value in FIRST_LINE.items() if key != "quantity"}


def test_another_po_of_the_same_style_is_another_order(make_client, tmp_path):
    """Two files with one style in common but other POs: two sales orders, not a new version."""
    portal = make_client(epicoms_store=tmp_path / "store", amazon_master=tmp_path)
    report = upload(portal, academy_order(), customer="academy").json()
    assert portal.post("/api/epicoms/send", json={"so_id": None, "version": 1, "report": report}).status_code == 200
    other = [{**line, "po": "PO9"} for line in LINES]
    assert portal.post("/api/epicoms/check", json={"customer": "academy", "orders": other}).json()["version"] == 1
    assert portal.post("/api/epicoms/check", json={"customer": "academy", "orders": LINES}).json()["version"] == 2
