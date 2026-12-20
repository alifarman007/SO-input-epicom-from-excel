"""Dockers (Liverpool order file, sheet 'EPIC'): POST /api/extract, the account field, the customer lists."""

from __future__ import annotations

import logging

import pytest

from conftest import (AMAZON_ORDER, DOCKERS_FILE, DOCKERS_HEADER, DOCKERS_ROWS, QUINCE_FILE, WALMART_2517,
                      dockers_liverpool, error_of, sample, upload, upload2, workbook)
from so_portal import detect

FIRST_LINE = {"po": "EPICH1270001", "style": "0032D", "upc": "198627125845", "colour": "193923 NAVY BLAZER",
              "size": "3030", "delivery_date": "2026-09-30", "quantity": 2}


def post_account(client, data: bytes, account: str | None, customer: str = "dockers", name: str = "d.xlsx"):
    form = {"customer": customer}
    if account is not None:
        form["account"] = account
    return client.post("/api/extract", files={"file": (name, data)}, data=form)


# --- the sample file ----------------------------------------------------------------------------

@pytest.mark.parametrize("customer", ["dockers", "auto", None])
def test_sample_file(client, customer):
    response = upload(client, sample(DOCKERS_FILE), customer=customer)
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body)[:6] == ["customer", "customer_name", "detected", "status", "message", "file"]
    assert (body["customer"], body["customer_name"], body["detected"]) == ("dockers", "Dockers", customer != "dockers")
    assert body["status"] == "PASS"
    assert (body["account"], body["account_name"]) == ("liverpool", "Liverpool")
    assert (body["totals"]["lines"], body["totals"]["quantity"]) == (503, 122764)
    assert body["orders"][0] == FIRST_LINE
    assert list(body["orders"][0]) == list(FIRST_LINE)
    assert [w["code"] for w in body["warnings"]] == ["HIDDEN_ROWS", "MISSING_UPC"]


# --- the account field --------------------------------------------------------------------------

@pytest.mark.parametrize("account", [None, "", "  ", "liverpool", "Liverpool", " LIVERPOOL ", "Liver pool"])
def test_account_that_works(client, account):
    response = post_account(client, dockers_liverpool(), account)
    assert response.status_code == 200, response.text
    assert response.json()["account"] == "liverpool"


def test_coming_account(client):
    body = error_of(post_account(client, dockers_liverpool(), "iac"), 400, "BAD_REQUEST")
    assert body["error"]["message"].startswith("account: ")
    assert "coming" in body["error"]["message"]
    assert "Liverpool" in body["error"]["hint"] and "MODALUX" in body["error"]["hint"]


def test_unknown_account(client):
    body = error_of(post_account(client, dockers_liverpool(), "nope"), 400, "BAD_REQUEST")
    assert body["error"]["message"].startswith("account: ")


def test_account_for_another_customer(client):
    for path in (WALMART_2517, QUINCE_FILE, AMAZON_ORDER):
        body = error_of(post_account(client, sample(path).read_bytes(), "liverpool", customer="auto"), 400,
                        "BAD_REQUEST")
        assert "for Dockers only" in body["error"]["message"]
    ok = post_account(client, sample(WALMART_2517).read_bytes(), "", customer="walmart")
    assert ok.status_code == 200 and ok.json()["customer"] == "walmart"


# --- wrong customer -----------------------------------------------------------------------------

def test_dockers_file_as_walmart(client):
    body = error_of(upload(client, sample(DOCKERS_FILE), customer="walmart"), 422, "WRONG_CUSTOMER")
    assert "looks like a Dockers Liverpool Order Commit file" in body["error"]["message"]


def test_amazon_file_as_dockers(client):
    error_of(upload(client, sample(AMAZON_ORDER), customer="dockers"), 422, "WRONG_CUSTOMER")


# --- a small workbook ---------------------------------------------------------------------------

def test_synthetic(client, caplog):
    with caplog.at_level(logging.INFO, logger="so_portal"):
        response = upload(client, dockers_liverpool(), "liverpool.xlsx", customer="dockers")
    body = response.json()
    assert response.status_code == 200 and body["status"] == "PASS", response.text
    assert body["orders"] == [
        FIRST_LINE | {"upc": "198627125845", "colour": "NAVY BLAZER"},
        FIRST_LINE | {"upc": "198627125846", "colour": "NAVY BLAZER", "size": "3032", "quantity": 5},
        {"po": "EPICH1270002", "style": "59409", "upc": None, "colour": "MOLE", "size": "3030",
         "delivery_date": "2026-09-30", "quantity": 7}]
    lines = [r.getMessage() for r in caplog.records if r.getMessage().startswith("extract ")]
    assert "customer=dockers file='liverpool.xlsx'" in lines[-1] and "result=PASS lines=3 units=14" in lines[-1]


def test_a_total_row_is_not_an_order_line(client):
    total = ["", "0032D Total", "", "", "", "", "", "", "", "", "", 14.0, "", 31.0]      # as Excel's Subtotal writes it
    body = upload(client, dockers_liverpool([*DOCKERS_ROWS, total]), customer="dockers").json()
    assert body["status"] == "PASS" and body["errors"] == [], body
    assert (body["totals"]["lines"], body["totals"]["quantity"]) == (3, 14)
    assert (body["validation"]["file_quantity"], body["source"]["rows"]) == (14, 3)


def test_missing_quantity_column(client):
    header = [h for h in DOCKERS_HEADER if h != "Final QTY"]
    data = workbook({"EPIC": [[], header, ["x"] * len(header)]})
    body = error_of(upload(client, data, customer="dockers"), 422, "INVALID_FILE")
    assert body["error"]["hint"] == "Check that this is a Dockers Liverpool Order Commit file."
    assert body["customer"] == "dockers"


def test_an_old_copy_is_not_read_when_sheet_epic_lacks_a_column(client):
    header = [h for h in DOCKERS_HEADER if h != "Color"]
    data = workbook({"EPIC": [[], header, ["x"] * len(header)], "EPIC (2)": [[], DOCKERS_HEADER, *DOCKERS_ROWS]})
    body = error_of(upload(client, data, customer="dockers"), 422, "INVALID_FILE")
    assert "it lacks the column(s) Color. The other sheets are not read." in body["error"]["message"]


def test_second_file_refused(client):
    first = ("a.xlsx", dockers_liverpool())
    body = error_of(upload2(client, first, ("b.xlsx", dockers_liverpool()), customer="dockers"), 400, "BAD_REQUEST")
    assert "Dockers sends one file" in body["error"]["message"]


@pytest.mark.parametrize("kind", ["xlsb", "ods"])
def test_unsupported_format(client, monkeypatch, kind):
    monkeypatch.setattr(detect, "sniff", lambda data: (kind, None))
    body = error_of(upload(client, dockers_liverpool(), f"d.{kind}", customer="dockers"), 415, "UNSUPPORTED_FORMAT")
    assert body["error"]["message"].endswith("Dockers files can only be read as .xlsx or .xls.")


# --- the lists ----------------------------------------------------------------------------------

def test_customers_and_health(client):
    entry = [c for c in client.get("/api/customers").json()["customers"] if c["id"] == "dockers"][0]
    assert entry["accounts"] == [{"id": "liverpool", "name": "Liverpool"}]
    assert entry["accounts_coming"] == ["IAC", "RETRO", "ORBICO", "KARMA", "BR", "MODALUX"]
    assert entry["extra_fields"] == ["po", "upc"]
    health = client.get("/api/health").json()
    assert health["customers"]["dockers"] == {"ready": True, "tool": "dockers-so 1.0.0", "error": None}
