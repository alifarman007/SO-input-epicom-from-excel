"""Kiabi (the order of one style, sheet 'Sheet'): POST /api/extract, the style field, the customer lists."""

from __future__ import annotations

import logging

import pytest

from conftest import (DUNNES_ORDER, KIABI_FKS27, KIABI_FSW26, dockers_liverpool, error_of, kiabi_order, sample,
                      uniqlo_rm, upload, upload2, workbook)
from so_portal import detect
from so_portal.detect import inspect_workbook

LINES = [{"shipment": "005", "style": "ST1", "colour": "GREY", "size": "34", "delivery_date": "2027-01-05", "quantity": 1},
         {"shipment": "005", "style": "ST1", "colour": "GREY", "size": "36", "delivery_date": "2027-01-05", "quantity": 2},
         {"shipment": "005", "style": "ST1", "colour": "BLUE", "size": "34", "delivery_date": "2027-01-05", "quantity": 3},
         {"shipment": "006", "style": "ST1", "colour": "GREY", "size": "34", "delivery_date": "2027-02-09", "quantity": 4}]


def post(client, data, style: str | None = None, customer: str = "kiabi", name: str = "order.xlsx"):
    form = {"customer": customer}
    if style is not None:
        form["style"] = style
    return client.post("/api/extract", files={"file": (name, data)}, data=form)


# --- the two sample files -----------------------------------------------------------------------

@pytest.mark.parametrize("customer", ["kiabi", "auto", None])
@pytest.mark.parametrize("path, style, status, lines, units, confirmed, first", [
    # (30 of its rows wait for the supplier to accept a change: their sizes are not those of the confirmed quantity)
    (KIABI_FKS27, "FKS27SDBROD", "CHECK FAILED", 100, 103339, 190692, ("005", "DBL DAISY", "3A", "2027-02-02", 349)),
    (KIABI_FSW26, "FSW26PBAGGY", "PASS", 336, 125162, 125162, ("007", "ACID_GREY", "34", "2026-10-27", 190))])
def test_sample_files(client, customer, path, style, status, lines, units, confirmed, first):
    response = upload(client, sample(path), customer=customer)
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body)[:8] == ["customer", "customer_name", "detected", "status", "message", "file", "style",
                              "style_in_file_name"]
    assert (body["customer"], body["customer_name"], body["detected"]) == ("kiabi", "Kiabi", customer != "kiabi")
    assert (body["status"], body["style"], body["style_in_file_name"]) == (status, style, style)
    totals = body["totals"]
    assert (totals["lines"], totals["quantity"], totals["confirmed_quantity"]) == (lines, units, confirmed)
    assert body["orders"][0] == dict(zip(["shipment", "style", "colour", "size", "delivery_date", "quantity"],
                                         [first[0], style, *first[1:]]))


# --- the style field ----------------------------------------------------------------------------

@pytest.mark.parametrize("style", ["ST1", " st1 ", "ST1@EA1601"])
def test_the_style_typed(client, style, caplog):
    with caplog.at_level(logging.INFO, logger="so_portal"):
        body = post(client, kiabi_order(), style).json()
    assert (body["status"], body["orders"], body["style_in_file_name"], body["warnings"]) == ("PASS", LINES, None, [])
    line = [r.getMessage() for r in caplog.records if r.getMessage().startswith("extract ")][-1]
    assert "customer=kiabi file='order.xlsx'" in line and "result=PASS lines=4 units=10" in line


@pytest.mark.parametrize("style", [None, "", "  ", "@EA1601"])
def test_no_style_typed(client, style):
    body = error_of(post(client, kiabi_order(), style), 400, "STYLE_MISSING")
    assert body["error"]["message"] == ("Kiabi files do not have the style number in them, and the file name 'order.xlsx' "
                                        "does not have it either.")
    assert (body["customer"], body["file"]) == ("kiabi", "order.xlsx")
    body = post(client, kiabi_order(), style, name="FSW26PBAGGY (1).xlsx").json()
    assert (body["style"], body["orders"][0]["style"]) == ("FSW26PBAGGY", "FSW26PBAGGY")


def test_another_style_than_the_file_name(client):
    body = post(client, kiabi_order(), "ST1", name="FKS27SDBROD@EA1601.xlsx").json()
    assert (body["status"], body["orders"], body["style_in_file_name"]) == ("PASS", LINES, "FKS27SDBROD")
    assert [w["code"] for w in body["warnings"]] == ["STYLE_NOT_AS_FILE_NAME"]


@pytest.mark.parametrize("style", ["-", "X" * 41])
def test_not_a_style_number(client, style):
    body = error_of(post(client, kiabi_order(), style), 400, "BAD_REQUEST")
    assert body["error"]["message"].startswith("style: ")


def test_a_style_for_another_customer(client):
    body = error_of(post(client, dockers_liverpool(), "ST1", customer="dockers"), 400, "BAD_REQUEST")
    assert "it is for Kiabi only" in body["error"]["message"]
    assert post(client, dockers_liverpool(), " ", customer="dockers").status_code == 200


# --- whose file it is ---------------------------------------------------------------------------

def test_detected_by_the_headings_of_its_sheet(client):
    assert inspect_workbook(kiabi_order(), "x.xlsx")[1].candidates == ["kiabi"]
    assert inspect_workbook(workbook({"Sheet": [["Shipment", "Colorway"]]}), "x.xlsx")[1].candidates == []
    body = error_of(post(client, kiabi_order(), customer="dockers"), 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == "This file looks like a Kiabi Order Commit file, but Dockers was chosen."
    # another customer's file with a sheet named "Sheet" is still that customer's
    dockers = workbook({"Sheet": [[], ["Style", "Color", "SIZE", "Delivery Date", "Final QTY"],
                                  ["A1", "NAVY", 3030, "30/09/2026", 5]]})
    assert upload(client, dockers, customer="dockers").json()["totals"]["quantity"] == 5


def test_a_big_workbook_is_not_opened_to_look_for_kiabis_headings(monkeypatch):
    monkeypatch.setattr(detect, "KIABI_MAX_BYTES", len(kiabi_order()) - 1)
    assert inspect_workbook(kiabi_order(), "x.xlsx")[1].candidates == []


def test_a_renamed_sheet_is_read_when_kiabi_is_chosen(client):
    assert post(client, kiabi_order("Plan"), "ST1").json()["orders"] == LINES
    error_of(post(client, kiabi_order("Plan"), "ST1", customer="auto"), 422, "CUSTOMER_NOT_DETECTED")


def test_the_wrong_file(client):
    body = error_of(post(client, sample(DUNNES_ORDER).read_bytes(), "ST1"), 422, "WRONG_CUSTOMER")
    assert body["customer"] == "kiabi"
    for style in ("ST1", None):            # not a Kiabi file at all: said at once, not after a style was asked for
        body = error_of(post(client, workbook({"Sheet1": [["Style", "Units"]]}), style), 422, "INVALID_FILE")
    assert "has the headings Shipment, Colorway, Purchase Plan Size Breakdown Qty, FCR Negotiated Date (*), Supplier " \
           "Confirmed Qty in" in body["error"]["message"]
    assert body["error"]["hint"] == "Check that this is a Kiabi Order Commit file."
    body = error_of(upload2(client, ("FSW26PBAGGY.xlsx", kiabi_order()), ("b.xlsx", kiabi_order()), customer="kiabi"), 400,
                    "BAD_REQUEST")
    assert "Kiabi sends one file" in body["error"]["message"]
    body = error_of(upload2(client, ("rm.xlsx", uniqlo_rm()), ("k.xlsx", kiabi_order())), 422, "WRONG_CUSTOMER")
    assert "looks like a Kiabi Order Commit file" in body["error"]["message"]


# --- send to Epicoms ----------------------------------------------------------------------------

def test_the_same_style_again_is_the_next_version(make_client, tmp_path):
    """The style typed is what an order is known by: another style is another sales order. A line is told apart by its
    shipment too."""
    portal = make_client(epicoms_store=tmp_path / "store", amazon_master=tmp_path)
    report = post(portal, kiabi_order(), "ST1").json()
    sent = portal.post("/api/epicoms/send", json={"so_id": None, "version": 1, "report": report})
    assert sent.status_code == 200 and sent.json()["so_id"] == "TEST-KIABI-0001", sent.text
    changed = [{**line, "quantity": 9} if line["shipment"] == "006" else line for line in LINES]
    again = portal.post("/api/epicoms/check", json={"customer": "kiabi", "orders": changed}).json()
    assert (again["version"], again["summary"]["changed"], again["summary"]["unchanged"]) == (2, 1, 3)
    assert again["changes"][0]["key"]["shipment"] == "006"
    other = post(portal, kiabi_order(), "ST2").json()
    assert portal.post("/api/epicoms/check", json={"customer": "kiabi", "orders": other["orders"]}).json()["version"] == 1
