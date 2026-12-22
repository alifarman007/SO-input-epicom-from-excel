"""Send to Epicoms: POST /api/epicoms/check (the version an upload becomes, what changed since the version sent last)
and POST /api/epicoms/send (test mode: the portal keeps what is sent in its test store, a temporary folder here)."""

from __future__ import annotations

import json
import logging
import threading
from pathlib import Path
from typing import Any

import pytest

from conftest import DUNNES_ORDER, WALMART_2517, error_of, sample, upload
from so_portal import app as app_module
from so_portal.epicoms import compare, identity, key_fields, line_key

LINES = [{"po": "87804", "style": "2517200", "colour": "DENIM", "size": "8", "delivery_date": None, "quantity": 274},
         {"po": "87804", "style": "2517200", "colour": "DENIM", "size": "10", "delivery_date": None, "quantity": 592},
         {"po": "87808", "style": "2517200", "colour": "STONE", "size": "18", "delivery_date": None, "quantity": 15}]


def report(lines: list[dict[str, Any]], customer: str = "dunnes", status: str = "PASS", **extra: Any) -> dict[str, Any]:
    """The page's JSON for these order lines (what Send to Epicoms sends)."""
    return {"customer": customer, "customer_name": customer.title(), "status": status, "file": "order.xlsx",
            **extra, "orders": lines}


def with_file_no(lines: list[dict[str, Any]], file_no: str = "EPVN-01867") -> list[dict[str, Any]]:
    return [{**line, "file_no": file_no} for line in lines]


@pytest.fixture
def store(tmp_path) -> Path:
    return tmp_path / "store"


@pytest.fixture
def ep(make_client, store, tmp_path):
    """A portal whose Epicoms test store is a temporary folder (and whose Amazon master data is not loaded)."""
    return make_client(epicoms_store=store, amazon_master=tmp_path / "no-masters")


def check(client, lines, customer="dunnes", **extra):
    response = client.post("/api/epicoms/check", json={"customer": customer, "orders": lines, **extra})
    assert response.status_code == 200, response.text
    return response.json()


def send(client, lines, so_id=None, version=1, **report_fields):
    return client.post("/api/epicoms/send", json={"so_id": so_id, "version": version,
                                                  "report": report(lines, **report_fields)})


# --- what makes two lines the same line -------------------------------------------------------------------------

def test_line_key_ignores_case_spaces_empty_fields_and_number_forms():
    a = {"po": "87804", "style": "2517200", "colour": "Denim ", "size": "8", "delivery_date": None, "quantity": 1}
    b = {"po": 87804, "style": "2517200", "colour": " DENIM", "size": 8.0, "quantity": 99, "file_no": "EPVN-1"}
    assert line_key(a) == line_key(b)
    assert line_key(a) != line_key({**a, "size": "10"})
    assert line_key({**a, "upc": None}) == line_key({**a, "upc": ""}) == line_key(a)


def test_walmart_page_line_and_api_line_are_the_same_line():
    page = {"source": "STORE_IS", "style": "HQ1", "colour": "BLUE", "size": "5", "delivery_date": "2026-09-25",
            "in_store_date": "2026-12-14", "quantity": 28, "file_no": "EPVN-1"}
    api = {"source": "STORE_IS", "style": "HQ1", "colour": "BLUE", "size": "5", "delivery_date": "2026-12-14",
           "quantity": 30}
    assert line_key(page) == line_key(api)
    assert "delivery_date" not in key_fields(page) and key_fields(page)["in_store_date"] == "2026-12-14"


def test_identity_is_style_with_its_order():
    lines = [{"po": "1", "style": "a"}, {"order_plan_number": "77", "style": "B"}, {"style": "c"}, {"style": None}]
    assert identity(lines) == {("1", "A"), ("77", "B"), ("", "C")}


def test_compare_counts_and_carry():
    before = with_file_no(LINES)
    after = [dict(LINES[0], quantity=300), dict(LINES[2]), dict(LINES[1], size="12", quantity=40)]
    result = compare(before, after)
    assert result["summary"] == {"lines_before": 3, "lines_after": 3, "unchanged": 1, "changed": 1, "added": 1,
                                 "removed": 1, "quantity_before": 881, "quantity_after": 355, "difference": -526}
    changes = {c["change"]: c for c in result["changes"]}
    assert [c["change"] for c in result["changes"]] == ["changed", "added", "removed"]
    assert changes["changed"]["lines"] == [0] and changes["changed"]["difference"] == 26
    assert changes["changed"]["quantity_before"] == 274 and changes["changed"]["file_no_before"] == "EPVN-01867"
    assert changes["added"]["lines"] == [2] and changes["added"]["key"]["size"] == "12"
    assert changes["removed"]["lines"] == [] and changes["removed"]["quantity_after"] == 0
    assert changes["removed"]["key"] == {k: v for k, v in LINES[1].items() if k != "quantity"}
    assert result["carry"] == [{"file_no": "EPVN-01867", "delivery_date": None},
                               {"file_no": "EPVN-01867", "delivery_date": None}, None]


def test_compare_adds_up_lines_with_the_same_key_and_floats():
    before = [dict(LINES[0], quantity=0.1), dict(LINES[0], quantity=0.2)]
    after = [dict(LINES[0], quantity=0.3)]
    result = compare(before, after)
    assert result["summary"]["unchanged"] == 1 and result["changes"] == []
    assert result["summary"]["quantity_before"] == 0.3


def test_compare_gives_back_walmart_delivery_dates():
    before = [{"source": "STORE_IS", "style": "HQ1", "colour": "BLUE", "size": "5", "delivery_date": "2026-09-25",
               "in_store_date": "2026-12-14", "quantity": 28, "file_no": "EPVN-1"}]
    after = [{**before[0], "delivery_date": None, "file_no": None}]
    assert compare(before, after)["carry"] == [{"file_no": "EPVN-1", "delivery_date": "2026-09-25"}]


# --- the routes ---------------------------------------------------------------------------------------------------

def test_new_order_is_version_1(ep, store):
    body = check(ep, LINES)
    assert body == {"mode": "test", "customer": "dunnes", "account": None, "found": False, "so_id": None, "version": 1,
                    "previous": None, "summary": None, "changes": [], "carry": None}
    assert not store.exists()                                   # a check saves nothing


def test_send_then_the_same_order_again_is_version_2(ep, store):
    sent = send(ep, with_file_no(LINES))
    assert sent.status_code == 200, sent.text
    body = sent.json()
    assert body["status"] == "SENT" and body["mode"] == "test" and body["so_id"] == "TEST-DUNNES-0001"
    assert body["version"] == 1 and body["lines"] == 3 and body["quantity"] == 881 and body["file"] == "order.xlsx"
    assert "test mode" in body["message"]
    folder = store / "dunnes" / "TEST-DUNNES-0001"
    assert sorted(p.name for p in folder.iterdir()) == ["so.json", "v1.json"]
    so = json.loads((folder / "so.json").read_text(encoding="utf-8"))
    assert so["identity"] == [["87804", "2517200"], ["87808", "2517200"]]
    assert [v["version"] for v in so["versions"]] == [1]
    saved = json.loads((folder / "v1.json").read_text(encoding="utf-8"))
    assert saved["report"]["orders"] == with_file_no(LINES)        # what was sent, as it was sent

    again = check(ep, LINES)                                     # the same order, without file numbers yet
    assert again["found"] and again["so_id"] == "TEST-DUNNES-0001" and again["version"] == 2
    assert again["previous"]["version"] == 1 and again["previous"]["lines"] == 3
    assert again["previous"]["quantity"] == 881 and again["previous"]["file"] == "order.xlsx"
    assert again["summary"]["unchanged"] == 3 and again["changes"] == []
    assert [c["file_no"] for c in again["carry"]] == ["EPVN-01867"] * 3


def test_changes_since_the_version_sent_last(ep):
    assert send(ep, with_file_no(LINES)).status_code == 200
    revised = [dict(LINES[0], quantity=294), dict(LINES[2], quantity=25)]          # size 10 dropped
    body = check(ep, revised)
    assert body["version"] == 2
    assert [(c["change"], c["key"]["size"], c["difference"]) for c in body["changes"]] == [
        ("changed", "8", 20), ("changed", "18", 10), ("removed", "10", -592)]
    assert send(ep, revised, so_id="TEST-DUNNES-0001", version=2).status_code == 200
    back = check(ep, LINES)                                      # compared with version 2 now
    assert back["version"] == 3 and back["previous"]["version"] == 2
    assert [(c["change"], c["key"]["size"]) for c in back["changes"]] == [("changed", "8"), ("added", "10"),
                                                                           ("changed", "18")]


def test_version_conflicts(ep, store):
    assert send(ep, LINES).status_code == 200
    stale = send(ep, LINES)                                      # the page still thinks it is a new order
    body = error_of(stale, 409, "VERSION_CONFLICT")
    assert "TEST-DUNNES-0001" in body["error"]["message"] and "version 2" in body["error"]["message"]
    assert body["customer"] == "dunnes"
    error_of(send(ep, LINES, so_id="TEST-DUNNES-0001", version=3), 409, "VERSION_CONFLICT")
    error_of(send(ep, LINES, so_id="TEST-DUNNES-0009", version=2), 409, "VERSION_CONFLICT")
    assert send(ep, LINES, so_id="TEST-DUNNES-0001", version=2).status_code == 200
    for path in sorted(store.rglob("*"), reverse=True):          # the store is emptied by hand
        path.unlink() if path.is_file() else path.rmdir()
    gone = error_of(send(ep, LINES, so_id="TEST-DUNNES-0001", version=3), 409, "VERSION_CONFLICT")
    assert "no longer in the Epicoms test store" in gone["error"]["message"]
    assert send(ep, LINES).json()["version"] == 1                # ...so it is a new order again


def test_only_a_pass_result_with_lines_is_sent(ep, store):
    body = error_of(send(ep, LINES, status="CHECK FAILED"), 422, "NOT_SENDABLE")
    assert "CHECK FAILED" in body["error"]["message"] and body["file"] == "order.xlsx"
    error_of(send(ep, []), 422, "NOT_SENDABLE")
    assert not store.exists()


@pytest.mark.parametrize("body, text", [
    ("[1, 2]", "JSON object"),
    ('{"customer": "dunnes", "orders": "x"}', "list of order lines"),
    ('{"customer": "dunnes", "orders": [1]}', "orders[0] is not an order line"),
    ('{"customer": "dunnes", "orders": [{"quantity": "5"}]}', "orders[0].quantity is not a number"),
    ('{"customer": "dunnes", "orders": [{"quantity": true}]}', "orders[0].quantity is not a number"),
    ('{"customer": "auto", "orders": []}', "Say which customer"),
    ('{"customer": 5, "orders": []}', "'customer' must be a text"),
    ('{"customer": "dunnes", "account": "liverpool", "orders": []}', "Dockers only"),
    ('{"customer": "dockers", "account": "iac", "orders": []}', "account:"),
    ('{"customer": "dunnes", "orders": [{"quantity": NaN}]}', "not JSON"),
    ("{nope", "not JSON"),
    ("", "not JSON"),
])
def test_check_refuses_a_bad_body(ep, body, text):
    response = ep.post("/api/epicoms/check", content=body.encode(), headers={"Content-Type": "application/json"})
    found = error_of(response, 400, "BAD_REQUEST")
    assert text in found["error"]["message"], found


@pytest.mark.parametrize("body, text", [
    ({"so_id": None, "version": 1}, "'report'"),
    ({"so_id": None, "version": 0, "report": report(LINES)}, "'version'"),
    ({"so_id": None, "version": True, "report": report(LINES)}, "'version'"),
    ({"so_id": 7, "version": 1, "report": report(LINES)}, "'so_id'"),
    ({"so_id": "  ", "version": 1, "report": report(LINES)}, "'so_id'"),
    ({"so_id": None, "version": 1, "report": {**report(LINES), "orders": None}}, "report.orders"),
])
def test_send_refuses_a_bad_body(ep, store, body, text):
    found = error_of(ep.post("/api/epicoms/send", json=body), 400, "BAD_REQUEST")
    assert text in found["error"]["message"], found
    assert not store.exists()


def test_unknown_customer(ep):
    error_of(ep.post("/api/epicoms/check", json={"customer": "zara", "orders": []}), 400, "INVALID_CUSTOMER")


def test_too_large(ep, monkeypatch):
    monkeypatch.setattr(app_module, "EPICOMS_MAX_BODY", 1000)
    body = error_of(ep.post("/api/epicoms/check", json={"customer": "dunnes", "orders": LINES * 20}), 413,
                    "REQUEST_TOO_LARGE")
    assert body["error"]["hint"]


def test_customers_and_accounts_are_apart(ep):
    assert send(ep, LINES).status_code == 200
    assert check(ep, LINES, customer="walmart")["version"] == 1           # another customer
    dockers = [{**line, "upc": "1"} for line in LINES]
    first = send(ep, dockers, customer="dockers", account="liverpool")
    assert first.json()["so_id"] == "TEST-DOCKERS-0001" and first.json()["account"] == "liverpool"
    assert check(ep, dockers, customer="dockers", account="liverpool")["version"] == 2
    assert check(ep, dockers, customer="dockers")["version"] == 2         # (empty account = liverpool)


def test_the_order_that_shares_the_most_styles_is_chosen(ep):
    one = [dict(LINES[0], po="1", style="A"), dict(LINES[0], po="1", style="B")]
    two = [dict(LINES[0], po="1", style="B"), dict(LINES[0], po="1", style="C"), dict(LINES[0], po="1", style="D")]
    assert send(ep, one).json()["so_id"] == "TEST-DUNNES-0001"
    assert send(ep, [dict(LINES[0], po="2", style="X")]).json()["so_id"] == "TEST-DUNNES-0002"
    assert send(ep, two, so_id="TEST-DUNNES-0001", version=2).status_code == 200   # B is shared: a revision of 0001
    upload_lines = [dict(LINES[0], po="2", style="X"), dict(LINES[0], po="1", style="C"), dict(LINES[0], po="1", style="D")]
    assert check(ep, upload_lines)["so_id"] == "TEST-DUNNES-0001"          # 2 shared with 0001, 1 with 0002
    assert check(ep, [dict(LINES[0], po="9", style="A")])["version"] == 1  # another PO: another order


def test_a_damaged_sales_order_is_left_out(ep, store, caplog):
    assert send(ep, LINES).status_code == 200
    (store / "dunnes" / "TEST-DUNNES-0001" / "so.json").write_text("{not json", encoding="utf-8")
    with caplog.at_level(logging.WARNING, logger="so_portal"):
        assert check(ep, LINES)["version"] == 1
    assert any("left out" in r.getMessage() for r in caplog.records)
    assert send(ep, LINES).json()["so_id"] == "TEST-DUNNES-0002"           # no number is used twice


def test_a_missing_version_file_is_an_epicoms_error(ep, store):
    assert send(ep, LINES).status_code == 200
    (store / "dunnes" / "TEST-DUNNES-0001" / "v1.json").unlink()
    body = error_of(ep.post("/api/epicoms/check", json={"customer": "dunnes", "orders": LINES}), 503, "EPICOMS_ERROR")
    assert "SO_PORTAL_EPICOMS_STORE" in body["error"]["hint"]


def test_two_sends_at_once_make_one_version(ep, store):
    answers: list[int] = []

    def go() -> None:
        answers.append(send(ep, LINES).status_code)

    threads = [threading.Thread(target=go) for _ in range(6)]
    for thread in threads:
        thread.start()
    for thread in threads:
        thread.join()
    assert sorted(answers) == [200, 409, 409, 409, 409, 409]
    so = json.loads((store / "dunnes" / "TEST-DUNNES-0001" / "so.json").read_text(encoding="utf-8"))
    assert [v["version"] for v in so["versions"]] == [1]


def test_logged(ep, caplog):
    with caplog.at_level(logging.INFO, logger="so_portal"):
        send(ep, LINES)
        check(ep, LINES)
        send(ep, LINES)
    lines = [r.getMessage() for r in caplog.records if r.getMessage().startswith("epicoms-")]
    assert lines[0].startswith("epicoms-send customer=dunnes so=TEST-DUNNES-0001 version=1 lines=3 units=881 result=SENT")
    assert lines[1].startswith("epicoms-check customer=dunnes so=TEST-DUNNES-0001 version=2 changed=0 added=0 removed=0")
    assert lines[2].startswith("epicoms-send customer=dunnes result=VERSION_CONFLICT")


def test_in_the_api_docs(ep):
    paths = ep.get("/openapi.json").json()["paths"]
    for path in ("/api/epicoms/check", "/api/epicoms/send"):
        operation = paths[path]["post"]
        assert "application/json" in operation["requestBody"]["content"]
        assert {"409", "422", "503"} <= set(operation["responses"])


# --- with real files ----------------------------------------------------------------------------------------------

def test_dunnes_file_sent_then_revised(ep):
    first = upload(ep, sample(DUNNES_ORDER), customer="dunnes").json()
    assert first["status"] == "PASS"
    assert check(ep, first["orders"])["version"] == 1
    assert ep.post("/api/epicoms/send", json={"so_id": None, "version": 1,
                                              "report": {**first, "orders": with_file_no(first["orders"])}}).status_code == 200
    revised = [dict(line) for line in first["orders"]]
    revised[0]["quantity"] += 20
    body = check(ep, revised)
    assert body["version"] == 2 and body["summary"]["changed"] == 1 and body["summary"]["unchanged"] == 23
    assert body["changes"][0]["key"] == {k: v for k, v in first["orders"][0].items() if k != "quantity"}
    assert all(c and c["file_no"] == "EPVN-01867" for c in body["carry"])


def test_walmart_page_lines_match_the_sent_ones(ep):
    first = upload(ep, sample(WALMART_2517), customer="walmart").json()
    # the page keeps the file's date as in_store_date and works out the delivery date
    page = [{**{k: v for k, v in o.items() if k != "delivery_date"}, "delivery_date": "2026-09-01",
             "in_store_date": o["delivery_date"], "file_no": "EPVN-2"} for o in first["orders"]]
    assert ep.post("/api/epicoms/send", json={"so_id": None, "version": 1,
                                              "report": {**first, "orders": page}}).status_code == 200
    fresh = [{**{k: v for k, v in o.items() if k != "delivery_date"}, "delivery_date": None,
              "in_store_date": o["delivery_date"]} for o in first["orders"]]
    body = check(ep, fresh, customer="walmart")
    assert body["version"] == 2 and body["changes"] == []
    assert {c["delivery_date"] for c in body["carry"]} == {"2026-09-01"}
    assert check(ep, first["orders"], customer="walmart")["changes"] == []   # the API's lines (delivery_date = in store)


# --- found in review ----------------------------------------------------------------------------------------------

def test_checks_while_sending_never_fail(ep, store):
    """Windows cannot replace so.json while another thread reads it: reads and writes take turns (the lock)."""
    other = [dict(LINES[0], po="555", style="OTHER")]
    assert send(ep, other).status_code == 200                     # an order the checks look at
    assert send(ep, LINES).status_code == 200
    problems: list[str] = []
    done = threading.Event()

    def checking() -> None:
        while not done.is_set():
            body = ep.post("/api/epicoms/check", json={"customer": "dunnes", "orders": other})
            if body.status_code != 200 or body.json()["version"] != 2:
                problems.append(body.text[:200])

    readers = [threading.Thread(target=checking) for _ in range(2)]
    for reader in readers:
        reader.start()
    try:
        for version in range(2, 22):
            answer = send(ep, [dict(LINES[0], quantity=version)], so_id="TEST-DUNNES-0002", version=version)
            if answer.status_code != 200:
                problems.append(answer.text[:200])
    finally:
        done.set()
        for reader in readers:
            reader.join()
    assert problems == []
    so = json.loads((store / "dunnes" / "TEST-DUNNES-0002" / "so.json").read_text(encoding="utf-8"))
    assert [v["version"] for v in so["versions"]] == list(range(1, 22))


@pytest.mark.parametrize("body", [
    b'{"customer": "dunnes", "orders": [{"style": "A", "quantity": 1' + b"0" * 400 + b"}]}",
    b'{"customer": "dunnes", "orders": [{"style": "A", "quantity": 1000000000001}]}',
    b'{"customer": "dunnes", "orders": [{"style": "A", "size": 1e400, "quantity": 1}]}',
    b'{"customer": "dunnes", "orders": [{"style": "A", "quantity": -1e400}]}',
])
def test_numbers_too_large_are_refused(ep, body):
    error_of(ep.post("/api/epicoms/check", content=body, headers={"Content-Type": "application/json"}), 400,
             "BAD_REQUEST")


def test_big_quantities_still_add_up(ep):
    lines = [dict(LINES[0], quantity=1_000_000_000_000), dict(LINES[1], quantity=1_000_000_000_000)]
    assert send(ep, lines).json()["quantity"] == 2_000_000_000_000
    assert check(ep, lines)["summary"]["quantity_before"] == 2_000_000_000_000


def test_sent_in_the_same_second_the_later_one_wins(ep, monkeypatch):
    from so_portal import epicoms
    monkeypatch.setattr(epicoms, "_now", lambda: "2026-12-20T10:00:00+06:00")
    assert send(ep, [dict(LINES[0], po="1", style="T1")]).json()["so_id"] == "TEST-DUNNES-0001"
    assert send(ep, [dict(LINES[0], po="1", style="T2")]).json()["so_id"] == "TEST-DUNNES-0002"
    assert check(ep, [dict(LINES[0], po="1", style="T1"), dict(LINES[0], po="1", style="T2")])["so_id"] == "TEST-DUNNES-0002"


def test_a_failed_first_send_leaves_nothing(ep, store, monkeypatch):
    from so_portal import epicoms
    real = epicoms._write_json

    def failing(path, data, **kwargs):
        if path.name == "so.json":
            raise OSError("disk full")
        real(path, data, **kwargs)

    monkeypatch.setattr(epicoms, "_write_json", failing)
    body = error_of(send(ep, LINES), 503, "EPICOMS_ERROR")
    assert body["customer"] == "dunnes" and "disk full" in body["error"]["message"]
    assert list((store / "dunnes").iterdir()) == []
    monkeypatch.setattr(epicoms, "_write_json", real)
    assert send(ep, LINES).json()["so_id"] == "TEST-DUNNES-0001"
