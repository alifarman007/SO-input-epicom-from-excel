"""Quince: one forecast file (sheet 'Detail') with the units per style and colour, but no sizes. The size
ratio (% per size, which Quince sends by mail) comes in the form field 'size_ratio' (JSON) and splits each
colour's units into sizes; without it there are no order lines (200, CHECK FAILED, SIZE_RATIO_MISSING)."""

from __future__ import annotations

import json
import logging
from datetime import datetime
from pathlib import Path
from typing import Any

import pytest

from conftest import (DUNNES_ORDER, QUINCE_FILE, WALMART_2517, amazon_commit, error_of, quince_forecast, sample,
                      uniqlo_fg, uniqlo_rm, upload2, workbook)
from so_portal import detect
from so_portal.customers import RATIO_HINT, Registry
from so_portal.errors import PortalError
from test_file_numbers import files_client, service, success  # noqa: F401 (the fake CIMS service and its fixtures)

RESPONSE_KEYS = ["customer", "customer_name", "detected", "status", "message", "file", "orders", "totals",
                 "size_ratio", "validation", "errors", "warnings", "styles", "source", "schema_version", "tool",
                 "generated_at"]
LINE_KEYS = ["style", "colour", "size", "delivery_date", "quantity"]
MAIL_RATIO = {"*": {"XS": 10.3, "S": 29.5, "M": 32.2, "L": 19.5, "XL": 8.5, "XXL": 0, "XXXL": 0}}   # the buyer's mail
SMALL_RATIO = {"*": {"S": 40, "M": 60}}
# quince_forecast() split by SMALL_RATIO: ST100 Navy 100 -> 40 + 60; ST200 Black 7 -> 2.8 + 4.2 -> 3 + 4
SMALL_LINES = [("ST100", "Navy", "S", "2026-12-01", 40), ("ST100", "Navy", "M", "2026-12-01", 60),
               ("ST200", "Black", "S", "2026-12-01", 3), ("ST200", "Black", "M", "2026-12-01", 4)]


def extract(client, data: bytes | Path, name: str | None = None, *, size_ratio: Any = None,
            customer: str | None = "auto"):
    """POST /api/extract with one file (a sample path or bytes) and the field 'size_ratio': a dict or list
    is sent as JSON, a text as it is; None: no field."""
    if isinstance(data, Path):
        name, data = name or data.name, sample(data).read_bytes()
    form = {} if customer is None else {"customer": customer}
    if size_ratio is not None:
        form["size_ratio"] = size_ratio if isinstance(size_ratio, str) else json.dumps(size_ratio)
    return client.post("/api/extract", files={"file": (name or "forecast.xlsx", data)}, data=form)


def lines_of(body: dict[str, Any]) -> list[tuple[Any, ...]]:
    return [tuple(line[key] for key in LINE_KEYS) for line in body["orders"]]


# --- the sample file -----------------------------------------------------------------------------

@pytest.mark.parametrize("customer", ["auto", "quince"])
def test_sample_file_without_size_ratio(client, customer):
    """The file has no sizes: without a size ratio there are no order lines yet (a report, not an HTTP error)."""
    response = extract(client, QUINCE_FILE, customer=customer)
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body) == RESPONSE_KEYS
    assert (body["customer"], body["customer_name"], body["detected"]) == ("quince", "Quince", customer == "auto")
    assert (body["status"], body["file"], body["orders"], body["size_ratio"]) == \
        ("CHECK FAILED", QUINCE_FILE.name, [], None)
    assert body["totals"] == {"lines": 0, "quantity": 0, "styles": 0, "delivery_dates": 0, "file_quantity": 90_388}
    assert [e["code"] for e in body["errors"]] == ["SIZE_RATIO_MISSING"]
    assert body["errors"][0]["message"].startswith("The file has no sizes and no size ratio was given")
    assert body["validation"]["not_split_quantity"] == 90_388


@pytest.mark.parametrize("customer", ["auto", "quince"])
def test_sample_file_with_size_ratio(client, customer):
    """The ratio of the buyer's mail: each colour of the 13 styles with units split into XS..XL (0%: no line)."""
    response = extract(client, QUINCE_FILE, size_ratio=MAIL_RATIO, customer=customer)
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body) == RESPONSE_KEYS
    assert (body["customer"], body["detected"], body["status"], body["tool"]) == \
        ("quince", customer == "auto", "PASS", "quince-so 1.0.0")
    assert (body["errors"], body["warnings"], body["validation"]["failures"]) == ([], [], [])
    assert body["totals"] == {"lines": 330, "quantity": 90_388, "styles": 13, "delivery_dates": 1,
                              "file_quantity": 90_388}
    assert len(body["orders"]) == 330 and sum(o["quantity"] for o in body["orders"]) == 90_388
    assert list(body["orders"][0]) == LINE_KEYS                                # no extra fields for Quince
    assert lines_of(body)[:6] == [("W-LKT-54", "White", "XS", "2026-12-01", 222),
                                  ("W-LKT-54", "White", "S", "2026-12-01", 636),
                                  ("W-LKT-54", "White", "M", "2026-12-01", 695),
                                  ("W-LKT-54", "White", "L", "2026-12-01", 421),
                                  ("W-LKT-54", "White", "XL", "2026-12-01", 183),      # 2,157 in all
                                  ("W-LKT-54", "True Black", "XS", "2026-12-01", 226)]
    assert {o["size"] for o in body["orders"]} == {"XS", "S", "M", "L", "XL"}
    assert {o["delivery_date"] for o in body["orders"]} == {"2026-12-01"}     # Export Date 1/12/2026, day first
    assert "W-LKT-10189" not in {o["style"] for o in body["orders"]}          # 0 units in May 27
    assert body["size_ratio"] == MAIL_RATIO
    for style in body["styles"]:                                               # each colour keeps its units
        for colour in style["colours"]:
            assert sum(s["quantity"] for s in colour["sizes"] or []) == colour["quantity"]
    source = body["source"]
    assert (source["sheet"], source["header_row"], source["rows"]) == ("Detail", 7, 176)
    assert (source["quantity_column"]["header"], source["quantity_column"]["quantity"]) == ("May 27 (Units)", 90_388)
    assert source["export_date"] == {"cell": "B3", "text": "1/12/2026", "date": "2026-12-01",
                                     "read_as": "day/month/year"}
    assert source["attributes"] == {"Open POs": 233, "Req Receipts": 90_155}


def test_style_ratio_and_every_style(client):
    """A style's own ratio wins over "*" (the style is matched ignoring case and spaces)."""
    body = extract(client, QUINCE_FILE, size_ratio={" w-lkt-54 ": {"S": 50, "M": 50}, **MAIL_RATIO}).json()
    assert (body["status"], body["totals"]["lines"], body["totals"]["quantity"]) == ("PASS", 309, 90_388)
    w54 = [line for line in lines_of(body) if line[0] == "W-LKT-54"]
    assert len(w54) == 14 and {line[2] for line in w54} == {"S", "M"}
    # 2,157 at 50 / 50: the odd unit goes to the size given first
    assert w54[:2] == [("W-LKT-54", "White", "S", "2026-12-01", 1079), ("W-LKT-54", "White", "M", "2026-12-01", 1078)]
    assert lines_of(body)[14] == ("W-LKT-117", "True Black", "XS", "2026-12-01", 29)    # "*" for the other styles
    assert list(body["size_ratio"]) == ["w-lkt-54", "*"]


def test_styles_without_size_ratio(client):
    """Only some styles have a ratio: their lines, and one error that lists the others (not in the lines)."""
    body = extract(client, QUINCE_FILE, size_ratio={"W-LKT-54": {"S": 50, "M": 50}, "W-NOPE-1": {"M": 100}}).json()
    assert body["status"] == "CHECK FAILED"
    assert (body["totals"]["lines"], body["totals"]["quantity"], body["totals"]["file_quantity"]) == (14, 9461, 90_388)
    assert {o["style"] for o in body["orders"]} == {"W-LKT-54"}
    assert [e["code"] for e in body["errors"]] == ["SIZE_RATIO_MISSING"]
    assert body["errors"][0]["message"].startswith("No size ratio for 12 styles with units: W-LKT-117 (640), ")
    assert body["validation"]["not_split_quantity"] == 80_927
    assert [w["code"] for w in body["warnings"]] == ["SIZE_RATIO_UNUSED"]            # W-NOPE-1 is not in the file
    assert "W-NOPE-1" in body["warnings"][0]["message"]


# --- a small synthetic file ------------------------------------------------------------------------

def test_synthetic_file(client, caplog):
    with caplog.at_level(logging.INFO, logger="so_portal"):
        response = extract(client, quince_forecast(), "forecast.xlsx", size_ratio=SMALL_RATIO)
        refused = extract(client, quince_forecast(), "forecast.xlsx", size_ratio={"*": {"S": 40, "M": 50}})
    assert response.status_code == 200, response.text
    body = response.json()
    assert (body["customer"], body["detected"], body["status"], body["file"]) == ("quince", True, "PASS",
                                                                                  "forecast.xlsx")
    assert lines_of(body) == SMALL_LINES
    assert body["styles"][0]["colours"][0]["attributes"] == {"Open POs": 10, "Req Receipts": 90}
    error_of(refused, 400, "BAD_REQUEST")
    lines = [r.getMessage() for r in caplog.records if r.getMessage().startswith("extract ")]
    assert "customer=quince file='forecast.xlsx'" in lines[-2] and "result=PASS lines=4 units=107" in lines[-2]
    assert "customer=quince file='forecast.xlsx'" in lines[-1] and "result=BAD_REQUEST" in lines[-1]


@pytest.mark.parametrize("ratio", [{"*": {"S": "40%", "M": "60,0"}},                      # texts, as typed
                                   {"*": {"S": 39.9, "M": 60}},                           # 99.9: counts as 100
                                   {"ST100": {"S": 40, "M": 60}, "st200": {"S": 40, "M": 60}}])   # per style
def test_size_ratio_spellings(client, ratio):
    body = extract(client, quince_forecast(), size_ratio=ratio).json()
    assert (body["status"], lines_of(body)) == ("PASS", SMALL_LINES)


@pytest.mark.parametrize("export_date, delivery, status, codes", [
    ("1/12/2026", "2026-12-01", "PASS", []),                                  # day first, as in the sample
    (datetime(2026, 12, 1), "2026-12-01", "PASS", []),                        # a date cell
    ("12/15/2026", "2026-12-15", "PASS", ["DATE_READ_MONTH_FIRST"]),          # no month 15: read month first
    (None, None, "CHECK FAILED", ["MISSING_DELIVERY_DATE"]),
    ("soon", None, "CHECK FAILED", ["INVALID_DATE"]),
])
def test_delivery_date_is_the_export_date(client, export_date, delivery, status, codes):
    body = extract(client, quince_forecast(export_date=export_date), size_ratio=SMALL_RATIO).json()
    assert body["status"] == status and len(body["orders"]) == 4
    assert {o["delivery_date"] for o in body["orders"]} == {delivery}
    assert [issue["code"] for issue in body["errors"] + body["warnings"]] == codes


def test_xlsx_with_another_extension(client):
    body = extract(client, quince_forecast(), "forecast.xls", size_ratio=SMALL_RATIO).json()
    assert (body["customer"], body["status"], body["file"]) == ("quince", "PASS", "forecast.xls")


# --- the field size_ratio --------------------------------------------------------------------------

@pytest.mark.parametrize("value", ["", "   ", "null", "{}"])
def test_empty_size_ratio_counts_as_none(client, value):
    """The page may send the field empty: no size ratio, so no order lines (200 CHECK FAILED), not an error."""
    response = extract(client, quince_forecast(), size_ratio=value)
    assert response.status_code == 200, response.text
    body = response.json()
    assert (body["status"], body["orders"], body["totals"]["file_quantity"]) == ("CHECK FAILED", [], 107)
    assert [e["code"] for e in body["errors"]] == ["SIZE_RATIO_MISSING"]
    assert not body["size_ratio"]


def test_size_ratio_not_json(client):
    body = error_of(extract(client, quince_forecast(), "forecast.xlsx", size_ratio="XS=10, S=30, M=60"), 400,
                    "BAD_REQUEST")
    assert body["error"]["message"].startswith("The field 'size_ratio' is not valid JSON (")
    assert body["error"]["hint"] == RATIO_HINT
    assert (body["customer"], body["file"]) == ("quince", "forecast.xlsx")


@pytest.mark.parametrize("ratio, message", [
    ({"*": {"S": 40, "M": 50}}, "The size ratio of every style (*) adds up to 90%, not 100%."),
    ({"*": {"S": "abc", "M": 100}}, "The size ratio of every style (*): S is 'abc', not a percentage from 0 to 100."),
    ({"W-LKT-54": {"S": 60, "M": 60}}, "The size ratio of style W-LKT-54 adds up to 120%, not 100%."),
    ({"*": {"S": -10, "M": 110}}, "The size ratio of every style (*): S is -10, not a percentage from 0 to 100."),
    ({"*": {"S": 0, "M": 0}}, "The size ratio of every style (*) is 0% for every size."),
    ({"*": {"S": 50, " s ": 50}}, "The size ratio of every style (*) has size s twice."),
    ({"*": {}}, 'The size ratio of every style (*) must be an object of sizes and percentages, e.g. {"S": 40, '
                '"M": 60}.'),
    ([10, 30, 60], 'The size ratio must be an object: {"<style>" or "*": {"<size>": <percent>, ...}}.'),
])
def test_size_ratio_refused(client, ratio, message):
    """A size ratio that cannot be used is refused before the extractor runs: 400, nothing is split."""
    body = error_of(extract(client, quince_forecast(), "forecast.xlsx", size_ratio=ratio), 400, "BAD_REQUEST")
    assert body["error"]["message"] == f"size_ratio: {message}"
    assert body["error"]["hint"] == RATIO_HINT
    assert (body["customer"], body["file"]) == ("quince", "forecast.xlsx")


def test_size_ratio_nested_too_deep(client):
    """JSON nested deeper than Python's json module reads is no usable size ratio either: 400 like any other text
    that is not JSON, not an INTERNAL_ERROR (500) with a traceback in the log."""
    response = extract(client, quince_forecast(), "forecast.xlsx", size_ratio="[" * 100_000)
    body = error_of(response, 400, "BAD_REQUEST")
    assert "size_ratio" in body["error"]["message"]
    assert (body["customer"], body["file"]) == ("quince", "forecast.xlsx")


@pytest.mark.parametrize("data, name, customer, customer_name", [
    (WALMART_2517, None, "walmart", "Walmart"),
    (DUNNES_ORDER, None, "dunnes", "Dunnes Stores"),
    (amazon_commit(), "commit.xlsx", "amazon", "Amazon"),
])
def test_size_ratio_for_another_customer(client, data, name, customer, customer_name):
    """Only Quince files lack sizes: a size ratio sent with another customer's file is refused (400)."""
    body = error_of(extract(client, data, name, size_ratio=MAIL_RATIO), 400, "BAD_REQUEST")
    assert body["error"]["message"] == (f"{customer_name} files have sizes, so the field 'size_ratio' is not used "
                                        "for them; it is for Quince only.")
    assert body["error"]["hint"] == "Send the order file without size_ratio."
    assert (body["customer"], body["file"]) == (customer, name or data.name)


def test_size_ratio_for_uniqlo(client):
    files = {"file": ("rm.xlsx", uniqlo_rm()), "file2": ("fg.xlsx", uniqlo_fg())}
    response = client.post("/api/extract", files=files, data={"size_ratio": json.dumps(MAIL_RATIO)})
    body = error_of(response, 400, "BAD_REQUEST")
    assert body["error"]["message"].startswith("Uniqlo files have sizes, so the field 'size_ratio' is not used")
    assert body["customer"] == "uniqlo"


@pytest.mark.parametrize("path", [DUNNES_ORDER, WALMART_2517])
def test_empty_size_ratio_for_another_customer(client, path):
    """The page may always send the field: empty, it changes nothing for the other customers."""
    response = extract(client, path, size_ratio="")
    assert response.status_code == 200, response.text
    assert response.json()["status"] == "PASS"


# --- other errors ----------------------------------------------------------------------------------

def test_wrong_customer(client):
    body = error_of(extract(client, QUINCE_FILE, customer="walmart"), 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == "This file looks like a Quince forecast file, but Walmart was chosen."
    assert body["error"]["hint"] == "Choose Quince and upload it again."
    assert (body["customer"], body["file"]) == ("walmart", QUINCE_FILE.name)

    body = error_of(extract(client, WALMART_2517, customer="quince", size_ratio=MAIL_RATIO), 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == "This file looks like a Walmart AEX file, but Quince was chosen."
    assert body["error"]["hint"] == "Choose Walmart and upload it again."
    assert body["customer"] == "quince"

    body = error_of(upload2(client, ("rm.xlsx", uniqlo_rm()), ("forecast.xlsx", quince_forecast())), 422,
                    "WRONG_CUSTOMER")
    assert body["error"]["message"] == ("The second file 'forecast.xlsx' looks like a Quince forecast file, not like a "
                                        "Uniqlo Raw Material / Finished Goods Order List.")


def test_second_file(client):
    """Quince sends one file: a second one in 'file2' is refused."""
    body = error_of(upload2(client, ("forecast.xlsx", quince_forecast()), ("fg.xlsx", uniqlo_fg())), 400,
                    "BAD_REQUEST")
    assert body["error"]["message"] == ("Quince sends one file, but a second file ('fg.xlsx') was sent in the field "
                                        "'file2'.")
    assert (body["customer"], body["file"]) == ("quince", "forecast.xlsx")


def test_not_detected(client):
    body = error_of(extract(client, workbook({"Forecast": [["Style", "Units"]]}), "f.xlsx"), 422,
                    "CUSTOMER_NOT_DETECTED")
    assert body["error"]["hint"] == ("Choose the customer (Amazon, Dunnes Stores, Walmart, Uniqlo, Quince, Dockers, "
                                     "Kiabi, Next, Academy or Kontoor) and upload it again.")
    # another customer's sheet next to a "Detail" sheet: that customer (Detail counts only when nothing else matches)
    both = workbook({"Store Summary": [["x"]], "Detail": [["x"]]})
    body = extract(client, both, "both.xlsx").json()
    assert (body["customer"], body["detected"]) == ("walmart", True)


def test_not_the_forecast_export(client):
    """A 'Detail' sheet without the export's columns: the extractor's INVALID_FILE."""
    data = workbook({"Detail": [["Style", "Units"], ["ST100", 3]]})
    body = error_of(extract(client, data, "detail.xlsx", size_ratio=SMALL_RATIO), 422, "INVALID_FILE")
    assert body["error"]["message"].startswith("'detail.xlsx' has no sheet with the columns Style, Product Color and "
                                               "a month column such as 'May 27 (Units)'")
    assert body["error"]["hint"] == "Check that this is a Quince forecast file."
    assert (body["customer"], body["file"]) == ("quince", "detail.xlsx")


def test_unsupported_format(client, monkeypatch):
    monkeypatch.setattr(detect, "sniff", lambda data: ("xlsb", None))
    body = error_of(extract(client, quince_forecast(), "forecast.xlsb"), 415, "UNSUPPORTED_FORMAT")
    assert body["error"]["message"] == ("'forecast.xlsb' is an Excel binary workbook (.xlsb); Quince files can only "
                                        "be read as .xlsx or .xls.")
    assert body["customer"] == "quince"


def test_registry_errors(tmp_path):
    """Registry.run turns quince_so's errors into the portal's: SizeRatioError -> BAD_REQUEST (it is checked
    before, but not only the page calls it), InputFileError -> INVALID_FILE."""
    registry = Registry(tmp_path)
    with pytest.raises(PortalError) as info:
        registry.run("quince", quince_forecast(), "forecast.xlsx", size_ratio={"*": {"S": 10}})
    assert (info.value.code, info.value.status, info.value.customer, info.value.file) == \
        ("BAD_REQUEST", 400, "quince", "forecast.xlsx")
    assert info.value.message == "size_ratio: The size ratio of every style (*) adds up to 10%, not 100%."
    with pytest.raises(PortalError) as info:
        registry.run("quince", workbook({"Detail": [["x"]]}), "x.xlsx")
    assert (info.value.code, info.value.status, info.value.hint) == ("INVALID_FILE", 422,
                                                                     "Check that this is a Quince forecast file.")
    report = registry.run("quince", quince_forecast(), "forecast.xlsx", size_ratio=SMALL_RATIO)
    assert (report["status"], report["file"], report["totals"]["quantity"]) == ("PASS", "forecast.xlsx", 107)


# --- file numbers and the API docs -----------------------------------------------------------------

def test_file_numbers(files_client, service):
    """The file numbers to assign the lines to: the CIMS service is asked for the buyer "Quince"."""
    service.body = success("EPVN-02001", "EPVN-02002", buyer="Quince")
    response = files_client.get("/api/file-numbers", params={"customer": "quince"})
    assert response.status_code == 200, response.text
    assert response.json() == {"customer": "quince", "buyer": "Quince", "count": 2,
                               "file_numbers": ["EPVN-02001", "EPVN-02002"]}
    assert service.requests[-1]["body"] == {"buyer": "Quince"}


def test_in_the_api_docs(client):
    schema = client.get("/openapi.json").json()
    form = schema["paths"]["/api/extract"]["post"]["requestBody"]["content"]["multipart/form-data"]["schema"]["$ref"]
    fields = schema["components"]["schemas"][form.rsplit("/", 1)[-1]]["properties"]
    assert list(fields) == ["file", "file2", "customer", "size_ratio", "account", "style", "tab"]
    assert fields["size_ratio"]["description"].startswith("Quince only")


def test_size_ratio_with_a_key_twice_is_refused(client):
    """json.loads alone keeps the last of two equal keys, so a typed value would be lost silently."""
    for text in ('{"*": {"S": 60, "M": 40, "S": 0, "L": 60}}', '{"*": {"S": 10, "M": 90}, "*": {"S": 90, "M": 10}}'):
        body = error_of(extract(client, quince_forecast(), size_ratio=text), 400, "BAD_REQUEST")
        assert body["error"]["message"].startswith("size_ratio: The size ratio has ") and "twice" in body["error"]["message"]
        assert body["customer"] == "quince"


def test_size_ratio_with_text_that_is_not_valid_unicode_is_refused(client):
    """A JSON escape such as \\ud800 gives a lone surrogate, which cannot be written in the JSON answer."""
    for text in ('{"*": {"\\ud800": 50, "M": 50}}', '{"W-\\udc00": {"S": 100}}'):
        body = error_of(extract(client, quince_forecast(), size_ratio=text), 400, "BAD_REQUEST")
        assert "not valid text" in body["error"]["message"]
