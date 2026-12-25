"""The HTTP API: the page, health, customers, the sample files, and every error code."""

from __future__ import annotations

import logging
import re
import threading
import time

import anyio
import dunnes_so
import pytest
from fastapi.testclient import TestClient

from conftest import (AMAZON_MASTER_FILE, AMAZON_ORDER, DUNNES_ORDER, OLE2, STATIC, UNIQLO_FG, UNIQLO_RM, WALMART_2517,
                      WALMART_3250, WALMART_LOCK, amazon_commit, error_of, sample, uniqlo_fg, uniqlo_rm, upload, upload2,
                      workbook, write_master, zip_bytes)
from so_portal import detect
from so_portal.app import CSP, JobLimit, clean_file_name, create_app
from so_portal.cli import main as cli_main
from so_portal.config import ConfigError, Settings

FIRST_KEYS = ["customer", "customer_name", "detected", "status", "message", "file"]


# --- the page and headers ----------------------------------------------------------------------

def test_page(client):
    response = client.get("/")
    assert response.status_code == 200
    assert response.headers["content-type"].startswith("text/html")
    assert response.headers["content-security-policy"] == CSP
    assert response.headers["cache-control"] == "no-cache"
    assert response.headers["x-content-type-options"] == "nosniff"
    assert response.headers["referrer-policy"] == "no-referrer"
    assert 'src="/static/app.js"' in response.text and 'href="/static/style.css"' in response.text


@pytest.mark.parametrize("name, kind", [("app.js", "javascript"), ("style.css", "text/css")])
def test_static_files(client, name, kind):
    """The page's script and style sheet are part of the package (a missing one is a broken install)."""
    assert (STATIC / name).is_file()
    response = client.get(f"/static/{name}")
    assert response.status_code == 200
    assert kind in response.headers["content-type"]
    assert response.headers["content-security-policy"] == CSP
    assert response.headers["cache-control"] == "no-cache"


def test_page_not_installed(client, monkeypatch, tmp_path):
    monkeypatch.setattr("so_portal.app.STATIC_DIR", tmp_path)
    body = error_of(client.get("/"), 404, "NOT_FOUND")
    assert "index.html" in body["error"]["message"]


def test_docs_without_csp(client):
    docs = client.get("/docs")
    assert docs.status_code == 200
    assert "content-security-policy" not in docs.headers
    assert docs.headers["x-content-type-options"] == "nosniff"
    schema = client.get("/openapi.json").json()
    assert "/api/extract" in schema["paths"]
    assert client.get("/redoc").status_code == 200


def test_not_found(client):
    body = error_of(client.get("/nope"), 404, "NOT_FOUND")
    assert body["customer"] is None and body["file"] is None
    missing = client.get("/static/nope.js")
    error_of(missing, 404, "NOT_FOUND")
    assert missing.headers["content-security-policy"] == CSP


def test_method_not_allowed(client):
    response = client.get("/api/extract")
    body = error_of(response, 405, "METHOD_NOT_ALLOWED")
    assert response.headers["allow"] == "POST"
    assert "use POST" in body["error"]["message"]
    error_of(client.delete("/api/health"), 405, "METHOD_NOT_ALLOWED")


# --- health and customers ----------------------------------------------------------------------

def test_health(client):
    sample(AMAZON_MASTER_FILE)
    response = client.get("/api/health")
    assert response.status_code == 200
    body = response.json()
    assert list(body) == ["status", "version", "max_upload_mb", "customers"]
    assert (body["status"], body["version"], body["max_upload_mb"]) == ("ok", "1.0.0", 50)
    amazon = body["customers"]["amazon"]
    assert list(amazon) == ["ready", "tool", "error", "master"]
    assert (amazon["ready"], amazon["error"], amazon["tool"]) == (True, None, "so-builder 2.0.0")
    assert amazon["master"]["c_asins"] == 11675
    assert amazon["master"]["files"] == ["Amazon ASIN Master Data 12-10.xlsx"]
    assert re.fullmatch(r"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\+00:00", amazon["master"]["loaded_at"])
    assert body["customers"]["dunnes"] == {"ready": True, "tool": "dunnes-so 1.0.0", "error": None}
    assert body["customers"]["walmart"] == {"ready": True, "tool": "walmart-so 1.0.0", "error": None}
    assert body["customers"]["uniqlo"] == {"ready": True, "tool": "uniqlo-so 1.0.0", "error": None}
    assert body["customers"]["quince"] == {"ready": True, "tool": "quince-so 1.0.0", "error": None}
    assert body["customers"]["dockers"] == {"ready": True, "tool": "dockers-so 1.0.0", "error": None}
    assert body["customers"]["kiabi"] == {"ready": True, "tool": "kiabi-so 1.0.0", "error": None}
    assert body["customers"]["next"] == {"ready": True, "tool": "next-so 1.0.0", "error": None}
    assert body["customers"]["academy"] == {"ready": True, "tool": "academy-so 1.0.0", "error": None}
    assert body["customers"]["kontoor"] == {"ready": True, "tool": "kontoor-so 1.0.0", "error": None}


def test_customers(client):
    response = client.get("/api/customers")
    assert response.status_code == 200
    assert response.json() == {"max_upload_mb": 50, "customers": [
        {"id": "amazon", "name": "Amazon", "file": "Order Commit file (sheet 'Vendor Central Excel Output')",
         "file2": None, "extensions": [".xlsx", ".xlsm", ".xlsb", ".xls", ".ods"], "extra_fields": [],
         "ratio_sizes": None, "accounts": None, "accounts_coming": None, "needs_style": False, "two_steps": False},
        {"id": "dunnes", "name": "Dunnes Stores", "file": "Order Commit file (PO sheets + SKU sheet)",
         "file2": None, "extensions": [".xlsx", ".xlsm"], "extra_fields": ["po"], "ratio_sizes": None,
         "accounts": None, "accounts_coming": None, "needs_style": False, "two_steps": False},
        {"id": "walmart", "name": "Walmart", "file": "AEX file (Store Summary + Pack Details sheets)",
         "file2": None, "extensions": [".xlsx", ".xlsm"], "extra_fields": ["source"], "ratio_sizes": None,
         "accounts": None, "accounts_coming": None, "needs_style": False, "two_steps": False},
        {"id": "uniqlo", "name": "Uniqlo", "file": "Raw Material Order List Report (sheet 'ExcelOut(Color)')",
         "file2": "Finished Goods Order List (sheet 'ExcelOut(PO)')", "extensions": [".xlsx", ".xlsm", ".xls"],
         "extra_fields": ["order_plan_number"], "ratio_sizes": None, "accounts": None, "accounts_coming": None, "needs_style": False, "two_steps": False},
        {"id": "quince", "name": "Quince", "file": "Forecast file (sheet 'Detail')", "file2": None,
         "extensions": [".xlsx", ".xlsm", ".xls"], "extra_fields": [],
         "ratio_sizes": ["XS", "S", "M", "L", "XL", "XXL", "XXXL"], "accounts": None, "accounts_coming": None, "needs_style": False, "two_steps": False},
        {"id": "dockers", "name": "Dockers", "file": "Liverpool Order Commit file (sheet 'EPIC')", "file2": None,
         "extensions": [".xlsx", ".xlsm", ".xls"], "extra_fields": ["po", "upc"], "ratio_sizes": None,
         "accounts": [{"id": "liverpool", "name": "Liverpool"}],
         "accounts_coming": ["IAC", "RETRO", "ORBICO", "KARMA", "BR", "MODALUX"], "needs_style": False, "two_steps": False},
        {"id": "kiabi", "name": "Kiabi", "file": "Order Commit file (one style per file)", "file2": None,
         "extensions": [".xlsx", ".xlsm", ".xls"], "extra_fields": ["shipment"], "ratio_sizes": None,
         "accounts": None, "accounts_coming": None, "needs_style": True, "two_steps": False},
        {"id": "next", "name": "Next", "file": "Contract Confirmation Report", "file2": None,
         "extensions": [".xlsx", ".xlsm", ".xls"], "extra_fields": ["po", "type", "delivery_no", "item_option"],
         "ratio_sizes": None, "accounts": None, "accounts_coming": None, "needs_style": False, "two_steps": False},
        {"id": "academy", "name": "Academy", "file": "Order Commit file (sheet 'Complex Pack Item Details')",
         "file2": None, "extensions": [".xlsx", ".xlsm", ".xls"], "extra_fields": ["po"], "ratio_sizes": None,
         "accounts": None, "accounts_coming": None, "needs_style": False, "two_steps": False},
        {"id": "kontoor", "name": "Kontoor", "file": "Master file (choose its month tab), then the PO files with the sizes",
         "file2": None, "extensions": [".xlsx", ".xlsm", ".xls"], "extra_fields": ["po", "master_style", "size_group"],
         "ratio_sizes": None, "accounts": None, "accounts_coming": None, "needs_style": False, "two_steps": True}]}


def test_max_upload_mb_shown_as_set(make_client, tmp_path):
    test_client = make_client(max_upload_mb=2.5, amazon_master=tmp_path)
    assert test_client.get("/api/customers").json()["max_upload_mb"] == 2.5


# --- the sample files --------------------------------------------------------------------------

@pytest.mark.parametrize("path, customer, name, lines, units, extra", [
    (DUNNES_ORDER, "dunnes", "Dunnes Stores", 24, 6109, {"pos": 2}),
    (WALMART_3250, "walmart", "Walmart", 283, 313072, {}),
    (WALMART_2517, "walmart", "Walmart", 63, 75916, {}),
])
def test_sample_files(client, path, customer, name, lines, units, extra):
    response = upload(client, sample(path))
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body)[:6] == FIRST_KEYS
    assert (body["customer"], body["customer_name"], body["detected"]) == (customer, name, True)
    assert body["status"] == "PASS" and body["file"] == path.name
    assert (body["totals"]["lines"], body["totals"]["quantity"]) == (lines, units)
    assert len(body["orders"]) == lines and sum(o["quantity"] for o in body["orders"]) == units
    for key, value in extra.items():
        assert body["totals"][key] == value
    assert response.headers["x-content-type-options"] == "nosniff"
    assert "content-security-policy" not in response.headers


def test_amazon_sample_file(client):
    """The real 15 MB Order Commit file with the real master data (about 5 s: only this once)."""
    response = upload(client, sample(AMAZON_ORDER))
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body)[:6] == FIRST_KEYS
    assert (body["customer"], body["customer_name"], body["detected"], body["status"]) == \
        ("amazon", "Amazon", True, "PASS")
    assert (body["totals"]["lines"], body["totals"]["quantity"]) == (10234, 849163)
    assert body["master"]["c_asins"] == 11675


def test_amazon_synthetic(amazon_client):
    response = upload(amazon_client, amazon_commit(), "commit.xlsx")
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body)[:6] == FIRST_KEYS
    assert (body["customer"], body["detected"], body["status"], body["file"]) == ("amazon", True, "PASS", "commit.xlsx")
    assert body["orders"] == [
        {"style": "ST100", "colour": "Black", "size": "M", "delivery_date": "2027-01-05", "quantity": 10},
        {"style": "ST100", "colour": "Black", "size": "L", "delivery_date": "2027-01-05", "quantity": 5}]


def test_customer_chosen(amazon_client):
    body = upload(amazon_client, amazon_commit(), customer="  Amazon ").json()
    assert (body["customer"], body["detected"], body["status"]) == ("amazon", False, "PASS")


def test_customer_as_query_parameter(client):
    path = sample(WALMART_2517)
    response = client.post("/api/extract?customer=WALMART", files={"file": (path.name, path.read_bytes())})
    assert response.status_code == 200, response.text
    assert (response.json()["customer"], response.json()["detected"]) == ("walmart", False)


def test_form_field_wins_over_query(client):
    path = sample(DUNNES_ORDER)
    response = client.post("/api/extract?customer=walmart", files={"file": (path.name, path.read_bytes())},
                           data={"customer": "dunnes"})
    assert response.status_code == 200, response.text
    assert (response.json()["customer"], response.json()["detected"]) == ("dunnes", False)


@pytest.mark.parametrize("customer", [None, "", "  ", "AUTO"])
def test_empty_customer_is_auto(client, customer):
    body = upload(client, sample(DUNNES_ORDER), customer=customer).json()
    assert (body["customer"], body["detected"]) == ("dunnes", True)


def test_json_keeps_non_ascii_text(client):
    response = upload(client, sample(DUNNES_ORDER), "Commande_été.xlsx")
    assert response.status_code == 200, response.text
    assert "Commande_été.xlsx".encode() in response.content
    assert b"\\u00e9" not in response.content
    assert response.json()["file"] == "Commande_été.xlsx"


def test_file_name_cleaned(client):
    """Folders and control characters are removed from the name the browser sends."""
    data = sample(DUNNES_ORDER).read_bytes()
    head = ('--B\r\nContent-Disposition: form-data; name="file"; filename="orders/2026/Dunnes\x07 \u202eorder.xlsx"'
            '\r\nContent-Type: application/octet-stream\r\n\r\n').encode()
    response = client.post("/api/extract", content=head + data + b"\r\n--B--\r\n",
                           headers={"content-type": "multipart/form-data; boundary=B"})
    assert response.status_code == 200, response.text
    assert response.json()["file"] == "Dunnes order.xlsx"


@pytest.mark.parametrize("raw, expected", [
    ("C:\\Users\\me\\Desktop\\order.xlsx", "order.xlsx"),
    ("a/b\\c/ order\t\x00.xlsx ", "order.xlsx"),
    ("evil\u202e\u200bname.xlsx", "evilname.xlsx"),
    ("", "upload.xlsx"),
    ("folder/", "upload.xlsx"),
    (None, "upload.xlsx"),
    ("x" * 300 + ".xlsx", "x" * 195 + ".xlsx"),
    ("y" * 300, "y" * 200),
])
def test_clean_file_name(raw, expected):
    assert clean_file_name(raw) == expected


# --- error codes -------------------------------------------------------------------------------

def test_wrong_customer(client):
    walmart = upload(client, sample(WALMART_2517), customer="amazon")
    body = error_of(walmart, 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == "This file looks like a Walmart AEX file, but Amazon was chosen."
    assert body["error"]["hint"] == "Choose Walmart and upload it again."
    assert (body["customer"], body["file"]) == ("amazon", WALMART_2517.name)

    dunnes = upload(client, sample(DUNNES_ORDER), customer="walmart")
    body = error_of(dunnes, 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == "This file looks like a Dunnes Stores Order Commit file, but Walmart was chosen."
    assert body["customer"] == "walmart"


def test_invalid_customer(client):
    body = error_of(upload(client, sample(DUNNES_ORDER), customer="Tesco"), 400, "INVALID_CUSTOMER")
    assert body["error"]["message"] == ("Unknown customer 'Tesco'. Use one of: auto, amazon, dunnes, walmart, uniqlo, "
                                        "quince, dockers, kiabi, next, academy, kontoor.")
    assert body["customer"] is None and body["file"] is None


def test_invalid_customer_checked_first(client):
    response = client.post("/api/extract", data={"customer": "x" * 100})
    body = error_of(response, 400, "INVALID_CUSTOMER")
    assert "'" + "x" * 40 + "…'" in body["error"]["message"]       # the 100 x's are cut to 40


@pytest.mark.parametrize("request_args", [
    {"data": {"customer": "auto"}},                              # a form without the file
    {"files": {"upload": ("a.xlsx", b"PK\x03\x04")}},             # the file under another name
    {"json": {"file": "order.xlsx"}},                            # not a multipart request
    {"data": {"file": "order.xlsx"}},                            # text instead of a file
    {},                                                          # no body at all
    {"content": b'--B\r\nContent-Disposition: form-data; name="file"; filename=""\r\n\r\n\r\n--B--\r\n',
     "headers": {"content-type": "multipart/form-data; boundary=B"}},   # no file chosen in a browser form
])
def test_no_file(client, request_args):
    body = error_of(client.post("/api/extract", **request_args), 400, "NO_FILE")
    assert "'file'" in body["error"]["message"]


def test_text_in_file_field(client):
    response = client.post("/api/extract", files={"file": (None, "just text"), "customer": (None, "auto")})
    error_of(response, 400, "NO_FILE")


def test_empty_file(client):
    body = error_of(upload(client, b"", "empty.xlsx"), 400, "EMPTY_FILE")
    assert body["file"] == "empty.xlsx"


def test_bad_request(client):
    malformed = client.post("/api/extract", content=b"garbage", headers={"content-type": "multipart/form-data"})
    assert "boundary" in error_of(malformed, 400, "BAD_REQUEST")["error"]["message"]
    data = sample(DUNNES_ORDER).read_bytes()
    two_files = client.post("/api/extract", files=[("file", ("a.xlsx", data)), ("file", ("b.xlsx", data))])
    assert "Too many files" in error_of(two_files, 400, "BAD_REQUEST")["error"]["message"]
    customer_file = client.post("/api/extract", files={"customer": ("c.txt", b"dunnes")})   # a file, not text
    assert "field 'customer'" in error_of(customer_file, 400, "BAD_REQUEST")["error"]["message"]


def test_file_too_large_while_reading(make_client, tmp_path):
    test_client = make_client(max_upload_mb=0.01, amazon_master=tmp_path)   # 10,485 bytes
    body = error_of(upload(test_client, b"\x00" * 20_000, "big.xlsx"), 413, "FILE_TOO_LARGE")
    assert body["file"] == "big.xlsx"
    assert body["error"]["message"] == "'big.xlsx' is larger than the upload limit of 0.01 MB."
    exactly = upload(test_client, b"x" * 10_485, "ok.xlsx")        # at the limit: read, then sniffed
    error_of(exactly, 415, "NOT_EXCEL")


def test_file_too_large_from_content_length(make_client, tmp_path):
    test_client = make_client(max_upload_mb=0.01, amazon_master=tmp_path)
    response = upload(test_client, b"\x00" * (1024 * 1024 + 50_000), "huge.xlsx")
    body = error_of(response, 413, "FILE_TOO_LARGE")
    assert body["file"] is None                                       # refused before the body was read
    assert body["error"]["message"].startswith("The upload (1.0 MB) is larger than the upload limit")


def test_file_too_large_without_content_length(make_client, tmp_path):
    test_client = make_client(max_upload_mb=0.01, amazon_master=tmp_path)

    def chunks():
        yield b'--B\r\nContent-Disposition: form-data; name="file"; filename="stream.xlsx"\r\n\r\n'
        for _ in range(12):
            yield b"\x00" * 100_000
        yield b"\r\n--B--\r\n"

    response = test_client.post("/api/extract", content=chunks(),
                                headers={"content-type": "multipart/form-data; boundary=B"})
    error_of(response, 413, "FILE_TOO_LARGE")


@pytest.mark.parametrize("data, name, looks_like", [
    (b"%PDF-1.7\n1 0 obj\n", "order.pdf", "a PDF"),
    (b"style,colour,size,quantity\nST100,Black,M,10\n", "order.csv", "a text/CSV file"),
    (zip_bytes({"[Content_Types].xml": "<x/>", "word/document.xml": "<w/>"}), "order.docx", "a Word document"),
    (zip_bytes({"orders/readme.txt": "hello"}), "order.zip", "a ZIP archive"),
    (b"<!DOCTYPE html><html><body><table><tr><td>1</td></tr></table></body></html>", "report.xls",
     "an HTML/XML page"),
    (b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR", "photo.xlsx", "an image"),
])
def test_not_excel(client, data, name, looks_like):
    body = error_of(upload(client, data, name), 415, "NOT_EXCEL")
    assert body["error"]["message"].startswith(f"'{name}' is {looks_like}")
    assert body["error"]["hint"] == "Upload the order file as .xlsx (Excel workbook)."
    assert (body["customer"], body["file"]) == (None, name)


def test_lock_file(client):
    path = sample(WALMART_LOCK)
    body = error_of(upload(client, path), 415, "NOT_EXCEL")
    assert body["error"]["message"] == (f"'{path.name}' is Excel's temporary lock file, not the workbook. "
                                        "Choose the file without '~$'.")


def test_encrypted_file(client):
    data = OLE2 + b"\x00" * 1000 + "EncryptedPackage".encode("utf-16-le") + b"\x00" * 100
    body = error_of(upload(client, data, "secret.xlsx", customer="walmart"), 415, "ENCRYPTED_FILE")
    assert "password" in body["error"]["message"] and "Protect Workbook" in body["error"]["hint"]
    assert body["customer"] == "walmart"


def test_unsupported_format(client, monkeypatch):
    monkeypatch.setattr(detect, "sniff", lambda data: ("xls", None))   # a Dunnes workbook saved as .xls
    body = error_of(upload(client, sample(DUNNES_ORDER), "Dunnes.xls"), 415, "UNSUPPORTED_FORMAT")
    assert body["error"]["message"] == ("'Dunnes.xls' is an old Excel 97-2003 workbook (.xls); Dunnes Stores files "
                                        "can only be read as .xlsx.")
    assert "Save As" in body["error"]["hint"]
    assert body["customer"] == "dunnes"


def test_xlsx_with_another_extension(client):
    """The content decides: an .xlsx named .xls is read (also by Dunnes, which goes by the name)."""
    body = upload(client, sample(DUNNES_ORDER), "Dunnes order.xls").json()
    assert (body["customer"], body["status"], body["file"]) == ("dunnes", "PASS", "Dunnes order.xls")
    assert list(body)[3:6] == ["status", "message", "file"]          # the report's key order is kept
    body = upload(client, sample(WALMART_2517), "aex.csv").json()
    assert (body["customer"], body["status"], body["file"]) == ("walmart", "PASS", "aex.csv")


# --- Uniqlo: two files --------------------------------------------------------------------------

@pytest.mark.parametrize("customer", ["auto", "uniqlo"])
@pytest.mark.parametrize("swapped", [False, True])
def test_uniqlo_sample_files(client, customer, swapped):
    """The real exports: the Raw Material report (.xlsx) and the Finished Goods list (a real .xls), either order."""
    rm, fg = (UNIQLO_RM.name, sample(UNIQLO_RM)), (UNIQLO_FG.name, sample(UNIQLO_FG))
    response = upload2(client, *((fg, rm) if swapped else (rm, fg)), customer=customer)
    assert response.status_code == 200, response.text
    body = response.json()
    assert list(body)[:6] == FIRST_KEYS
    assert (body["customer"], body["customer_name"], body["detected"]) == ("uniqlo", "Uniqlo", customer == "auto")
    assert body["status"] == "PASS"
    assert body["files"] == {"raw_material": UNIQLO_RM.name, "finished_goods": UNIQLO_FG.name}
    assert (body["totals"]["lines"], body["totals"]["quantity"]) == (1821, 1_178_502)
    assert list(body["orders"][0]) == ["order_plan_number", "style", "colour", "size", "delivery_date", "quantity"]
    assert ("FILES_SWAPPED" in [w["code"] for w in body["warnings"]]) == swapped


def test_uniqlo_synthetic(client, caplog):
    with caplog.at_level(logging.INFO, logger="so_portal"):
        response = upload2(client, ("rm.xlsx", uniqlo_rm()), ("fg.xlsx", uniqlo_fg()))
    assert response.status_code == 200, response.text
    body = response.json()
    assert (body["customer"], body["detected"], body["status"], body["file"]) == ("uniqlo", True, "PASS",
                                                                                  "rm.xlsx + fg.xlsx")
    assert [(o["order_plan_number"], o["style"], o["colour"], o["size"], o["delivery_date"], o["quantity"])
            for o in body["orders"]] == [("101", "60337N001A", "NAVY", "S", "2027-01-05", 12),
                                         ("101", "60337N001A", "NAVY", "M", "2027-01-05", 18)]
    lines = [r.getMessage() for r in caplog.records if r.getMessage().startswith("extract ")]
    assert "customer=uniqlo file='rm.xlsx + fg.xlsx'" in lines[-1] and "result=PASS lines=2 units=30" in lines[-1]


def test_uniqlo_needs_both_files(client):
    body = error_of(upload2(client, ("rm.xlsx", uniqlo_rm()), None), 400, "NO_FILE")
    assert body["error"]["message"] == ("Uniqlo needs two files, the Raw Material Order List Report and the Finished "
                                        "Goods Order List, but only 'rm.xlsx' was sent. Send the other one in the "
                                        "field 'file2'.")
    assert "upload them together" in body["error"]["hint"]
    assert (body["customer"], body["file"]) == ("uniqlo", "rm.xlsx")
    error_of(upload2(client, ("fg.xls", uniqlo_fg()), None, customer="uniqlo"), 400, "NO_FILE")


def test_second_file_for_a_one_file_customer(client):
    body = error_of(upload2(client, ("d.xlsx", sample(DUNNES_ORDER)), ("fg.xlsx", uniqlo_fg())), 400, "BAD_REQUEST")
    assert body["error"]["message"] == ("Dunnes Stores sends one file, but a second file ('fg.xlsx') was sent in the "
                                        "field 'file2'.")
    assert body["customer"] == "dunnes"


def test_uniqlo_second_file_problems(client, make_client, tmp_path):
    rm = ("rm.xlsx", uniqlo_rm())
    body = error_of(upload2(client, rm, ("aex.xlsx", sample(WALMART_2517))), 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == ("The second file 'aex.xlsx' looks like a Walmart AEX file, not like a Uniqlo "
                                        "Raw Material / Finished Goods Order List.")
    assert (body["customer"], body["file"]) == ("uniqlo", "aex.xlsx")
    assert error_of(upload2(client, rm, ("empty.xls", b"")), 400, "EMPTY_FILE")["file"] == "empty.xls"
    assert error_of(upload2(client, rm, ("fg.pdf", b"%PDF-1.7\n")), 415, "NOT_EXCEL")["file"] == "fg.pdf"
    body = error_of(upload2(client, rm, ("rm copy.xlsx", uniqlo_rm())), 422, "INVALID_FILE")   # the same kind twice
    assert "has no 'ExcelOut(PO)' sheet" in body["error"]["message"]
    assert body["error"]["hint"] == ("Check that the two files are the Uniqlo Raw Material Order List Report and "
                                     "Finished Goods Order List.")
    assert body["file"] == "rm.xlsx + rm copy.xlsx"
    small = make_client(max_upload_mb=0.01, amazon_master=tmp_path)     # 10,485 bytes per file
    body = error_of(upload2(small, ("a.xlsx", uniqlo_rm()[:9_000]), ("big.xls", b"\x00" * 20_000)), 413,
                    "FILE_TOO_LARGE")
    assert body["file"] == "big.xls"


def test_uniqlo_file_with_another_customer(client):
    body = error_of(upload(client, uniqlo_rm(), "rm.xlsx", customer="dunnes"), 422, "WRONG_CUSTOMER")
    assert body["error"]["message"] == ("This file looks like a Uniqlo Raw Material / Finished Goods Order List, but "
                                        "Dunnes Stores was chosen.")


def test_two_files_in_one_field(client):
    rm, fg = ("rm.xlsx", uniqlo_rm()), ("fg.xlsx", uniqlo_fg())
    for field in ("file", "file2"):
        files = [(field, rm), (field, fg)]
        body = error_of(client.post("/api/extract", files=files), 400, "BAD_REQUEST")
        assert body["error"]["message"].startswith(f"Too many files: more than one file in the field '{field}'")
    three = [("file", rm), ("file2", fg), ("extra", fg)]
    assert "Too many files" in error_of(client.post("/api/extract", files=three), 400, "BAD_REQUEST")["error"]["message"]


def test_unsupported_format_uniqlo(client, monkeypatch):
    monkeypatch.setattr(detect, "sniff", lambda data: ("xlsb", None))
    body = error_of(upload2(client, ("rm.xlsb", uniqlo_rm()), ("fg.xlsx", uniqlo_fg())), 415, "UNSUPPORTED_FORMAT")
    assert body["error"]["message"].endswith("Uniqlo files can only be read as .xlsx or .xls.")


def test_customer_not_detected(client):
    sheets = {f"Data {n}": [["a", 1]] for n in range(12)}
    body = error_of(upload(client, workbook(sheets), "random.xlsx"), 422, "CUSTOMER_NOT_DETECTED")
    message = body["error"]["message"]
    assert message.startswith("The customer cannot be recognised from the sheet names. Sheets: 'Data 0', ")
    assert "'Data 9' and 2 more." in message and "Data 10" not in message
    assert "Choose the customer" in body["error"]["hint"]
    assert (body["customer"], body["file"]) == (None, "random.xlsx")


def test_master_data_file_not_detected(client):
    body = error_of(upload(client, sample(AMAZON_MASTER_FILE)), 422, "CUSTOMER_NOT_DETECTED")
    assert "Amazon ASIN master data" in body["error"]["message"]
    assert "'Sheet1', 'ASIN Data'" in body["error"]["message"]


def test_several_customers_not_detected(client):
    data = workbook({"Store Summary": [["x"]], "Vendor Central Excel Output": [["x"]]})
    body = error_of(upload(client, data), 422, "CUSTOMER_NOT_DETECTED")
    assert "more than one customer (Walmart and Amazon)" in body["error"]["message"]
    # chosen: allowed, because the sheet names also fit that customer (its extractor then reports the problems)
    response = upload(client, data, customer="walmart")
    assert response.status_code == 200, response.text
    assert (response.json()["customer"], response.json()["detected"], response.json()["status"]) == \
        ("walmart", False, "CHECK FAILED")


def test_damaged_workbook(client):
    data = zip_bytes({"[Content_Types].xml": "<Types/>", "xl/workbook.xml": "this is not xml"})
    body = error_of(upload(client, data, "damaged.xlsx"), 422, "INVALID_FILE")
    assert body["error"]["message"].startswith("The workbook is damaged or cannot be opened: ")
    truncated = sample(DUNNES_ORDER).read_bytes()[:20_000]          # e.g. half a download
    body = error_of(upload(client, truncated, "half.xlsx"), 415, "NOT_EXCEL")
    assert "a damaged ZIP/Excel file" in body["error"]["message"]


def test_extractor_input_error(amazon_client):
    data = workbook({"Orders": [["Style", "Units"], ["ST100", 3]]})
    body = error_of(upload(amazon_client, data, "orders.xlsx", customer="amazon"), 422, "INVALID_FILE")
    assert body["error"]["message"].startswith("No 'Vendor Central Excel Output' sheet")
    assert body["error"]["hint"] == "Check that this is an Amazon Order Commit file."
    assert (body["customer"], body["file"]) == ("amazon", "orders.xlsx")


def test_master_data_error(make_client, tmp_path):
    empty = tmp_path / "masters"
    empty.mkdir()
    test_client = make_client(amazon_master=empty)
    health = test_client.get("/api/health")
    assert health.status_code == 200
    assert health.json()["status"] == "degraded"
    amazon = health.json()["customers"]["amazon"]
    assert (amazon["ready"], amazon["master"]) == (False, None)
    assert "No master data file" in amazon["error"]

    body = error_of(upload(test_client, amazon_commit(), "commit.xlsx"), 503, "MASTER_DATA_ERROR")
    assert "No master data file" in body["error"]["message"]
    assert (body["customer"], body["file"]) == ("amazon", "commit.xlsx")

    dunnes = upload(test_client, sample(DUNNES_ORDER))
    assert dunnes.status_code == 200 and dunnes.json()["status"] == "PASS"

    write_master(empty)                                           # fixed: works without a restart
    assert test_client.get("/api/health").json()["status"] == "ok"
    assert upload(test_client, amazon_commit()).json()["status"] == "PASS"


def test_master_data_reloaded_when_changed(make_client, tmp_path):
    folder = tmp_path / "masters"
    write_master(folder, mtime=time.time() - 60)
    test_client = make_client(amazon_master=folder)
    assert upload(test_client, amazon_commit()).json()["orders"][0]["style"] == "ST100"
    first = test_client.get("/api/health").json()["customers"]["amazon"]["master"]

    write_master(folder, [["ST999", "Black", "M", "B0TEST0001"], ["ST999", "Black", "L", "B0TEST0002"]])
    body = upload(test_client, amazon_commit()).json()
    assert [o["style"] for o in body["orders"]] == ["ST999", "ST999"]
    assert body["master"]["c_asins"] == 2
    second = test_client.get("/api/health").json()["customers"]["amazon"]["master"]
    assert (first["c_asins"], second["c_asins"]) == (3, 2)


def test_internal_error(client, monkeypatch, caplog):
    def broken(*args, **kwargs):
        raise RuntimeError("boom in the extractor")

    monkeypatch.setattr(dunnes_so, "extract_orders", broken)
    with caplog.at_level(logging.INFO, logger="so_portal"):
        response = upload(client, sample(DUNNES_ORDER))
    body = error_of(response, 500, "INTERNAL_ERROR")
    error_id = body["error"]["id"]
    assert re.fullmatch(r"[0-9a-f]{8}", error_id)
    assert body["error"]["message"] == "Unexpected error while reading the file (RuntimeError: boom in the extractor)"
    assert body["error"]["hint"] == "Send the file and this error id to support."
    assert (body["customer"], body["file"]) == ("dunnes", DUNNES_ORDER.name)
    assert "Traceback" not in response.text
    logged = [r for r in caplog.records if error_id in r.getMessage()]
    assert logged and logged[0].exc_info is not None              # the traceback is in the log


def test_internal_error_outside_the_extraction(tmp_path):
    app = create_app(Settings(amazon_master=tmp_path))

    @app.get("/api/broken")
    async def broken():
        raise ValueError("x" * 1000)

    response = TestClient(app, raise_server_exceptions=False).get("/api/broken")
    body = error_of(response, 500, "INTERNAL_ERROR")
    assert re.fullmatch(r"[0-9a-f]{8}", body["error"]["id"])
    assert body["error"]["message"].startswith("Unexpected error while handling the request (ValueError: xxx")
    assert len(body["error"]["message"]) < 400
    assert "Traceback" not in response.text


def test_one_log_line_per_upload(client, caplog):
    with caplog.at_level(logging.INFO, logger="so_portal"):
        upload(client, sample(DUNNES_ORDER))
        upload(client, b"%PDF-1.4", "x.pdf")
    lines = [r.getMessage() for r in caplog.records if r.getMessage().startswith("extract ")]
    assert len(lines) == 2
    assert "customer=dunnes" in lines[0] and "result=PASS" in lines[0] and "lines=24 units=6109" in lines[0]
    assert "result=NOT_EXCEL" in lines[1] and "file='x.pdf'" in lines[1]


# --- settings, jobs, command line --------------------------------------------------------------

def test_settings_from_env(tmp_path):
    settings = Settings.from_env({"SO_PORTAL_MAX_UPLOAD_MB": " 10.5 ", "SO_PORTAL_MAX_JOBS": "3",
                                  "SO_PORTAL_AMAZON_MASTER": str(tmp_path)})
    assert (settings.max_upload_mb, settings.max_jobs, settings.amazon_master) == (10.5, 3, tmp_path)
    assert settings.max_upload_bytes == int(10.5 * 1024 * 1024)
    assert Settings.from_env({"SO_PORTAL_MAX_JOBS": ""}) == Settings()


@pytest.mark.parametrize("name, value", [("SO_PORTAL_MAX_UPLOAD_MB", "fifty"), ("SO_PORTAL_MAX_UPLOAD_MB", "0"),
                                         ("SO_PORTAL_MAX_UPLOAD_MB", "-1"), ("SO_PORTAL_MAX_UPLOAD_MB", "nan"),
                                         ("SO_PORTAL_MAX_UPLOAD_MB", "inf"), ("SO_PORTAL_MAX_JOBS", "0"),
                                         ("SO_PORTAL_MAX_JOBS", "2.5"), ("SO_PORTAL_MAX_JOBS", "two")])
def test_settings_invalid(name, value):
    with pytest.raises(ConfigError, match=name):
        Settings.from_env({name: value})


def test_cli_refuses_a_wrong_setting(monkeypatch, capsys):
    monkeypatch.setenv("SO_PORTAL_MAX_JOBS", "zero")
    assert cli_main([]) == 1
    assert "SO_PORTAL_MAX_JOBS" in capsys.readouterr().err


def test_cli_version(capsys):
    with pytest.raises(SystemExit) as exit_info:
        cli_main(["--version"])
    assert exit_info.value.code == 0
    assert "so-portal 1.0.0" in capsys.readouterr().out


def test_job_limit():
    running = peak = 0
    lock = threading.Lock()

    def work():
        nonlocal running, peak
        with lock:
            running += 1
            peak = max(peak, running)
        time.sleep(0.05)
        with lock:
            running -= 1

    async def main():
        limit = JobLimit(2)
        async with anyio.create_task_group() as group:
            for _ in range(6):
                group.start_soon(limit.run, work)

    anyio.run(main)
    assert peak == 2
