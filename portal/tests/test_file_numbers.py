"""GET /api/file-numbers: the buyer's active file numbers, read from the CIMS file list service.

The service is replaced by a small local HTTP server (FakeService) that answers what each test sets
and records what the portal sent.
"""

from __future__ import annotations

import json
import logging
import socket
import threading
import time
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any, Iterator

import pytest

from conftest import error_of
from so_portal.config import DEFAULT_FILE_API_URL, ConfigError, Settings
from so_portal.customers import CUSTOMERS
from so_portal.file_numbers import BUYERS, auth_header, read_file_list
from so_portal.errors import PortalError

AUTH = "Basic dGVzdDpzZWNyZXQ="          # "test:secret"
PATH = "/CIMS_API/CIMSAPI/OrderMaster/GetBuyerWiseActiveFileList"


def success(*numbers: Any, buyer: str = "Amazon") -> dict[str, Any]:
    """The service's answer for these file numbers (each a fileNo, or a whole item when a dict)."""
    items = [n if isinstance(n, dict) else {"fileNo": n, "buyer": buyer.upper()} for n in numbers]
    return {"Buyer": buyer, "FileList": items, "statusCode": 1002, "StatusMessage": "Success"}


class FakeService:
    """A stand-in for GetBuyerWiseActiveFileList: answers ``status`` + ``body`` (JSON unless bytes)."""

    def __init__(self) -> None:
        self.status = 200
        self.body: Any = success("EPVN-01867", "EPVN-01868")
        self.headers: dict[str, str] = {}
        self.delay = 0.0
        self.requests: list[dict[str, Any]] = []
        self.url = ""

    def answer(self, handler: BaseHTTPRequestHandler) -> None:
        length = int(handler.headers.get("Content-Length") or 0)
        raw = handler.rfile.read(length) if length else b""
        self.requests.append({"method": handler.command, "path": handler.path,
                              "headers": {k.lower(): v for k, v in handler.headers.items()},
                              "body": json.loads(raw) if raw else None})
        if self.delay:
            time.sleep(self.delay)
        body = self.body if isinstance(self.body, bytes) else json.dumps(self.body).encode()
        handler.send_response(self.status)
        handler.send_header("Content-Type", "application/json; charset=utf-8")
        handler.send_header("Content-Length", str(len(body)))
        for name, value in self.headers.items():
            handler.send_header(name, value)
        handler.end_headers()
        handler.wfile.write(body)


@pytest.fixture
def service() -> Iterator[FakeService]:
    fake = FakeService()

    class Handler(BaseHTTPRequestHandler):
        def do_POST(self) -> None:          # noqa: N802 (http.server's name)
            fake.answer(self)

        do_GET = do_POST                    # noqa: N815

        def log_message(self, *args: Any) -> None:
            pass

    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    server.daemon_threads = True
    server.block_on_close = False           # a slow answer (timeout test) must not hold up the teardown
    fake.url = f"http://127.0.0.1:{server.server_address[1]}{PATH}"
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    yield fake
    server.shutdown()
    server.server_close()


@pytest.fixture
def files_client(make_client, service, tmp_path):
    """A portal that asks the fake service, with credentials."""
    return make_client(amazon_master=tmp_path, file_api_url=service.url, file_api_auth=AUTH, file_api_timeout=3)


def file_numbers(client, **params: str):
    return client.get("/api/file-numbers", params=params)


# --- what the portal answers and sends ---------------------------------------------------------

def test_file_numbers_for_a_customer(files_client, service):
    response = file_numbers(files_client, customer="amazon")
    assert response.status_code == 200, response.text
    assert list(response.json()) == ["customer", "buyer", "count", "file_numbers"]
    assert response.json() == {"customer": "amazon", "buyer": "Amazon", "count": 2,
                               "file_numbers": ["EPVN-01867", "EPVN-01868"]}
    assert response.headers["x-content-type-options"] == "nosniff"
    sent = service.requests[-1]
    assert (sent["method"], sent["path"], sent["body"]) == ("POST", PATH, {"buyer": "Amazon"})
    assert sent["headers"]["content-type"].startswith("application/json")
    assert sent["headers"]["authorization"] == AUTH


@pytest.mark.parametrize("customer, buyer", [("amazon", "Amazon"), ("dunnes", "Dunnes"), ("walmart", "Walmart"),
                                             ("uniqlo", "Uniqlo"), ("quince", "Quince"), ("dockers", "Dockers"),
                                             ("kiabi", "Kiabi"), ("next", "Next"), ("academy", "Academy"),
                                             ("kontoor", "Kontoor")])
def test_each_customer_asks_for_its_buyer(files_client, service, customer, buyer):
    response = file_numbers(files_client, customer=customer.upper())
    assert response.status_code == 200, response.text
    assert (response.json()["customer"], response.json()["buyer"]) == (customer, buyer)
    assert service.requests[-1]["body"] == {"buyer": buyer}


def test_every_customer_has_a_buyer():
    assert set(BUYERS) == set(CUSTOMERS)


def test_another_buyer_name(files_client, service):
    body = file_numbers(files_client, customer="uniqlo", buyer="  GU ").json()
    assert (body["customer"], body["buyer"]) == ("uniqlo", "GU")
    assert service.requests[-1]["body"] == {"buyer": "GU"}
    body = file_numbers(files_client, buyer="Amazon").json()           # the buyer alone is enough
    assert (body["customer"], body["buyer"]) == (None, "Amazon")


def test_list_cleaned(files_client, service):
    """Each file number once, in the service's order; blank, too long and non-text entries are left out."""
    service.body = success(" EPVN-01870 ", "EPVN-01867", "EPVN-01870", "", "   ", "X" * 101, {"fileNo": None},
                           {"FILENO": "EPVN-01999"}, {"buyer": "AMAZON"}, {"fileNo": True}, {"fileNo": ["a"]},
                           "EPVN-‮01868\x00")
    body = file_numbers(files_client, customer="amazon").json()
    assert body["file_numbers"] == ["EPVN-01870", "EPVN-01867", "EPVN-01999", "EPVN-01868"]
    assert body["count"] == 4


@pytest.mark.parametrize("answer", [
    {"Buyer": "Walmart", "FileList": [], "statusCode": 1002, "StatusMessage": "Success"},
    {"Buyer": "Walmart", "FileList": None, "statusCode": 1002, "StatusMessage": "Success"},
    {"statusCode": "1002", "StatusMessage": "Success"},
])
def test_no_active_file(files_client, service, answer):
    service.body = answer
    response = file_numbers(files_client, customer="walmart")
    assert response.status_code == 200, response.text
    assert (response.json()["count"], response.json()["file_numbers"]) == (0, [])


def test_key_case_ignored(files_client, service):
    service.body = {"buyer": "Amazon", "filelist": [{"FileNo": "EPVN-00001"}], "StatusCode": 1002}
    assert file_numbers(files_client, customer="amazon").json()["file_numbers"] == ["EPVN-00001"]


def test_custom_auth_header(make_client, service, tmp_path):
    client = make_client(amazon_master=tmp_path, file_api_url=service.url, file_api_auth="X-Api-Key: abc 123")
    assert file_numbers(client, customer="amazon").status_code == 200
    headers = service.requests[-1]["headers"]
    assert headers["x-api-key"] == "abc 123" and "authorization" not in headers


@pytest.mark.parametrize("value, header", [
    ("Basic dXNlcjpwYXNz", ("Authorization", "Basic dXNlcjpwYXNz")),
    ("Bearer eyJhbGciOi.J9x_y-z", ("Authorization", "Bearer eyJhbGciOi.J9x_y-z")),
    ("Authorization: Basic dXNlcjpwYXNz", ("Authorization", "Basic dXNlcjpwYXNz")),
    ("  X-Api-Key:   k3y  ", ("X-Api-Key", "k3y")),
    ("token-without-scheme", ("Authorization", "token-without-scheme")),
])
def test_auth_header(value, header):
    assert auth_header(value) == header


# --- the request is refused ----------------------------------------------------------------------

@pytest.mark.parametrize("params", [{}, {"customer": ""}, {"customer": "auto"}, {"buyer": "   "}])
def test_customer_or_buyer_needed(files_client, service, params):
    body = error_of(file_numbers(files_client, **params), 400, "BAD_REQUEST")
    assert "customer" in body["error"]["message"] and "buyer" in body["error"]["message"]
    assert not service.requests                                       # the service was not asked


def test_unknown_customer(files_client, service):
    body = error_of(file_numbers(files_client, customer="Tesco"), 400, "INVALID_CUSTOMER")
    assert body["error"]["message"] == ("Unknown customer 'Tesco'. Use one of: amazon, dunnes, walmart, uniqlo, "
                                        "quince, dockers, kiabi, next, academy, kontoor.")
    assert "buyer" in body["error"]["hint"]
    assert not service.requests


def test_buyer_name_too_long(files_client, service):
    body = error_of(file_numbers(files_client, customer="amazon", buyer="B" * 101), 400, "BAD_REQUEST")
    assert "too long" in body["error"]["message"]
    assert body["customer"] == "amazon" and not service.requests


# --- the service fails -------------------------------------------------------------------------

def test_status_1001(files_client, service):
    service.body = {"Buyer": "Amazon", "FileList": None, "statusCode": 1001, "StatusMessage": "Buyer not found"}
    body = error_of(file_numbers(files_client, customer="amazon"), 502, "FILE_LIST_ERROR")
    assert body["error"]["message"] == "The CIMS file list service answered statusCode 1001: Buyer not found"
    assert (body["customer"], body["file"]) == ("amazon", None)


@pytest.mark.parametrize("auth, hint", [(None, "set SO_PORTAL_FILE_API_AUTH"), (AUTH, "were refused")])
def test_unauthorized(make_client, service, tmp_path, auth, hint):
    service.status, service.body = 401, b""
    client = make_client(amazon_master=tmp_path, file_api_url=service.url, file_api_auth=auth)
    body = error_of(file_numbers(client, customer="amazon"), 502, "FILE_LIST_ERROR")
    assert body["error"]["message"] == "The CIMS file list service answered HTTP 401 Unauthorized."
    assert hint in body["error"]["hint"]
    assert ("authorization" in service.requests[-1]["headers"]) == (auth is not None)


def test_http_error_with_message(files_client, service):
    service.status, service.body = 500, {"Message": "An error has occurred."}
    body = error_of(file_numbers(files_client, customer="amazon"), 502, "FILE_LIST_ERROR")
    assert body["error"]["message"] == ("The CIMS file list service answered HTTP 500 Internal Server Error: "
                                        "An error has occurred.")


def test_redirect_not_followed(files_client, service):
    """A redirect would send the credentials elsewhere: it is an error, and nothing else is asked."""
    service.status, service.body = 302, b""
    service.headers = {"Location": service.url + "?moved=1"}
    body = error_of(file_numbers(files_client, customer="amazon"), 502, "FILE_LIST_ERROR")
    assert "HTTP 302" in body["error"]["message"] and "redirect" in body["error"]["hint"]
    assert len(service.requests) == 1


@pytest.mark.parametrize("answer, says", [
    (b"<html><body>Service Unavailable</body></html>", "did not answer JSON (it starts with '<html>"),
    (b"", "did not answer JSON (the answer is empty)"),
    (b"[1, 2]", "answered JSON that is not a file list"),
    (json.dumps({"Buyer": "Amazon"}).encode(), "answered without a FileList"),
    (json.dumps({"FileList": "EPVN-1", "statusCode": 1002}).encode(), "answered without a FileList"),
])
def test_not_a_file_list(files_client, service, answer, says):
    service.body = answer
    body = error_of(file_numbers(files_client, customer="amazon"), 502, "FILE_LIST_ERROR")
    assert says in body["error"]["message"]


def test_answer_too_large():
    with pytest.raises(PortalError, match="more than 5 MB") as info:
        read_file_list(b" " * (5 * 1024 * 1024 + 1), "amazon")
    assert (info.value.code, info.value.status, info.value.customer) == ("FILE_LIST_ERROR", 502, "amazon")


def test_timeout(make_client, service, tmp_path):
    service.delay = 1.5
    client = make_client(amazon_master=tmp_path, file_api_url=service.url, file_api_timeout=0.3)
    started = time.perf_counter()
    body = error_of(file_numbers(client, customer="dunnes"), 502, "FILE_LIST_ERROR")
    assert body["error"]["message"] == "The CIMS file list service did not answer within 0.3 s."
    assert time.perf_counter() - started < 1.4


def test_unreachable(make_client, tmp_path):
    with socket.socket() as probe:                 # a port nobody listens on
        probe.bind(("127.0.0.1", 0))
        port = probe.getsockname()[1]
    client = make_client(amazon_master=tmp_path, file_api_url=f"http://127.0.0.1:{port}/x", file_api_timeout=3)
    body = error_of(file_numbers(client, customer="amazon"), 502, "FILE_LIST_ERROR")
    assert body["error"]["message"].startswith("The CIMS file list service cannot be reached (")
    assert "network" in body["error"]["hint"]


def test_log_lines_never_hold_the_credentials(files_client, service, caplog):
    with caplog.at_level(logging.INFO, logger="so_portal"):
        file_numbers(files_client, customer="amazon")
        service.body = {"statusCode": 1001, "StatusMessage": "Down for maintenance"}
        file_numbers(files_client, customer="walmart")
    lines = [r.getMessage() for r in caplog.records if r.getMessage().startswith("file-numbers ")]
    assert "customer=amazon buyer='Amazon' result=OK count=2" in lines[0]
    assert "customer=walmart buyer='Walmart' result=FILE_LIST_ERROR" in lines[1] and "Down for maintenance" in lines[1]
    assert all("dGVzdDpzZWNyZXQ" not in r.getMessage() for r in caplog.records)


def test_in_the_api_docs(files_client):
    schema = files_client.get("/openapi.json").json()
    operation = schema["paths"]["/api/file-numbers"]["get"]
    assert {p["name"] for p in operation["parameters"]} == {"customer", "buyer"}
    assert "502" in operation["responses"]


def test_method_not_allowed(files_client):
    error_of(files_client.post("/api/file-numbers", params={"customer": "amazon"}), 405, "METHOD_NOT_ALLOWED")


# --- settings ------------------------------------------------------------------------------------

def test_settings_file_api(tmp_path):
    default = Settings()
    assert (default.file_api_url, default.file_api_auth, default.file_api_timeout) == (DEFAULT_FILE_API_URL, None, 20.0)
    settings = Settings.from_env({"SO_PORTAL_FILE_API_URL": " http://cims.local/api/files ",
                                  "SO_PORTAL_FILE_API_AUTH": "  Basic abc=  "})
    assert (settings.file_api_url, settings.file_api_auth) == ("http://cims.local/api/files", "Basic abc=")
    assert "abc=" not in repr(settings)                              # a secret: not in tracebacks and logs
    assert Settings.from_env({"SO_PORTAL_FILE_API_AUTH": "   "}).file_api_auth is None


@pytest.mark.parametrize("name, value", [("SO_PORTAL_FILE_API_URL", "data2.epicbd.com/CIMS_API"),
                                         ("SO_PORTAL_FILE_API_URL", "ftp://data2.epicbd.com/x"),
                                         ("SO_PORTAL_FILE_API_URL", "https://"),
                                         ("SO_PORTAL_FILE_API_URL", "https://a b.com/x"),
                                         ("SO_PORTAL_FILE_API_AUTH", "Basic abc\r\nX-Evil: 1")])
def test_settings_file_api_invalid(name, value):
    with pytest.raises(ConfigError, match=name) as info:
        Settings.from_env({name: value})
    if name.endswith("AUTH"):
        assert "abc" not in str(info.value)                          # the secret is not repeated


def test_settings_timeout_invalid():
    with pytest.raises(ConfigError, match="timeout"):
        Settings(file_api_timeout=0)
