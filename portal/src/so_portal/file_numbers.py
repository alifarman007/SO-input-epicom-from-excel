"""A buyer's active file numbers, from the CIMS service GetBuyerWiseActiveFileList.

On the page the user assigns every order line to one of these file numbers (by hand: it cannot be
done automatically). The portal only reads the list; nothing is saved.

The service is called with POST {"buyer": "Amazon"} and answers
    {"Buyer": "Amazon", "FileList": [{"fileNo": "EPVN-01867", "buyer": "AMAZON"}, ...],
     "statusCode": 1002, "StatusMessage": "Success"}
statusCode 1001 is a failure; StatusMessage then says why.
"""

from __future__ import annotations

import http.client
import json
import re
import unicodedata
import urllib.error
import urllib.request
from typing import Any, Mapping

from ._version import __version__
from .config import MB, Settings
from .customers import CUSTOMERS
from .errors import PortalError

# The buyer name sent to the service for each customer. The page shows it and can ask for another
# one (e.g. "GU" for a Uniqlo order), and the API takes ?buyer=... for the same.
BUYERS: dict[str, str] = {"amazon": "Amazon", "dunnes": "Dunnes", "walmart": "Walmart", "uniqlo": "Uniqlo",
                          "quince": "Quince", "dockers": "Dockers", "kiabi": "Kiabi",
                          "next": "Next", "academy": "Academy", "kontoor": "Kontoor"}
SUCCESS = "1002"
MAX_ANSWER_BYTES = 5 * MB
MAX_BUYER_CHARS = 100
MAX_FILE_NO_CHARS = 100
SERVICE = "The CIMS file list service"
SERVICE_HINT = "Try again in a moment (Reload). If it keeps failing, check that the CIMS file list service is up."
NO_AUTH_HINT = ("The service needs credentials: set SO_PORTAL_FILE_API_AUTH on the portal server to the "
                "Authorization header used in Postman (e.g. \"Basic …\"), then restart the portal.")
BAD_AUTH_HINT = ("The credentials in SO_PORTAL_FILE_API_AUTH were refused: compare them with Postman's "
                 "Authorization, then restart the portal.")
_HEADER_LINE = re.compile(r"^([A-Za-z0-9!#$%&'*+.^_`|~-]+):\s*(.+)$")


def file_list_error(message: str, hint: str | None = SERVICE_HINT, *, customer: str | None = None) -> PortalError:
    """FILE_LIST_ERROR (502): the file list service failed or gave an answer that cannot be used."""
    return PortalError("FILE_LIST_ERROR", message, 502, hint, customer=customer)


def clean_text(value: Any) -> str:
    """One line of text: no control or format characters, single spaces, no spaces at the ends."""
    text = "".join(" " if unicodedata.category(ch) in ("Cc", "Zl", "Zp") else ch for ch in str(value or "")
                   if unicodedata.category(ch) != "Cf")
    return " ".join(text.split())


def choose_buyer(customer: str | None, buyer: str | None) -> tuple[str | None, str]:
    """(the customer id or None, the buyer name to ask the service for).

    ``buyer`` wins when given; else the customer's buyer from BUYERS. Raises INVALID_CUSTOMER for an
    unknown customer, BAD_REQUEST when there is neither (or the buyer name is too long).
    """
    key = (customer or "").strip().lower()
    if key in ("", "auto"):
        chosen = None
    elif key in CUSTOMERS:
        chosen = key
    else:
        shown = clean_text(customer)
        shown = shown if len(shown) <= 40 else shown[:40] + "…"
        raise PortalError("INVALID_CUSTOMER", f"Unknown customer '{shown}'. Use one of: {', '.join(CUSTOMERS)}.", 400,
                          "Or send the buyer name as CIMS knows it in 'buyer', e.g. ?buyer=Amazon.")
    name = clean_text(buyer)
    if len(name) > MAX_BUYER_CHARS:
        raise PortalError("BAD_REQUEST", f"The buyer name is too long ({len(name)} characters; at most "
                                         f"{MAX_BUYER_CHARS}).", 400, "Send the buyer name as CIMS knows it, e.g. Amazon.",
                          customer=chosen)
    if name:
        return chosen, name
    if chosen is None:
        every = ", ".join(CUSTOMERS)
        raise PortalError("BAD_REQUEST", f"Say whose file numbers: the customer ({every}) or the buyer name.", 400,
                          "e.g. /api/file-numbers?customer=amazon or /api/file-numbers?buyer=Amazon")
    return chosen, BUYERS[chosen]


def auth_header(value: str) -> tuple[str, str]:
    """SO_PORTAL_FILE_API_AUTH as a request header.

    "Basic dXNlcjpwYXNz" or "Bearer eyJ…" -> Authorization; a whole header line, such as
    "Authorization: Basic …" (as Postman's Code view shows it) or "X-Api-Key: abc" -> that header.
    """
    match = _HEADER_LINE.match(value.strip())
    if match:
        return match.group(1), match.group(2).strip()
    return "Authorization", value.strip()


class _NoRedirect(urllib.request.HTTPRedirectHandler):
    """A redirect is an error, never followed: following it would send the credentials to another
    address (and turn the POST into a GET)."""

    def redirect_request(self, req, fp, code, msg, headers, newurl):  # type: ignore[override]
        return None


_OPENER = urllib.request.build_opener(_NoRedirect)


def fetch_file_numbers(buyer: str, settings: Settings, customer: str | None = None) -> list[str]:
    """The buyer's active file numbers, in the service's order, each once. Blocking: run it in a
    worker thread. Raises FILE_LIST_ERROR (502) when the service fails or its answer cannot be used."""
    headers = {"Content-Type": "application/json; charset=utf-8", "Accept": "application/json",
               "User-Agent": f"so-portal/{__version__}"}
    if settings.file_api_auth:
        name, value = auth_header(settings.file_api_auth)
        headers[name] = value
    request = urllib.request.Request(settings.file_api_url, data=json.dumps({"buyer": buyer}).encode("utf-8"),
                                     headers=headers, method="POST")
    wait = f"{settings.file_api_timeout:g} s"
    try:
        with _OPENER.open(request, timeout=settings.file_api_timeout) as response:
            raw = response.read(MAX_ANSWER_BYTES + 1)
    except urllib.error.HTTPError as exc:
        raise _http_error(exc, settings, customer) from None
    except TimeoutError:
        raise file_list_error(f"{SERVICE} did not answer within {wait}.", customer=customer) from None
    except urllib.error.URLError as exc:
        if isinstance(exc.reason, TimeoutError):
            raise file_list_error(f"{SERVICE} did not answer within {wait}.", customer=customer) from None
        raise file_list_error(f"{SERVICE} cannot be reached ({_short(exc.reason)}).",
                              "Check the network connection of the portal server, and SO_PORTAL_FILE_API_URL.",
                              customer=customer) from None
    except (http.client.HTTPException, OSError) as exc:
        raise file_list_error(f"The connection to {SERVICE} broke off ({type(exc).__name__}: {_short(exc)}).",
                              customer=customer) from None
    return read_file_list(raw, customer)


def read_file_list(raw: bytes, customer: str | None = None) -> list[str]:
    """The file numbers in the service's answer (the bytes of its JSON body)."""
    if len(raw) > MAX_ANSWER_BYTES:
        raise file_list_error(f"{SERVICE} answered more than {MAX_ANSWER_BYTES // MB} MB: that is not a file list.",
                              customer=customer)
    try:
        data = json.loads(raw.decode("utf-8-sig"))
    except (UnicodeDecodeError, ValueError):
        raise file_list_error(f"{SERVICE} did not answer JSON ({_snippet(raw)}).", customer=customer) from None
    if not isinstance(data, dict):
        raise file_list_error(f"{SERVICE} answered JSON that is not a file list ({_snippet(raw)}).", customer=customer)
    status = _get(data, "statusCode")
    if status is not None and str(status).strip() != SUCCESS:
        message = clean_text(_get(data, "StatusMessage") or _get(data, "Message")) or "no message"
        raise file_list_error(f"{SERVICE} answered statusCode {clean_text(status)}: {message[:300]}",
                              "Check the buyer name, then press Reload.", customer=customer)
    files = _get(data, "FileList")
    if files is None and status is not None:
        return []                                         # statusCode 1002 and no list: no active file
    if not isinstance(files, list):
        raise file_list_error(f"{SERVICE} answered without a FileList ({_snippet(raw)}).", customer=customer)
    numbers: list[str] = []
    seen: set[str] = set()
    for item in files:
        value = _get(item, "fileNo") if isinstance(item, dict) else item
        if isinstance(value, bool) or not isinstance(value, (str, int)):
            continue
        number = clean_text(value)
        if number and len(number) <= MAX_FILE_NO_CHARS and number not in seen:
            seen.add(number)
            numbers.append(number)
    return numbers


def _http_error(exc: urllib.error.HTTPError, settings: Settings, customer: str | None) -> PortalError:
    """FILE_LIST_ERROR for an HTTP error status, with the service's own message when it sent one."""
    status = exc.code
    try:
        body = exc.read(64 * 1024)
    except Exception:
        body = b""
    finally:
        exc.close()
    detail = ""
    try:
        data = json.loads(body.decode("utf-8-sig")) if body else None
    except (UnicodeDecodeError, ValueError):
        data = None
    if isinstance(data, dict):
        detail = clean_text(_get(data, "StatusMessage") or _get(data, "Message"))[:300]
    reason = clean_text(exc.reason) if isinstance(exc.reason, str) else ""
    message = f"{SERVICE} answered HTTP {status}{f' {reason}' if reason else ''}{f': {detail}' if detail else '.'}"
    if status in (401, 403):
        hint = BAD_AUTH_HINT if settings.file_api_auth else NO_AUTH_HINT
    elif 300 <= status < 400:
        hint = "The service sent the request elsewhere (a redirect, not followed): check SO_PORTAL_FILE_API_URL."
    elif status in (404, 405):
        hint = "Check SO_PORTAL_FILE_API_URL: it must be the GetBuyerWiseActiveFileList address."
    else:
        hint = SERVICE_HINT
    return file_list_error(message, hint, customer=customer)


def _get(data: Any, key: str) -> Any:
    """data[key] with the key's case ignored (the service mixes statusCode and StatusMessage)."""
    if not isinstance(data, Mapping):
        return None
    if key in data:
        return data[key]
    lower = key.lower()
    for name, value in data.items():
        if isinstance(name, str) and name.lower() == lower:
            return value
    return None


def _short(value: Any) -> str:
    text = clean_text(value) or type(value).__name__
    return text if len(text) <= 200 else text[:199] + "…"


def _snippet(raw: bytes) -> str:
    text = clean_text(raw[:200].decode("utf-8", "replace"))
    return f"it starts with {text[:120]!r}" if text else "the answer is empty"
