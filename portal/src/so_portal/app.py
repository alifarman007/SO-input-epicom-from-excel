"""The web app: the page (GET / and /static/*), GET /api/health, GET /api/customers, POST /api/extract,
GET /api/file-numbers, POST /api/epicoms/check, POST /api/epicoms/send and /api/kontoor/exceptions (GET, POST).

Every non-200 response is the error envelope (see PortalError.envelope). Uploads are read into
memory, checked, handed to the customer's extractor in a worker thread, and never saved.
"""

from __future__ import annotations

import json
import logging
import math
import mimetypes
import re
import time
import unicodedata
from contextlib import asynccontextmanager
from http import HTTPStatus
from pathlib import Path
from typing import Any, AsyncIterator, Callable, Mapping

import anyio
import next_so
from fastapi import FastAPI, File, Form, Query, Request, UploadFile
from fastapi.exceptions import RequestValidationError
from starlette.concurrency import run_in_threadpool
from starlette.datastructures import Headers, MutableHeaders
from starlette.exceptions import HTTPException
from starlette.responses import FileResponse
from starlette.responses import JSONResponse as StarletteJSONResponse
from starlette.staticfiles import StaticFiles
from starlette.types import ASGIApp, Message, Receive, Scope, Send

from . import epicoms
from ._version import __version__
from .config import MB, Settings
from .customers import (CUSTOMERS, Registry, check_format, check_second_file, choose_customer, missing_second_file,
                        one_file_only, parse_account, parse_customer, parse_size_ratio, parse_style, parse_tab)
from .detect import inspect_sheets, is_next, with_next
from .errors import PortalError, busy, internal_error, is_error
from .file_numbers import choose_buyer, fetch_file_numbers
from .kontoor import EXCEPTIONS_HINT, KontoorOrders

log = logging.getLogger("so_portal")

STATIC_DIR = Path(__file__).resolve().parent / "static"
mimetypes.add_type("font/woff2", ".woff2")  # the page's IBM Plex fonts (Windows may not know .woff2)
EXTRACT_PATH = "/api/extract"
MAX_FILES = 2              # 'file', and 'file2' for a customer that sends two files (Uniqlo); the limit is per file
MULTIPART_OVERHEAD = MB    # room for the multipart headers and the text fields ('customer', 'size_ratio', 'account', ...)
LOG_KEY = "so_portal.log"  # scope key: what the request's log line says (see PortalMiddleware)
SECURITY_HEADERS = {"X-Content-Type-Options": "nosniff", "Referrer-Policy": "no-referrer"}
CSP = ("default-src 'self'; img-src 'self' data:; style-src 'self'; script-src 'self'; connect-src 'self'; "
       "base-uri 'none'; form-action 'self'; frame-ancestors 'none'")
UPLOAD_HINT = ("Send the Excel file as multipart/form-data in the field 'file', e.g. "
               "curl -F \"file=@order.xlsx\" http://127.0.0.1:8000/api/extract")
_ENVELOPE = 'Error envelope: {"status": "ERROR", "error": {"code", "message", "hint", "id"}, "customer", "file"}'
_ERROR_CODES = {400: "NO_FILE, EMPTY_FILE, INVALID_CUSTOMER, STYLE_MISSING, TAB_MISSING (then also \"tabs\": the month tabs "
                     "to choose from), BAD_REQUEST", 413: "FILE_TOO_LARGE",
                415: "NOT_EXCEL, ENCRYPTED_FILE, UNSUPPORTED_FORMAT",
                422: "CUSTOMER_NOT_DETECTED, WRONG_CUSTOMER, INVALID_FILE", 500: "INTERNAL_ERROR",
                503: "MASTER_DATA_ERROR, BUSY, EPICOMS_ERROR and EXCEPTIONS_ERROR (Kontoor)"}
ERROR_RESPONSES: dict[int | str, dict[str, Any]] = {status: {"description": f"{codes}. {_ENVELOPE}"}
                                                    for status, codes in _ERROR_CODES.items()}
EPICOMS_MAX_BODY = 64 * MB   # the page's JSON of a big file (Amazon, 10,000 lines) is a few MB
EPICOMS_RESPONSES: dict[int | str, dict[str, Any]] = {
    400: {"description": f"BAD_REQUEST, INVALID_CUSTOMER. {_ENVELOPE}"},
    409: {"description": f"VERSION_CONFLICT (send only): another upload of this order was sent meanwhile. {_ENVELOPE}"},
    413: {"description": f"REQUEST_TOO_LARGE. {_ENVELOPE}"},
    422: {"description": f"NOT_SENDABLE (send only): not a PASS result, or no order lines. {_ENVELOPE}"},
    500: {"description": f"INTERNAL_ERROR. {_ENVELOPE}"},
    503: {"description": f"EPICOMS_ERROR: the Epicoms test store cannot be read or written. {_ENVELOPE}"}}
_CHECK_BODY = {"required": True, "content": {"application/json": {"schema": {"type": "object", "example": {
    "customer": "dunnes", "account": None, "orders": [
        {"po": "87804", "style": "2517200", "colour": "DENIM", "size": "8", "delivery_date": None, "quantity": 274,
         "file_no": "EPVN-01867"}]}}}}}
_SEND_BODY = {"required": True, "content": {"application/json": {"schema": {"type": "object", "example": {
    "so_id": None, "version": 1, "report": {"customer": "dunnes", "status": "PASS", "file": "order.xlsx", "orders": [
        {"po": "87804", "style": "2517200", "colour": "DENIM", "size": "8", "delivery_date": None, "quantity": 274,
         "file_no": "EPVN-01867"}]}}}}}}
EXCEPTIONS_RESPONSES: dict[int | str, dict[str, Any]] = {
    400: {"description": f"BAD_REQUEST. {_ENVELOPE}"},
    503: {"description": f"EXCEPTIONS_ERROR: the list cannot be read or written. {_ENVELOPE}"}}
_EXCEPTIONS_BODY = {"required": True, "content": {"application/json": {"schema": {"type": "object", "example": {
    "styles": ["201WAAL", "203WAAL", "75098AA"]}}}}}
FILE_LIST_RESPONSES: dict[int | str, dict[str, Any]] = {
    400: {"description": f"BAD_REQUEST, INVALID_CUSTOMER. {_ENVELOPE}"},
    502: {"description": f"FILE_LIST_ERROR: the CIMS file list service failed (not reachable, no answer in time, "
                         f"refused, statusCode 1001, or not a file list). {_ENVELOPE}"},
    500: {"description": f"INTERNAL_ERROR. {_ENVELOPE}"}}


class JSONResponse(StarletteJSONResponse):
    """JSON as UTF-8, with non-ASCII text kept as is (ensure_ascii=False)."""

    def render(self, content: Any) -> bytes:
        return json.dumps(content, ensure_ascii=False, allow_nan=False, separators=(",", ":")).encode("utf-8")


def error_response(error: PortalError, headers: Mapping[str, str] | None = None) -> JSONResponse:
    """The error envelope with its HTTP status. The security headers are added here too, because
    the 500 handler runs outside PortalMiddleware."""
    return JSONResponse(error.envelope(), status_code=error.status,
                        headers={**(headers or {}), **SECURITY_HEADERS})


def no_file(reason: str = "No file was uploaded.") -> PortalError:
    return PortalError("NO_FILE", f"{reason} Send the Excel file in the field 'file' (multipart/form-data).", 400,
                       "Choose the order Excel file and upload it.")


def empty_file(name: str) -> PortalError:
    return PortalError("EMPTY_FILE", f"'{name}' is empty (0 bytes).", 400,
                       "Choose the saved order file and upload it again.")


def too_large(limit_mb: float, *, size: int | None = None, file: str | None = None) -> PortalError:
    """FILE_TOO_LARGE; ``size`` is the request's Content-Length when that is how it was found."""
    subject = f"'{file}'" if file else "The upload"
    measured = f" ({size / MB:,.1f} MB)" if size else ""
    return PortalError("FILE_TOO_LARGE", f"{subject}{measured} is larger than the upload limit of {limit_mb:g} MB.",
                       413, "Upload a smaller file (the limit is set on the server: SO_PORTAL_MAX_UPLOAD_MB).",
                       file=file)


def clean_file_name(raw: str | None) -> str:
    """The uploaded file's base name: no folders, no control characters, at most 200 characters."""
    name = re.split(r"[\\/]", raw or "")[-1]
    name = "".join(ch for ch in name if unicodedata.category(ch) not in ("Cc", "Cf", "Zl", "Zp")).strip()
    if len(name) > 200:
        stem, dot, ext = name.rpartition(".")
        name = f"{stem[:199 - len(ext)]}.{ext}" if dot and 0 < len(ext) <= 10 else name[:200]
    return name or "upload.xlsx"


async def read_upload(file: UploadFile, settings: Settings, name: str) -> bytes:
    """The uploaded bytes, read in chunks; FILE_TOO_LARGE as soon as there are more than the limit."""
    limit = settings.max_upload_bytes
    chunks: list[bytes] = []
    size = 0
    while chunk := await file.read(min(MB, limit + 1 - size)):
        chunks.append(chunk)
        size += len(chunk)
        if size > limit:
            raise too_large(settings.max_upload_mb, file=name)
    return b"".join(chunks)


class JobLimit:
    """At most ``size`` extractions at the same time, each in a worker thread; other requests wait."""

    def __init__(self, size: int) -> None:
        self.size = size
        self._semaphore: anyio.Semaphore | None = None

    async def run(self, func: Callable[..., Any], *args: Any) -> Any:
        if self._semaphore is None:   # made on first use, inside the event loop
            self._semaphore = anyio.Semaphore(self.size)
        async with self._semaphore:
            return await run_in_threadpool(func, *args)


class CheckLimit:
    """At most ``size`` of Next's checks at the same time (each starts a process: see next_so.isolated). The others wait
    in the event loop, holding no worker thread, at most ``wait`` seconds; then BUSY. (Smaller than next_so.isolated's
    MAX_CHILDREN, so that a process is left for reading a Next file.)"""

    def __init__(self, size: int, wait: float) -> None:
        self.size, self.wait = size, wait
        self._semaphore: anyio.Semaphore | None = None

    @asynccontextmanager
    async def slot(self, file_name: str) -> AsyncIterator[None]:
        if self._semaphore is None:   # made on first use, inside the event loop
            self._semaphore = anyio.Semaphore(self.size)
        try:
            with anyio.fail_after(self.wait):
                await self._semaphore.acquire()
        except TimeoutError:
            raise busy(f"'{file_name}' is not read now: other files are being read.", file_name) from None
        try:
            yield
        finally:
            self._semaphore.release()


class PortalMiddleware:
    """Pure ASGI middleware: security headers on every response (+ CSP and no-cache on the page),
    FILE_TOO_LARGE from Content-Length before an upload is read, one log line per extraction."""

    def __init__(self, app: ASGIApp, settings: Settings) -> None:
        self.app = app
        self.settings = settings
        self.max_body = MAX_FILES * settings.max_upload_bytes + MULTIPART_OVERHEAD

    async def __call__(self, scope: Scope, receive: Receive, send: Send) -> None:
        if scope["type"] != "http":
            await self.app(scope, receive, send)
            return
        page = scope["path"] == "/" or scope["path"].startswith("/static/")

        async def send_with_headers(message: Message) -> None:
            if message["type"] == "http.response.start":
                headers = MutableHeaders(scope=message)
                headers.update(SECURITY_HEADERS)
                if page:
                    headers.update({"Content-Security-Policy": CSP, "Cache-Control": "no-cache"})
            await send(message)

        if scope["method"] != "POST" or scope["path"] != EXTRACT_PATH:
            await self.app(scope, receive, send_with_headers)
            return
        started = time.perf_counter()
        length = _content_length(scope)
        try:
            if length is not None and length > self.max_body:
                error = too_large(self.settings.max_upload_mb, size=length)
                scope[LOG_KEY] = {"result": error.code}
                await error_response(error)(scope, receive, send_with_headers)
            else:
                await self.app(scope, receive, send_with_headers)
        finally:
            info = scope.get(LOG_KEY) or {}
            size = info.get("bytes") if info.get("bytes") is not None else length
            log.info("extract customer=%s file=%r bytes=%s result=%s lines=%s units=%s time=%.2fs",
                     info.get("customer"), info.get("file"), size, info.get("result", "INTERNAL_ERROR"),
                     info.get("lines"), info.get("units"), time.perf_counter() - started)


def _not_json(constant: str) -> Any:
    raise ValueError(f"{constant} is not a JSON number")


def _finite(text: str) -> float:
    """A JSON number with a decimal point or exponent; 1e400 (infinite as a float) is refused like NaN."""
    value = float(text)
    if not math.isfinite(value):
        raise ValueError(f"{text} is too large a number")
    return value


async def read_json(request: Request, limit: int | None = None, hint: str = epicoms.BODY_HINT) -> Any:
    """The request's JSON body: REQUEST_TOO_LARGE above ``limit`` bytes (default EPICOMS_MAX_BODY; from
    Content-Length, and while reading), BAD_REQUEST when it is not JSON (NaN and Infinity are not JSON either).
    ``hint``: what to send instead."""
    limit = EPICOMS_MAX_BODY if limit is None else limit

    def too_big() -> PortalError:
        return PortalError("REQUEST_TOO_LARGE", f"The request is larger than {limit / MB:g} MB.", 413,
                           "Send fewer order lines at a time.")
    length = _content_length(request.scope)
    if length is not None and length > limit:
        raise too_big()
    chunks: list[bytes] = []
    size = 0
    async for chunk in request.stream():
        size += len(chunk)
        if size > limit:
            raise too_big()
        chunks.append(chunk)
    try:
        return json.loads(b"".join(chunks).decode("utf-8-sig"), parse_constant=_not_json, parse_float=_finite)
    except (UnicodeDecodeError, ValueError, RecursionError):
        raise PortalError("BAD_REQUEST", "The request body is not JSON.", 400, hint) from None


def _content_length(scope: Scope) -> int | None:
    try:
        return int(Headers(scope=scope).get("content-length", ""))
    except ValueError:
        return None


def _http_error(request: Request, exc: HTTPException, settings: Settings) -> PortalError:
    """The PortalError for an HTTPException: unknown route, wrong method, unreadable request, ..."""
    status, path = exc.status_code, request.url.path[:200]
    if status == 404:
        return PortalError("NOT_FOUND", f"There is nothing at {path}.", 404,
                           "The page is at / and the API under /api (see /docs).")
    if status == 405:
        allowed = (exc.headers or {}).get("Allow")
        use = f"; use {allowed}" if allowed else ""
        return PortalError("METHOD_NOT_ALLOWED", f"{request.method} is not allowed on {path}{use}.", 405,
                           "See /docs for the API.")
    if status == 413:
        return too_large(settings.max_upload_mb)
    detail = str(exc.detail).rstrip(".")
    if status == 400:
        return PortalError("BAD_REQUEST", f"The request could not be read: {detail}.", 400, UPLOAD_HINT)
    try:
        code = HTTPStatus(status).name
    except ValueError:
        code = f"HTTP_{status}"
    return PortalError(code, f"{detail}.", status)


def _validation_error(exc: RequestValidationError) -> PortalError:
    """NO_FILE when the 'file' field is the problem (e.g. text instead of a file), else BAD_REQUEST."""
    problems = exc.errors()
    if any(tuple(problem.get("loc") or ())[-1:] == ("file",) for problem in problems):
        return no_file("The field 'file' holds text, not a file.")
    details = "; ".join(_problem(problem) for problem in problems) or "unknown problem"
    return PortalError("BAD_REQUEST", f"The request is not valid: {details}.", 400, UPLOAD_HINT)


def _problem(problem: Mapping[str, Any]) -> str:
    field = ".".join(str(part) for part in problem.get("loc") or ()
                     if part not in ("body", "query", "path", "header", "cookie"))
    message = str(problem.get("msg") or "invalid").rstrip(".")
    return f"field '{field}': {message}" if field else message


def create_app(settings: Settings | None = None) -> FastAPI:
    """The portal app; ``settings`` default: Settings.from_env() (the SO_PORTAL_* environment variables)."""
    settings = settings or Settings.from_env()
    store = epicoms.TestStore(settings.epicoms_store)
    kontoor = KontoorOrders(store, settings.kontoor_exceptions)
    registry = Registry(settings.amazon_master, kontoor)
    jobs = JobLimit(settings.max_jobs)
    checks = CheckLimit(max(1, next_so.isolated.MAX_CHILDREN - 1), next_so.isolated.WAIT_SECONDS)
    upload_mb = int(settings.max_upload_mb) if float(settings.max_upload_mb).is_integer() else settings.max_upload_mb

    @asynccontextmanager
    async def lifespan(app: FastAPI) -> AsyncIterator[None]:
        try:   # load the Amazon master data before the first upload; a problem must not stop the server
            await run_in_threadpool(registry.master.get)
        except Exception as exc:
            log.warning("Amazon master data not loaded; Amazon uploads fail until it is fixed: %s", exc)
        yield

    app = FastAPI(title="SO Portal", version=__version__, lifespan=lifespan,
                  description="Upload a customer order Excel file (Amazon, Dunnes Stores, Walmart, Quince, Dockers, "
                              "Kiabi, Next, Academy, Kontoor; Uniqlo sends two files) and get the order lines as JSON. "
                              "Quince files have no sizes: send the size ratio (% per size) in `size_ratio`. Kiabi files "
                              "have no style number: send it in `style`. Kontoor's order comes in two steps: the master "
                              "file first (its month in `tab`), every `size` null; then the PO files, which fill in the "
                              "sizes of the version sent last. Import into the ERP only when `status` is `PASS`.")
    app.state.settings = settings
    app.state.registry = registry
    app.state.epicoms = store
    app.add_middleware(PortalMiddleware, settings=settings)

    def respond(request: Request, error: PortalError, headers: Mapping[str, str] | None = None) -> JSONResponse:
        request.scope[LOG_KEY] = {"customer": error.customer, "file": error.file, "result": error.code}
        return error_response(error, headers)

    @app.exception_handler(PortalError)
    async def on_portal_error(request: Request, exc: PortalError) -> JSONResponse:
        return respond(request, exc)

    @app.exception_handler(HTTPException)
    async def on_http_error(request: Request, exc: HTTPException) -> JSONResponse:
        return respond(request, _http_error(request, exc, settings), exc.headers)

    @app.exception_handler(RequestValidationError)
    async def on_invalid_request(request: Request, exc: RequestValidationError) -> JSONResponse:
        return respond(request, _validation_error(exc))

    @app.exception_handler(Exception)
    async def on_unexpected(request: Request, exc: Exception) -> JSONResponse:
        doing = "reading the file" if request.url.path == EXTRACT_PATH else "handling the request"
        return respond(request, internal_error(exc, doing=doing))

    @app.get("/", include_in_schema=False)
    async def page() -> FileResponse:
        index = STATIC_DIR / "index.html"
        if not index.is_file():
            raise PortalError("NOT_FOUND", "The web page is not installed (static/index.html is missing).", 404,
                              "Use the API under /api (see /docs), or install the portal again.")
        return FileResponse(index)

    @app.get("/api/health", summary="Server status (always 200)")
    async def health() -> JSONResponse:
        """`status` is "degraded" when a customer cannot be used (Amazon without its master data)."""
        customers = await run_in_threadpool(registry.health)
        ready = all(entry["ready"] for entry in customers.values())
        return JSONResponse({"status": "ok" if ready else "degraded", "version": __version__,
                             "max_upload_mb": upload_mb, "customers": customers})

    @app.get("/api/customers", summary="The customers and the files they send")
    async def customers() -> JSONResponse:
        return JSONResponse({"max_upload_mb": upload_mb, "customers": [c.info() for c in CUSTOMERS.values()]})

    async def read_checked(upload: UploadFile, name: str, known: dict[str, Any],
                           chosen: str | None = None) -> tuple[bytes, str, Any]:
        """The bytes of one uploaded file, its sniffed format and the customer detection from its sheets (``chosen``:
        the chosen customer, None for auto: see inspect_workbook)."""
        data = await read_upload(upload, settings, name)                  # FILE_TOO_LARGE
        known["bytes"] = (known["bytes"] or 0) + len(data)
        if not data:
            raise empty_file(name)                                        # EMPTY_FILE
        # NOT_EXCEL, ENCRYPTED_FILE (sniffed bytes), INVALID_FILE (cannot be opened)
        kind, detection, check = await run_in_threadpool(inspect_sheets, data, name, chosen)
        if check:                                                         # Next's check: BUSY
            async with checks.slot(name):
                if await run_in_threadpool(is_next, data, name):
                    detection = with_next(detection)
        return data, kind, detection

    async def run_extraction(form: Any, file: UploadFile | None, file2: UploadFile | None,
                             customer_value: str | None, ratio_value: str | None,
                             account_value: str | None, style_value: str | None, tab_value: str | None,
                             known: dict[str, Any]) -> dict[str, Any]:
        """The steps of POST /api/extract, in order. ``known`` collects customer / file / bytes."""
        for field in ("file", "file2"):                                    # BAD_REQUEST
            if len(form.getlist(field)) > 1:
                raise PortalError("BAD_REQUEST", f"Too many files: more than one file in the field '{field}'. Send "
                                                 "the order file in 'file' (Uniqlo: its second file in 'file2').",
                                  400, UPLOAD_HINT)
        chosen = parse_customer(customer_value)                           # INVALID_CUSTOMER
        known["customer"] = chosen
        if file is None or not (file.filename or "").strip():
            raise no_file()                                               # NO_FILE
        known["file"] = name = clean_file_name(file.filename)
        data, kind, detection = await read_checked(file, name, known, chosen)
        target, detected = choose_customer(detection, chosen)             # CUSTOMER_NOT_DETECTED, WRONG_CUSTOMER
        known["customer"] = target.id
        check_format(target, kind, name)                                  # UNSUPPORTED_FORMAT
        ratio = parse_size_ratio(target, ratio_value)                     # BAD_REQUEST (Quince only)
        account = parse_account(target, account_value)                    # BAD_REQUEST (Dockers only)
        style = parse_style(target, style_value)                          # BAD_REQUEST (Kiabi only)
        tab = parse_tab(target, tab_value)                                # BAD_REQUEST (Kontoor only)
        second = file2 is not None and bool((file2.filename or "").strip())
        if target.file2 is None:
            if second:
                raise one_file_only(target, clean_file_name(file2.filename))   # BAD_REQUEST
            # INVALID_FILE, MASTER_DATA_ERROR, STYLE_MISSING (Kiabi), TAB_MISSING and EPICOMS_ERROR (Kontoor)
            report = await jobs.run(registry.run, target.id, data, name, None, None, ratio, account, style, tab)
        else:
            if not second:
                raise missing_second_file(target, name)                   # NO_FILE
            known["file"] = name2 = clean_file_name(file2.filename)
            data2, kind2, detection2 = await read_checked(file2, name2, known, target.id)
            check_second_file(target, detection2, name2)                  # WRONG_CUSTOMER
            check_format(target, kind2, name2)                            # UNSUPPORTED_FORMAT
            known["file"] = f"{name} + {name2}"
            report = await jobs.run(registry.run, target.id, data, name, data2, name2)   # INVALID_FILE
        return {"customer": target.id, "customer_name": target.name, "detected": detected, **report}

    @app.post(EXTRACT_PATH, summary="Order lines (JSON) from a customer order Excel file",
              responses=ERROR_RESPONSES, max_body_size=MAX_FILES * settings.max_upload_bytes + MULTIPART_OVERHEAD,
              form_limits={"max_files": MAX_FILES})
    async def extract(
        request: Request,
        file: UploadFile | None = File(None, description="The order workbook (.xlsx, .xlsm; .xls too, except "
                                                         "Dunnes and Walmart; Amazon also .xlsb, .ods). "
                                                         "Uniqlo: one of its two files"),
        file2: UploadFile | None = File(None, description="Uniqlo only: its other file. Uniqlo sends the Raw "
                                                          "Material Order List Report and the Finished Goods "
                                                          "Order List; either may be 'file'"),
        customer: str | None = Form(None, description="auto (default), amazon, dunnes, walmart, uniqlo, quince, "
                                                      "dockers, kiabi, next, academy or kontoor"),
        size_ratio: str | None = Form(None, description='Quince only (its file has no sizes): the size ratio as JSON, '
                                                        '{"*": {"XS": 10.3, "S": 29.5, "M": 32.2, "L": 19.5, "XL": 8.5}} '
                                                        '(percent per size, adding up to 100; "*" = every style, or '
                                                        'name a style). Without it a Quince file gives no order lines'),
        account: str | None = Form(None, description="Dockers only: the account, now only liverpool (the default). "
                                                     "IAC, RETRO, ORBICO, KARMA, BR and MODALUX are coming"),
        style: str | None = Form(None, description="Kiabi only (its file is the order of one style, without the style "
                                                   "number): the style number, e.g. FKS27SDBROD; what comes after an @ "
                                                   "is left out. Not needed when the file name has it "
                                                   "(FKS27SDBROD@EA1601.xlsx)"),
        tab: str | None = Form(None, description="Kontoor only: the month tab of its master file, e.g. Oct Buy. Without it a "
                                                 "master file with several tabs gives TAB_MISSING, with the tabs to choose "
                                                 "from. Not used for its PO files"),
        customer_query: str | None = Query(None, alias="customer",
                                           description="The same as a query parameter; the form field wins"),
    ) -> JSONResponse:
        """200: `{"customer", "customer_name", "detected", ...the extractor's report}`. Import the
        `orders` into the ERP only when `status` is "PASS". Any other status code: the error envelope."""
        known: dict[str, Any] = {"customer": None, "file": None, "bytes": None}
        try:
            form = await request.form()   # already read for the parameters above: only counts the parts
            body = await run_extraction(form, file, file2, customer if customer is not None else customer_query,
                                        size_ratio, account, style, tab, known)
            response = JSONResponse(body)
        except BaseException as exc:
            if not is_error(exc):
                raise
            error = exc if isinstance(exc, PortalError) else internal_error(
                exc, customer=known["customer"], file=known["file"])
            error.customer = error.customer or known["customer"]
            error.file = error.file or known["file"]
            request.scope[LOG_KEY] = {**known, "result": error.code}
            return error_response(error)
        finally:
            for upload in (file, file2):
                if upload is not None:
                    await upload.close()
        totals = body.get("totals") or {}
        request.scope[LOG_KEY] = {**known, "result": body.get("status"), "lines": totals.get("lines"),
                                  "units": totals.get("quantity")}
        return response

    @app.get("/api/file-numbers", summary="The buyer's active file numbers (to assign the order lines to)",
             responses=FILE_LIST_RESPONSES)
    async def file_numbers(
        customer: str | None = Query(None, description="amazon, dunnes, walmart, uniqlo, quince, dockers, kiabi, next, "
                                                       "academy or kontoor: asks for that customer's buyer (Amazon, Dunnes, "
                                                       "Walmart, Uniqlo, Quince, Dockers, Kiabi, Next, Academy, Kontoor)"),
        buyer: str | None = Query(None, description="Optional: the buyer name to ask for instead, e.g. GU"),
    ) -> JSONResponse:
        """200: `{"customer", "buyer", "count", "file_numbers": ["EPVN-01867", ...]}`, read from the CIMS
        service GetBuyerWiseActiveFileList (nothing is saved). On the page every order line is assigned to
        one of these file numbers. 502 FILE_LIST_ERROR when the service fails."""
        chosen, name = choose_buyer(customer, buyer)                       # BAD_REQUEST, INVALID_CUSTOMER
        started = time.perf_counter()
        try:
            numbers = await run_in_threadpool(fetch_file_numbers, name, settings, chosen)   # FILE_LIST_ERROR
        except PortalError as exc:
            log.warning("file-numbers customer=%s buyer=%r result=%s time=%.2fs: %s", chosen, name, exc.code,
                        time.perf_counter() - started, exc.message)
            raise
        log.info("file-numbers customer=%s buyer=%r result=OK count=%d time=%.2fs", chosen, name, len(numbers),
                 time.perf_counter() - started)
        return JSONResponse({"customer": chosen, "buyer": name, "count": len(numbers), "file_numbers": numbers})

    @app.post("/api/epicoms/check", summary="Was this order sent to Epicoms before? The version it becomes, and what "
                                            "changed", responses=EPICOMS_RESPONSES, openapi_extra={"requestBody": _CHECK_BODY})
    async def epicoms_check(request: Request) -> JSONResponse:
        """Body: `{"customer", "account" (Dockers), "orders": [the order lines]}`. 200: `{"mode": "test", "found",
        "so_id", "version" (1 = a new sales order), "previous" ({version, sent_at, file, lines, quantity} of the version
        sent last, or null), "summary", "changes" (quantity changed / line added / line removed), "carry" (per line: the
        file number it had then)}`. The same order = the same customer and at least one of the same styles and orders
        (a style with its PO or order plan number). Until the Epicoms APIs are given, "sent" means kept in the test store
        on this server (`SO_PORTAL_EPICOMS_STORE`).

        Kontoor: send also `based_on`, `tab` and `title` as `/api/extract` gave them. The order is the one the file was read
        on top of; 409 VERSION_CONFLICT when another version of it was sent since (read the file again). Two more kinds of
        `changes`, one entry per style and CRD: `sized` (its sizes were filled in) and `coloured` (another colour)."""
        started = time.perf_counter()
        body = await read_json(request)                                    # REQUEST_TOO_LARGE, BAD_REQUEST
        answer = await run_in_threadpool(epicoms.check, store, body)       # BAD_REQUEST, INVALID_CUSTOMER, EPICOMS_ERROR
        summary = answer.get("summary") or {}
        log.info("epicoms-check customer=%s so=%s version=%s changed=%s added=%s removed=%s time=%.2fs",
                 answer["customer"], answer["so_id"], answer["version"], summary.get("changed"), summary.get("added"),
                 summary.get("removed"), time.perf_counter() - started)
        return JSONResponse(answer)

    @app.post("/api/epicoms/send", summary="Send to Epicoms (test mode: kept on this server until Epicoms is connected)",
              responses=EPICOMS_RESPONSES, openapi_extra={"requestBody": _SEND_BODY})
    async def epicoms_send(request: Request) -> JSONResponse:
        """Body: `{"so_id" and "version" as /api/epicoms/check said (so_id null for a new sales order), "report": the
        page's JSON (status PASS, the order lines with file_no)}`. 200: `{"status": "SENT", "mode": "test", "so_id",
        "version", "sent_at", "file", "lines", "quantity", "message"}`. 409 VERSION_CONFLICT when another upload of
        the order was sent meanwhile (check again); 422 NOT_SENDABLE for a result that is not PASS or has no lines."""
        started = time.perf_counter()
        body = await read_json(request)
        try:
            answer = await run_in_threadpool(epicoms.send, store, body)    # ... + VERSION_CONFLICT, NOT_SENDABLE
        except PortalError as exc:
            log.warning("epicoms-send customer=%s result=%s time=%.2fs: %s", exc.customer, exc.code,
                        time.perf_counter() - started, exc.message)
            raise
        log.info("epicoms-send customer=%s so=%s version=%s lines=%s units=%s result=SENT time=%.2fs", answer["customer"],
                 answer["so_id"], answer["version"], answer["lines"], answer["quantity"], time.perf_counter() - started)
        return JSONResponse(answer)

    @app.get("/api/kontoor/exceptions", summary="Kontoor: the styles whose colour is typed by hand",
             responses={503: EXCEPTIONS_RESPONSES[503]})
    async def kontoor_exceptions() -> JSONResponse:
        """200: `{"styles": [...], "expected": 18 (how many there are in all), "default": [the 13 known ones]}`. The colour of
        every other style is its style number."""
        return JSONResponse(await run_in_threadpool(kontoor.answer))

    @app.post("/api/kontoor/exceptions", summary="Kontoor: keep this list of exception styles",
              responses=EXCEPTIONS_RESPONSES, openapi_extra={"requestBody": _EXCEPTIONS_BODY})
    async def save_kontoor_exceptions(request: Request) -> JSONResponse:
        """Body: `{"styles": [the whole list]}`. 200: the same answer as GET. It counts for every file read from then on."""
        body = await read_json(request, MB, EXCEPTIONS_HINT)
        return JSONResponse(await run_in_threadpool(kontoor.save, body))

    app.mount("/static", StaticFiles(directory=STATIC_DIR, check_dir=False), name="static")
    return app


app = create_app()
