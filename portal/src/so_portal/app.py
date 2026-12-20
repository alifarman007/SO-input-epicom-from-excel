"""The web app: the page (GET / and /static/*), GET /api/health, GET /api/customers, POST /api/extract,
GET /api/file-numbers.

Every non-200 response is the error envelope (see PortalError.envelope). Uploads are read into
memory, checked, handed to the customer's extractor in a worker thread, and never saved.
"""

from __future__ import annotations

import json
import logging
import mimetypes
import re
import time
import unicodedata
from contextlib import asynccontextmanager
from http import HTTPStatus
from pathlib import Path
from typing import Any, AsyncIterator, Callable, Mapping

import anyio
from fastapi import FastAPI, File, Form, Query, Request, UploadFile
from fastapi.exceptions import RequestValidationError
from starlette.concurrency import run_in_threadpool
from starlette.datastructures import Headers, MutableHeaders
from starlette.exceptions import HTTPException
from starlette.responses import FileResponse
from starlette.responses import JSONResponse as StarletteJSONResponse
from starlette.staticfiles import StaticFiles
from starlette.types import ASGIApp, Message, Receive, Scope, Send

from ._version import __version__
from .config import MB, Settings
from .customers import (CUSTOMERS, Registry, check_format, check_second_file, choose_customer, missing_second_file,
                        one_file_only, parse_account, parse_customer, parse_size_ratio)
from .detect import inspect_workbook
from .errors import PortalError, internal_error, is_error
from .file_numbers import choose_buyer, fetch_file_numbers

log = logging.getLogger("so_portal")

STATIC_DIR = Path(__file__).resolve().parent / "static"
mimetypes.add_type("font/woff2", ".woff2")  # the page's IBM Plex fonts (Windows may not know .woff2)
EXTRACT_PATH = "/api/extract"
MAX_FILES = 2              # 'file', and 'file2' for a customer that sends two files (Uniqlo); the limit is per file
MULTIPART_OVERHEAD = MB    # room for the multipart headers and the 'customer', 'size_ratio' and 'account' fields
LOG_KEY = "so_portal.log"  # scope key: what the request's log line says (see PortalMiddleware)
SECURITY_HEADERS = {"X-Content-Type-Options": "nosniff", "Referrer-Policy": "no-referrer"}
CSP = ("default-src 'self'; img-src 'self' data:; style-src 'self'; script-src 'self'; connect-src 'self'; "
       "base-uri 'none'; form-action 'self'; frame-ancestors 'none'")
UPLOAD_HINT = ("Send the Excel file as multipart/form-data in the field 'file', e.g. "
               "curl -F \"file=@order.xlsx\" http://127.0.0.1:8000/api/extract")
_ENVELOPE = 'Error envelope: {"status": "ERROR", "error": {"code", "message", "hint", "id"}, "customer", "file"}'
_ERROR_CODES = {400: "NO_FILE, EMPTY_FILE, INVALID_CUSTOMER, BAD_REQUEST", 413: "FILE_TOO_LARGE",
                415: "NOT_EXCEL, ENCRYPTED_FILE, UNSUPPORTED_FORMAT",
                422: "CUSTOMER_NOT_DETECTED, WRONG_CUSTOMER, INVALID_FILE", 500: "INTERNAL_ERROR",
                503: "MASTER_DATA_ERROR"}
ERROR_RESPONSES: dict[int | str, dict[str, Any]] = {status: {"description": f"{codes}. {_ENVELOPE}"}
                                                    for status, codes in _ERROR_CODES.items()}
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
    registry = Registry(settings.amazon_master)
    jobs = JobLimit(settings.max_jobs)
    upload_mb = int(settings.max_upload_mb) if float(settings.max_upload_mb).is_integer() else settings.max_upload_mb

    @asynccontextmanager
    async def lifespan(app: FastAPI) -> AsyncIterator[None]:
        try:   # load the Amazon master data before the first upload; a problem must not stop the server
            await run_in_threadpool(registry.master.get)
        except Exception as exc:
            log.warning("Amazon master data not loaded; Amazon uploads fail until it is fixed: %s", exc)
        yield

    app = FastAPI(title="SO Portal", version=__version__, lifespan=lifespan,
                  description="Upload a customer order Excel file (Amazon, Dunnes Stores, Walmart, Quince, Dockers; "
                              "Uniqlo sends two files) and get the order lines as JSON. Quince files have no sizes: "
                              "send the size ratio (% per size) in `size_ratio`. Import into the ERP only when "
                              "`status` is `PASS`.")
    app.state.settings = settings
    app.state.registry = registry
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

    async def read_checked(upload: UploadFile, name: str, known: dict[str, Any]) -> tuple[bytes, str, Any]:
        """The bytes of one uploaded file, its sniffed format and the customer detection from its sheets."""
        data = await read_upload(upload, settings, name)                  # FILE_TOO_LARGE
        known["bytes"] = (known["bytes"] or 0) + len(data)
        if not data:
            raise empty_file(name)                                        # EMPTY_FILE
        # NOT_EXCEL, ENCRYPTED_FILE (sniffed bytes), INVALID_FILE (cannot be opened)
        kind, detection = await run_in_threadpool(inspect_workbook, data, name)
        return data, kind, detection

    async def run_extraction(form: Any, file: UploadFile | None, file2: UploadFile | None,
                             customer_value: str | None, ratio_value: str | None,
                             account_value: str | None, known: dict[str, Any]) -> dict[str, Any]:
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
        data, kind, detection = await read_checked(file, name, known)
        target, detected = choose_customer(detection, chosen)             # CUSTOMER_NOT_DETECTED, WRONG_CUSTOMER
        known["customer"] = target.id
        check_format(target, kind, name)                                  # UNSUPPORTED_FORMAT
        ratio = parse_size_ratio(target, ratio_value)                     # BAD_REQUEST (Quince only)
        account = parse_account(target, account_value)                    # BAD_REQUEST (Dockers only)
        second = file2 is not None and bool((file2.filename or "").strip())
        if target.file2 is None:
            if second:
                raise one_file_only(target, clean_file_name(file2.filename))   # BAD_REQUEST
            # INVALID_FILE, MASTER_DATA_ERROR
            report = await jobs.run(registry.run, target.id, data, name, None, None, ratio, account)
        else:
            if not second:
                raise missing_second_file(target, name)                   # NO_FILE
            known["file"] = name2 = clean_file_name(file2.filename)
            data2, kind2, detection2 = await read_checked(file2, name2, known)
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
        file: UploadFile | None = File(None, description="The order workbook (.xlsx, .xlsm; Amazon also "
                                                         ".xlsb, .xls, .ods). Uniqlo: one of its two files"),
        file2: UploadFile | None = File(None, description="Uniqlo only: its other file. Uniqlo sends the Raw "
                                                          "Material Order List Report and the Finished Goods "
                                                          "Order List; either may be 'file'"),
        customer: str | None = Form(None, description="auto (default), amazon, dunnes, walmart, uniqlo, quince or "
                                                      "dockers"),
        size_ratio: str | None = Form(None, description='Quince only (its file has no sizes): the size ratio as JSON, '
                                                        '{"*": {"XS": 10.3, "S": 29.5, "M": 32.2, "L": 19.5, "XL": 8.5}} '
                                                        '(percent per size, adding up to 100; "*" = every style, or '
                                                        'name a style). Without it a Quince file gives no order lines'),
        account: str | None = Form(None, description="Dockers only: the account, now only liverpool (the default). "
                                                     "IAC, RETRO, ORBICO, KARMA, BR and MODALUX are coming"),
        customer_query: str | None = Query(None, alias="customer",
                                           description="The same as a query parameter; the form field wins"),
    ) -> JSONResponse:
        """200: `{"customer", "customer_name", "detected", ...the extractor's report}`. Import the
        `orders` into the ERP only when `status` is "PASS". Any other status code: the error envelope."""
        known: dict[str, Any] = {"customer": None, "file": None, "bytes": None}
        try:
            form = await request.form()   # already read for the parameters above: only counts the parts
            body = await run_extraction(form, file, file2, customer if customer is not None else customer_query,
                                        size_ratio, account, known)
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
        customer: str | None = Query(None, description="amazon, dunnes, walmart, uniqlo, quince or dockers: asks for "
                                                       "that customer's buyer (Amazon, Dunnes, Walmart, Uniqlo, "
                                                       "Quince, Dockers)"),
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

    app.mount("/static", StaticFiles(directory=STATIC_DIR, check_dir=False), name="static")
    return app


app = create_app()
