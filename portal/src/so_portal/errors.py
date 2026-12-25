"""PortalError: a failed request, shown to the user as the error envelope (code, message, hint)."""

from __future__ import annotations

import logging
import secrets
from typing import Any

log = logging.getLogger("so_portal")


class PortalError(Exception):
    """A request that cannot be done: a code from the API table, an HTTP status, a plain message, a hint.

    ``customer`` and ``file`` are what was known when it failed; ``error_id`` is set only for
    INTERNAL_ERROR (the same id is in the server log, next to the traceback). ``tabs``: only for TAB_MISSING
    (Kontoor), the month tabs that can be chosen.
    """

    def __init__(self, code: str, message: str, status: int, hint: str | None = None, *,
                 customer: str | None = None, file: str | None = None, error_id: str | None = None,
                 tabs: list[dict[str, Any]] | None = None) -> None:
        super().__init__(message)
        self.code = code
        self.message = message
        self.status = status
        self.hint = hint
        self.customer = customer
        self.file = file
        self.error_id = error_id
        self.tabs = tabs

    def envelope(self) -> dict[str, Any]:
        """The JSON body of every non-200 response."""
        body = {"status": "ERROR",
                "error": {"code": self.code, "message": self.message, "hint": self.hint, "id": self.error_id},
                "customer": self.customer, "file": self.file}
        return body if self.tabs is None else {**body, "tabs": self.tabs}


def busy(message: str, file: str | None = None) -> PortalError:
    """BUSY (503): the upload could not be read now, as other uploads are being read (see next_so.isolated)."""
    return PortalError("BUSY", message, 503, "Other files are being read: upload it again in a minute.", file=file)


def is_error(exc: BaseException) -> bool:
    """An ordinary exception, or a Rust panic inside python-calamine (pyo3's PanicException is a
    BaseException). Anything else (Ctrl+C, task cancelled, ...) must be raised again."""
    return isinstance(exc, Exception) or type(exc).__name__ == "PanicException"


def internal_error(exc: BaseException, *, customer: str | None = None, file: str | None = None,
                   doing: str = "reading the file") -> PortalError:
    """INTERNAL_ERROR for an unexpected exception: logged with its traceback under a new 8-hex id."""
    error_id = secrets.token_hex(4)
    log.error("INTERNAL_ERROR id=%s customer=%s file=%r", error_id, customer, file, exc_info=exc)
    text = " ".join(str(exc).split())
    if len(text) > 300:
        text = text[:299] + "…"
    detail = f"{type(exc).__name__}: {text}" if text else type(exc).__name__
    return PortalError("INTERNAL_ERROR", f"Unexpected error while {doing} ({detail})", 500,
                       "Send the file and this error id to support.", customer=customer, file=file,
                       error_id=error_id)
