"""Kontoor's order comes in two steps, so its files are read together with what was sent to Epicoms before.

1. The master file (a tab per month) has the style, the CRD and the quantity, but no sizes: it is sent first, with every
   size null (version 1).
2. The PO files come 30 to 60 days later, one by one. Each fills in the sizes of its styles, on top of the version sent
   last, and is sent as the next version.

So nothing is kept apart from what was sent: the report of the version sent last has all that is needed to go on (see
kontoor_so). The answer says which version a file was read on top of: ``based_on`` {"so_id", "version"}, null for a new
order.

The styles whose colour is typed by hand (the exception styles) are a list that can be changed on the page; once it was
changed it is kept in the file SO_PORTAL_KONTOOR_EXCEPTIONS (by default portal/data/kontoor-exceptions.json).
"""

from __future__ import annotations

import logging
import threading
from pathlib import Path
from typing import TYPE_CHECKING, Any

import kontoor_so

from .errors import PortalError
from .files import read_json, write_json

if TYPE_CHECKING:
    from .epicoms import TestStore

log = logging.getLogger("so_portal")

CUSTOMER = "kontoor"
MAX_EXCEPTIONS = 500
MAX_STYLE_CHARS = 40
EXCEPTIONS_HINT = 'Send JSON: {"styles": ["201WAAL", "75098AA", ...]}, the whole list (not only the new ones).'


class KontoorOrders:
    """Reads Kontoor's files on top of the orders sent before, and keeps the list of exception styles."""

    def __init__(self, store: TestStore, exceptions_file: Path) -> None:
        self.store = store
        self.exceptions_file = Path(exceptions_file)
        self._lock = threading.Lock()

    # --- the files

    def extract(self, data: bytes, name: str, tab: str | None = None) -> dict[str, Any]:
        """The report of a master file (its month tab ``tab``) or of a PO file. Raises kontoor_so.TabError when the tab must
        be chosen, kontoor_so.InputFileError for another file, EPICOMS_ERROR when what was sent cannot be read."""
        saved: dict[str, dict[str, Any]] = {}
        versions: dict[str, int] = {}
        for so_id, version, report in self.store.last_reports(CUSTOMER):     # the order sent last at the end
            try:
                kontoor_so.SalesOrder.from_report(report)
            except ValueError as exc:            # (send checks this too: only a file changed by hand gets here)
                raise PortalError("EPICOMS_ERROR", f"Version {version} of {so_id} in the Epicoms test store is no longer a "
                                                   f"whole Kontoor order: {exc}.", 503,
                                  f"Put its file back, or delete the folder {so_id} in {self.store.folder}.",
                                  customer=CUSTOMER) from exc
            saved[so_id], versions[so_id] = report, version
        report = kontoor_so.extract_orders(data, name=name, tab=tab, exceptions=self.exceptions(), saved=saved)
        so_id = report["based_on"]
        report["based_on"] = None if so_id is None else {"so_id": so_id, "version": versions[so_id]}
        return report

    # --- the exception styles

    def exceptions(self) -> list[str]:
        """The exception styles: the list that was kept, else the 13 that are known."""
        kept = self._read()
        return list(kontoor_so.DEFAULT_EXCEPTIONS) if kept is None else kept

    def answer(self) -> dict[str, Any]:
        """GET /api/kontoor/exceptions."""
        return {"styles": self.exceptions(), "expected": kontoor_so.EXPECTED_EXCEPTIONS,
                "default": list(kontoor_so.DEFAULT_EXCEPTIONS)}

    def save(self, body: Any) -> dict[str, Any]:
        """POST /api/kontoor/exceptions: this list from now on. BAD_REQUEST when it is not a list of style numbers."""
        styles = body.get("styles") if isinstance(body, dict) else None
        if not isinstance(styles, list) or not all(isinstance(style, str) for style in styles):
            raise _bad("'styles' must be a list of style numbers.")
        if len(styles) > MAX_EXCEPTIONS:
            raise _bad(f"The list has {len(styles):,} styles; at most {MAX_EXCEPTIONS}.")
        cleaned = kontoor_so.clean_exceptions(styles)
        for style in cleaned:
            if len(style) > MAX_STYLE_CHARS or not style.isprintable():
                raise _bad(f"'{style[:MAX_STYLE_CHARS]}' is not a style number.")
        with self._lock:
            try:
                write_json(self.exceptions_file, {"styles": cleaned}, indent=2)
            except (OSError, ValueError) as exc:
                raise self._error("written", exc) from exc
        log.info("kontoor-exceptions styles=%d file=%s", len(cleaned), self.exceptions_file)
        return self.answer()

    def _read(self) -> list[str] | None:
        """The list in the file; None when there is no file (the list was never changed)."""
        with self._lock:
            try:
                styles = read_json(self.exceptions_file)["styles"]
                if not isinstance(styles, list):
                    raise ValueError("'styles' is no list")
                return kontoor_so.clean_exceptions(styles)
            except FileNotFoundError:
                return None
            except (OSError, ValueError, KeyError, TypeError) as exc:
                raise self._error("read", exc) from exc

    def _error(self, doing: str, exc: Exception) -> PortalError:
        detail = " ".join(f"{type(exc).__name__}: {exc}".split())[:300]
        return PortalError("EXCEPTIONS_ERROR", f"Kontoor's list of exception styles cannot be {doing} ({detail}).", 503,
                           f"Check the file {self.exceptions_file} on the portal server (SO_PORTAL_KONTOOR_EXCEPTIONS). "
                           "Without the file the list starts again from the known styles.", customer=CUSTOMER)


def _bad(message: str) -> PortalError:
    return PortalError("BAD_REQUEST", message, 400, EXCEPTIONS_HINT, customer=CUSTOMER)
