"""The three customers, the Amazon master data cache, and run(customer, data, name) -> report."""

from __future__ import annotations

import logging
import threading
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, NamedTuple

import dunnes_so
import so_builder
import walmart_so
from dunnes_so.excel import UNSUPPORTED_SUFFIXES as DUNNES_REFUSED_SUFFIXES
from so_builder.master import master_files

from .detect import FORMAT_NAMES, Detection
from .errors import PortalError, is_error

log = logging.getLogger("so_portal")


@dataclass(frozen=True)
class Customer:
    id: str
    name: str
    file: str                       # the file this customer sends (shown on the page)
    kind: str                       # the same, for sentences: "a Walmart AEX file"
    extensions: tuple[str, ...]
    formats: frozenset[str]         # sniffed workbook formats its extractor reads
    extra_fields: tuple[str, ...]   # order-line fields besides style, colour, size, delivery_date, quantity
    tool: str

    def info(self) -> dict[str, Any]:
        """The entry in GET /api/customers."""
        return {"id": self.id, "name": self.name, "file": self.file, "extensions": list(self.extensions),
                "extra_fields": list(self.extra_fields)}


CUSTOMERS: dict[str, Customer] = {customer.id: customer for customer in (
    Customer("amazon", "Amazon", "Order Commit file (sheet 'Vendor Central Excel Output')",
             "an Amazon Order Commit file", (".xlsx", ".xlsm", ".xlsb", ".xls", ".ods"),
             frozenset({"xlsx", "xlsb", "xls", "ods"}), (), f"so-builder {so_builder.__version__}"),
    Customer("dunnes", "Dunnes Stores", "Order Commit file (PO sheets + SKU sheet)",
             "a Dunnes Stores Order Commit file", (".xlsx", ".xlsm"), frozenset({"xlsx"}), ("po",),
             f"dunnes-so {dunnes_so.__version__}"),
    Customer("walmart", "Walmart", "AEX file (Store Summary + Pack Details sheets)", "a Walmart AEX file",
             (".xlsx", ".xlsm"), frozenset({"xlsx"}), ("source",), f"walmart-so {walmart_so.__version__}"),
)}
CHOICES = ("auto", *CUSTOMERS)
MASTER_HINT = ("The Amazon master data on the server must be fixed: put the ASIN master file in the master "
               "data folder (SO_PORTAL_AMAZON_MASTER), then try again.")


# --- which customer ----------------------------------------------------------------------------

def parse_customer(value: str | None) -> str | None:
    """The chosen customer id; None for auto-detect (empty or "auto"). Raises INVALID_CUSTOMER."""
    key = (value or "").strip().lower()
    if key in ("", "auto"):
        return None
    if key in CUSTOMERS:
        return key
    shown = (value or "").strip()
    shown = shown if len(shown) <= 40 else shown[:40] + "…"
    raise PortalError("INVALID_CUSTOMER", f"Unknown customer '{shown}'. Use one of: {', '.join(CHOICES)}.", 400,
                      "Leave it empty (or 'auto') to recognise the customer from the sheet names.")


def choose_customer(detection: Detection, chosen: str | None) -> tuple[Customer, bool]:
    """The customer whose extractor runs, and whether it was auto-detected.

    Auto: exactly one customer must match. Chosen: refused only when the sheet names clearly belong
    to another customer; when they match nobody, the chosen extractor still runs.
    """
    if chosen is None:
        if detection.customer is None:
            raise _not_detected(detection)
        return CUSTOMERS[detection.customer], True
    if detection.candidates and chosen not in detection.candidates:
        others = [CUSTOMERS[c] for c in detection.candidates]
        hint = (f"Choose {others[0].name} (or Auto-detect) and upload it again." if len(others) == 1 else
                f"Choose the right customer ({' or '.join(c.name for c in others)}) and upload it again.")
        raise PortalError("WRONG_CUSTOMER", f"This file looks like {' or '.join(c.kind for c in others)}, but "
                                            f"{CUSTOMERS[chosen].name} was chosen.", 422, hint)
    return CUSTOMERS[chosen], False


def _not_detected(detection: Detection) -> PortalError:
    shown = ", ".join(f"'{s}'" for s in detection.sheets[:10]) or "none"
    if len(detection.sheets) > 10:
        shown += f" and {len(detection.sheets) - 10} more"
    hint = "Choose the customer (Amazon, Dunnes Stores or Walmart) and upload it again."
    if detection.candidates:
        names = " and ".join(CUSTOMERS[c].name for c in detection.candidates)
        message = f"The sheet names fit more than one customer ({names}), so the customer cannot be chosen " \
                  f"automatically. Sheets: {shown}."
    elif detection.note:
        message = f"{detection.note} Sheets: {shown}."
        hint = "Upload the Amazon Order Commit file instead; the master data is already on the server."
    else:
        message = f"The customer cannot be recognised from the sheet names. Sheets: {shown}."
    return PortalError("CUSTOMER_NOT_DETECTED", message, 422, hint)


def check_format(customer: Customer, kind: str, file_name: str) -> None:
    """UNSUPPORTED_FORMAT when the customer's extractor cannot read this workbook format."""
    if kind not in customer.formats:
        raise PortalError("UNSUPPORTED_FORMAT", f"'{file_name}' is {FORMAT_NAMES[kind]}; {customer.name} files "
                                                "can only be read as .xlsx.", 415,
                          "Open it in Excel, choose File > Save As > Excel Workbook (*.xlsx), and upload the "
                          ".xlsx file.")


# --- the Amazon master data --------------------------------------------------------------------

class _Loaded(NamedTuple):
    master: so_builder.Master
    signature: tuple[tuple[str, int, int], ...]
    loaded_at: str


class MasterCache:
    """The Amazon ASIN master data: loaded once, reloaded when its files change. Thread-safe."""

    def __init__(self, path: Path) -> None:
        self.path = Path(path)
        self._lock = threading.Lock()
        self._loaded: _Loaded | None = None

    def get(self) -> so_builder.Master:
        """The master data; raises so_builder.MasterDataError when it cannot be loaded."""
        return self._load().master

    def status(self) -> dict[str, Any]:
        """For GET /api/health: ready, error and a summary of the master data. Never raises."""
        try:
            loaded = self._load()
        except BaseException as exc:
            if not is_error(exc):
                raise
            return {"ready": False, "error": str(exc) or type(exc).__name__, "master": None}
        return {"ready": True, "error": None,
                "master": {"c_asins": len(loaded.master), "files": [f["file"] for f in loaded.master.files],
                           "loaded_at": loaded.loaded_at}}

    def _load(self) -> _Loaded:
        with self._lock:
            try:
                files = master_files(self.path)
                signature = tuple((str(path), *_stat(path)) for path in files)
                if self._loaded is not None and self._loaded.signature == signature:
                    return self._loaded
                master = so_builder.load_master(files)
            except BaseException as exc:
                if not is_error(exc):
                    raise
                self._loaded = None   # never keep using master data that is no longer what is on disk
                if isinstance(exc, Exception) and not isinstance(exc, OSError):
                    raise             # MasterDataError as is; anything else is a bug (INTERNAL_ERROR)
                raise so_builder.MasterDataError(f"The master data in {self.path} cannot be read "
                                                 f"({type(exc).__name__}: {exc}).") from exc
            self._loaded = _Loaded(master, signature, datetime.now(timezone.utc).isoformat(timespec="seconds"))
            log.info("Amazon master data loaded: %s C-ASINs from %s", f"{len(master):,}",
                     ", ".join(f["file"] for f in master.files))
            return self._loaded


def _stat(path: Path) -> tuple[int, int]:
    stat = path.stat()
    return stat.st_mtime_ns, stat.st_size


# --- running the extractors --------------------------------------------------------------------

class Registry:
    """Runs the customer extractors and holds the Amazon master data cache."""

    def __init__(self, amazon_master: Path) -> None:
        self.master = MasterCache(amazon_master)

    def health(self) -> dict[str, dict[str, Any]]:
        """Per customer: ready, tool, error (Amazon also: master). (Re)loads the master if needed."""
        amazon = self.master.status()
        entries: dict[str, dict[str, Any]] = {}
        for customer in CUSTOMERS.values():
            entry: dict[str, Any] = {"ready": True, "tool": customer.tool, "error": None}
            if customer.id == "amazon":
                entry.update(amazon)
            entries[customer.id] = entry
        return entries

    def run(self, customer_id: str, data: bytes, name: str) -> dict[str, Any]:
        """The extractor's report (unchanged). Blocking: call it in a worker thread.

        InputFileError -> INVALID_FILE, MasterDataError -> MASTER_DATA_ERROR; any other exception is
        raised as is (the caller turns it into INTERNAL_ERROR).
        """
        customer = CUSTOMERS[customer_id]
        try:
            if customer_id == "amazon":
                return so_builder.build_sales_orders(data, master=self.master.get(), name=name)
            if customer_id == "dunnes":
                report = dunnes_so.extract_orders(data, name=_dunnes_name(name))
                # the report shows the uploaded name, as for the other customers (same key order)
                return report if report.get("file") == name else {**report, "file": name}
            return walmart_so.extract_orders(data, name=name)
        except so_builder.MasterDataError as exc:
            raise PortalError("MASTER_DATA_ERROR", str(exc), 503, MASTER_HINT, customer=customer_id,
                              file=name) from exc
        except (so_builder.SOBuilderError, dunnes_so.DunnesError, walmart_so.WalmartError) as exc:
            raise PortalError("INVALID_FILE", str(exc), 422, f"Check that this is {customer.kind}.",
                              customer=customer_id, file=name) from exc


def _dunnes_name(name: str) -> str:
    """dunnes_so refuses a name ending in .xls/.xlsb/.ods/.csv, but the bytes were sniffed as .xlsx
    (only then is it called): give it the name with .xlsx so a renamed file is still read. The
    report's ``file`` is set back to the uploaded name afterwards."""
    stem, dot, suffix = name.rpartition(".")
    if dot and stem and f".{suffix.lower()}" in DUNNES_REFUSED_SUFFIXES:
        return f"{stem}.xlsx"
    return name
