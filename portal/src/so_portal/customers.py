"""The customers, the Amazon master data cache, and run(customer, data, name[, data2, name2, size_ratio, account,
style, tab]) -> report."""

from __future__ import annotations

import json
import logging
import threading
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path
from typing import TYPE_CHECKING, Any, NamedTuple

import academy_so
import dockers_so
import dunnes_so
import kiabi_so
import kontoor_so
import next_so
import quince_so
import so_builder
import uniqlo_so
import walmart_so
from dunnes_so.excel import UNSUPPORTED_SUFFIXES as DUNNES_REFUSED_SUFFIXES
from so_builder.master import master_files

from .detect import FORMAT_NAMES, Detection
from .errors import PortalError, busy, is_error

if TYPE_CHECKING:
    from .kontoor import KontoorOrders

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
    file2: str | None = None        # the second file, for a customer that sends two (field 'file2')
    # a customer whose file has no sizes (Quince): the sizes of the size ratio (% per size) the page asks for,
    # sent in the field 'size_ratio'; () for every other customer
    ratio_sizes: tuple[str, ...] = ()
    # a customer that orders through several accounts (Dockers): the accounts that can be read now, (id, name), and
    # the names of the ones that are coming; sent in the field 'account'; () for every other customer
    accounts: tuple[tuple[str, str], ...] = ()
    accounts_coming: tuple[str, ...] = ()
    # a customer whose file does not have the style number (Kiabi): the page asks for it next to the upload; sent in
    # the field 'style'
    needs_style: bool = False
    # a customer whose order comes in two steps (Kontoor): the master file first (the month tab is sent in the field
    # 'tab'), every size null; then the PO files, which fill in the sizes of the version sent last (see kontoor.py)
    two_steps: bool = False

    def info(self) -> dict[str, Any]:
        """The entry in GET /api/customers."""
        return {"id": self.id, "name": self.name, "file": self.file, "file2": self.file2,
                "extensions": list(self.extensions), "extra_fields": list(self.extra_fields),
                "ratio_sizes": list(self.ratio_sizes) or None,
                "accounts": [{"id": i, "name": n} for i, n in self.accounts] or None,
                "accounts_coming": list(self.accounts_coming) or None, "needs_style": self.needs_style,
                "two_steps": self.two_steps}


CUSTOMERS: dict[str, Customer] = {customer.id: customer for customer in (
    Customer("amazon", "Amazon", "Order Commit file (sheet 'Vendor Central Excel Output')",
             "an Amazon Order Commit file", (".xlsx", ".xlsm", ".xlsb", ".xls", ".ods"),
             frozenset({"xlsx", "xlsb", "xls", "ods"}), (), f"so-builder {so_builder.__version__}"),
    Customer("dunnes", "Dunnes Stores", "Order Commit file (PO sheets + SKU sheet)",
             "a Dunnes Stores Order Commit file", (".xlsx", ".xlsm"), frozenset({"xlsx"}), ("po",),
             f"dunnes-so {dunnes_so.__version__}"),
    Customer("walmart", "Walmart", "AEX file (Store Summary + Pack Details sheets)", "a Walmart AEX file",
             (".xlsx", ".xlsm"), frozenset({"xlsx"}), ("source",), f"walmart-so {walmart_so.__version__}"),
    Customer("uniqlo", "Uniqlo", "Raw Material Order List Report (sheet 'ExcelOut(Color)')",
             "a Uniqlo Raw Material / Finished Goods Order List", (".xlsx", ".xlsm", ".xls"),
             frozenset({"xlsx", "xls"}), ("order_plan_number",), f"uniqlo-so {uniqlo_so.__version__}",
             file2="Finished Goods Order List (sheet 'ExcelOut(PO)')"),
    Customer("quince", "Quince", "Forecast file (sheet 'Detail')", "a Quince forecast file", (".xlsx", ".xlsm", ".xls"),
             frozenset({"xlsx", "xls"}), (), f"quince-so {quince_so.__version__}", ratio_sizes=quince_so.DEFAULT_SIZES),
    Customer("dockers", "Dockers", "Liverpool Order Commit file (sheet 'EPIC')",
             "a Dockers Liverpool Order Commit file", (".xlsx", ".xlsm", ".xls"), frozenset({"xlsx", "xls"}),
             ("po", "upc"), f"dockers-so {dockers_so.__version__}", accounts=tuple(dockers_so.ACCOUNTS.items()),
             accounts_coming=dockers_so.COMING_ACCOUNTS),
    Customer("kiabi", "Kiabi", "Order Commit file (one style per file)", "a Kiabi Order Commit file",
             (".xlsx", ".xlsm", ".xls"), frozenset({"xlsx", "xls"}), ("shipment",), f"kiabi-so {kiabi_so.__version__}",
             needs_style=True),
    Customer("next", "Next", "Contract Confirmation Report", "a Next Contract Confirmation Report",
             (".xlsx", ".xlsm", ".xls"), frozenset({"xlsx", "xls"}), ("po", "type", "delivery_no", "item_option"),
             f"next-so {next_so.__version__}"),
    Customer("academy", "Academy", "Order Commit file (sheet 'Complex Pack Item Details')",
             "an Academy Order Commit file", (".xlsx", ".xlsm", ".xls"), frozenset({"xlsx", "xls"}), ("po",),
             f"academy-so {academy_so.__version__}"),
    Customer("kontoor", "Kontoor", "Master file (choose its month tab), then the PO files with the sizes",
             "a Kontoor master file or PO file", (".xlsx", ".xlsm", ".xls"), frozenset({"xlsx", "xls"}),
             ("po", "master_style", "size_group"), f"kontoor-so {kontoor_so.__version__}", two_steps=True),
)}
READ_AS = {"xlsx": ".xlsx", "xls": ".xls", "xlsb": ".xlsb", "ods": ".ods"}
CHOICES = ("auto", *CUSTOMERS)
RATIO_HINT = ('Send the size ratio as JSON in the field size_ratio: {"*": {"XS": 10, "S": 30, "M": 40, "L": 20}} '
              '(percent per size, adding up to 100; "*" = every style, or name a style: {"W-LKT-54": {...}}).')
MASTER_HINT = ("The Amazon master data on the server must be fixed: put the ASIN master file in the master "
               "data folder (SO_PORTAL_AMAZON_MASTER), then try again.")
SAVE_AGAIN_HINT = ("Open the file in Excel, delete any stray value far outside the table (Ctrl+End goes to the last "
                   "cell), save it as .xlsx (Excel Workbook) and upload the saved file.")
TOO_BIG_HINT = ("Check that no text in the file is far too long (an Excel cell holds at most 32,767 characters); a "
                "report with that many order lines must be sent in parts.")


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
        hint = (f"Choose {others[0].name} and upload it again." if len(others) == 1 else
                f"Choose the right customer ({' or '.join(c.name for c in others)}) and upload it again.")
        raise PortalError("WRONG_CUSTOMER", f"This file looks like {' or '.join(c.kind for c in others)}, but "
                                            f"{CUSTOMERS[chosen].name} was chosen.", 422, hint)
    return CUSTOMERS[chosen], False


def check_second_file(customer: Customer, detection: Detection, file_name: str) -> None:
    """WRONG_CUSTOMER when the second file of a two-file customer clearly belongs to another customer."""
    if detection.candidates and customer.id not in detection.candidates:
        other = CUSTOMERS[detection.candidates[0]]
        raise PortalError("WRONG_CUSTOMER", f"The second file '{file_name}' looks like {other.kind}, not like "
                                            f"{customer.kind}.", 422, _both_hint(customer), file=file_name)


def missing_second_file(customer: Customer, file_name: str) -> PortalError:
    """NO_FILE: a two-file customer (Uniqlo) was sent one file."""
    return PortalError("NO_FILE", f"{customer.name} needs two files, the {_label(customer.file)} and the "
                                  f"{_label(customer.file2 or '')}, but only '{file_name}' was sent. Send the other "
                                  "one in the field 'file2'.", 400, _both_hint(customer), file=file_name)


def one_file_only(customer: Customer, file_name: str) -> PortalError:
    """BAD_REQUEST: a second file ('file2') was sent for a customer that sends one file."""
    return PortalError("BAD_REQUEST", f"{customer.name} sends one file, but a second file ('{file_name}') was sent "
                                      "in the field 'file2'.", 400,
                       "Send only the order file, in the field 'file'. 'file2' is for Uniqlo's second file.")


def parse_size_ratio(customer: Customer, value: str | None) -> dict[str, Any] | None:
    """The size ratio sent in the field 'size_ratio' (JSON), checked; None when none was sent.

    Only for a customer whose file has no sizes (Quince); BAD_REQUEST for any other customer, for text
    that is not JSON, and for a ratio quince_so cannot use (not a percentage, not 100% in all, ...).
    """
    if value is None or not value.strip():
        return None
    if not customer.ratio_sizes:
        raise PortalError("BAD_REQUEST", f"{customer.name} files have sizes, so the field 'size_ratio' is not used for "
                                         f"them; it is for Quince only.", 400, "Send the order file without size_ratio.")
    try:
        ratio = json.loads(value, object_pairs_hook=quince_so.unique_keys)   # a key twice: SizeRatioError
        quince_so.parse_ratios(ratio)
    except quince_so.SizeRatioError as exc:
        raise PortalError("BAD_REQUEST", f"size_ratio: {exc}", 400, RATIO_HINT) from exc
    except RecursionError as exc:          # (not a ValueError) nesting deeper than the json module reads
        raise PortalError("BAD_REQUEST", "The field 'size_ratio' is not valid JSON (nested too deep).", 400,
                          RATIO_HINT) from exc
    except ValueError as exc:
        raise PortalError("BAD_REQUEST", f"The field 'size_ratio' is not valid JSON ({exc}).", 400, RATIO_HINT) from exc
    return ratio


def parse_account(customer: Customer, value: str | None) -> str | None:
    """The account sent in the field 'account', checked; None when the customer has no accounts.

    Only for a customer with accounts (Dockers): empty means the default account. BAD_REQUEST for any other
    customer when an account is sent, and for an account that is coming or unknown.
    """
    if not customer.accounts:
        if value is None or not value.strip():
            return None
        raise PortalError("BAD_REQUEST", f"{customer.name} files have no accounts, so the field 'account' is not used "
                                         "for them; it is for Dockers only.", 400,
                          "Send the order file without account.")
    try:
        return dockers_so.parse_account(value)
    except dockers_so.AccountError as exc:
        raise _account_error(customer, exc) from exc


def _account_error(customer: Customer, exc: Exception) -> PortalError:
    usable = ", ".join(name for _, name in customer.accounts)
    coming = ", ".join(customer.accounts_coming)
    return PortalError("BAD_REQUEST", f"account: {exc}", 400,
                       f"Use one of these accounts: {usable}. These are coming and cannot be used yet: {coming}.")


def parse_style(customer: Customer, value: str | None) -> str | None:
    """The style number sent in the field 'style', checked (what comes after an @ is left out); None when none was sent.

    Only for a customer whose file does not have it (Kiabi); BAD_REQUEST for any other customer, and for a text that
    cannot be a style number. Without one, the extractor takes it from the file name (else STYLE_MISSING).
    """
    if not customer.needs_style:
        if value is None or not value.strip():
            return None
        raise PortalError("BAD_REQUEST", f"{customer.name} files have the style numbers in them, so the field 'style' is "
                                         "not used for them; it is for Kiabi only.", 400,
                          "Send the order file without style.")
    try:
        return kiabi_so.clean_style(value)
    except kiabi_so.StyleError as exc:
        raise _style_error(exc) from exc


def _style_error(exc: kiabi_so.StyleError) -> PortalError:
    if isinstance(exc, kiabi_so.StyleMissingError):
        return PortalError("STYLE_MISSING", str(exc), 400, "Type the style no. (API: the field 'style'), then read the "
                                                           "file again.")
    return PortalError("BAD_REQUEST", f"style: {exc}", 400, "Send the style number of the file, e.g. FKS27SDBROD.")


def parse_tab(customer: Customer, value: str | None) -> str | None:
    """The month tab sent in the field 'tab'; None when none was sent (a master file with several tabs then gives
    TAB_MISSING, with the tabs to choose from). Only for a customer whose file has a tab per month (Kontoor);
    BAD_REQUEST for any other customer."""
    if value is None or not value.strip():
        return None
    if not customer.two_steps:
        raise PortalError("BAD_REQUEST", f"{customer.name} files have no month tabs, so the field 'tab' is not used for "
                                         "them; it is for Kontoor only.", 400, "Send the order file without tab.")
    return value.strip()


def _both_hint(customer: Customer) -> str:
    return (f"Choose both {customer.name} files ({_label(customer.file)} and {_label(customer.file2 or '')}) and "
            "upload them together.")


def _not_detected(detection: Detection) -> PortalError:
    shown = ", ".join(f"'{s}'" for s in detection.sheets[:10]) or "none"
    if len(detection.sheets) > 10:
        shown += f" and {len(detection.sheets) - 10} more"
    every = [c.name for c in CUSTOMERS.values()]
    hint = f"Choose the customer ({', '.join(every[:-1])} or {every[-1]}) and upload it again."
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
        readable = " or ".join(READ_AS[f] for f in READ_AS if f in customer.formats)
        raise PortalError("UNSUPPORTED_FORMAT", f"'{file_name}' is {FORMAT_NAMES[kind]}; {customer.name} files "
                                                f"can only be read as {readable}.", 415,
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

    def __init__(self, amazon_master: Path, kontoor: KontoorOrders | None = None) -> None:
        self.master = MasterCache(amazon_master)
        self.kontoor = kontoor          # its files are read on top of what was sent to Epicoms before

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

    def run(self, customer_id: str, data: bytes, name: str, data2: bytes | None = None,
            name2: str | None = None, size_ratio: dict[str, Any] | None = None,
            account: str | None = None, style: str | None = None, tab: str | None = None) -> dict[str, Any]:
        """The extractor's report (unchanged). Blocking: call it in a worker thread.

        ``data2`` / ``name2``: the second file of a two-file customer (Uniqlo). ``size_ratio``: the size
        ratio of a customer whose file has no sizes (Quince; see parse_size_ratio). ``account``: the account of
        a customer with accounts (Dockers; see parse_account). ``style``: the style number of the file of a customer
        whose file does not have it (Kiabi; see parse_style); None: the one in the file name, else STYLE_MISSING.
        ``tab``: the month tab of Kontoor's master file (see parse_tab); None: TAB_MISSING when it has several.
        InputFileError -> INVALID_FILE, MasterDataError -> MASTER_DATA_ERROR; any other exception is
        raised as is (the caller turns it into INTERNAL_ERROR).
        """
        customer = CUSTOMERS[customer_id]
        shown = f"{name} + {name2}" if name2 else name
        try:
            if customer_id == "amazon":
                return so_builder.build_sales_orders(data, master=self.master.get(), name=name)
            if customer_id == "dunnes":
                report = dunnes_so.extract_orders(data, name=_dunnes_name(name))
                # the report shows the uploaded name, as for the other customers (same key order)
                return report if report.get("file") == name else {**report, "file": name}
            if customer_id == "uniqlo":
                # the two files may come in either order: uniqlo_so tells them apart by their sheets
                return uniqlo_so.extract_orders(data, data2 if data2 is not None else b"",
                                                raw_material_name=name, finished_goods_name=name2)
            if customer_id == "quince":
                return quince_so.extract_orders(data, name=name, size_ratios=size_ratio)
            if customer_id == "dockers":
                return dockers_so.extract_orders(data, name=name, account=account)
            if customer_id == "kiabi":
                return kiabi_so.extract_orders(data, name=name, style=style)
            if customer_id == "academy":
                return academy_so.extract_orders(data, name=name)
            if customer_id == "kontoor":
                return self.kontoor.extract(data, name, tab)
            if customer_id == "next":           # in a process of its own: nothing in the file can stop the portal
                return next_so.isolated.extract_orders(data, name=name)
            return walmart_so.extract_orders(data, name=name)
        except dockers_so.AccountError as exc:      # (checked before, in parse_account; first: it is a DockersError)
            error = _account_error(customer, exc)
            error.customer, error.file = customer_id, shown
            raise error from exc
        except kiabi_so.StyleError as exc:
            error = _style_error(exc)
            error.customer, error.file = customer_id, shown
            raise error from exc
        except kontoor_so.TabError as exc:          # (first: it is a KontoorError)
            raise PortalError("TAB_MISSING", str(exc), 400, "Choose the month (API: the field 'tab', with the name of the "
                                                            "tab), then read the file again.", customer=customer_id,
                              file=shown, tabs=exc.tabs) from exc
        except quince_so.SizeRatioError as exc:     # (checked before, in parse_size_ratio)
            raise PortalError("BAD_REQUEST", f"size_ratio: {exc}", 400, RATIO_HINT, customer=customer_id,
                              file=shown) from exc
        except next_so.isolated.Busy as exc:        # (first: it is a NextError)
            raise busy(str(exc), shown) from exc
        except so_builder.MasterDataError as exc:
            raise PortalError("MASTER_DATA_ERROR", str(exc), 503, MASTER_HINT, customer=customer_id,
                              file=name) from exc
        except (so_builder.SOBuilderError, dunnes_so.DunnesError, walmart_so.WalmartError,
                uniqlo_so.UniqloError, quince_so.QuinceError, dockers_so.DockersError, kiabi_so.KiabiError,
                next_so.NextError, academy_so.AcademyError, kontoor_so.KontoorError) as exc:
            hint = (f"Check that the two files are the {customer.name} {_label(customer.file)} and "
                    f"{_label(customer.file2)}." if customer.file2 else f"Check that this is {customer.kind}.")
            if isinstance(exc, next_so.UnreadableFile):        # (a sheet too big or odd to read: not a wrong file)
                hint = TOO_BIG_HINT if getattr(exc, "kind", None) == "too_big" else SAVE_AGAIN_HINT
            raise PortalError("INVALID_FILE", str(exc), 422, hint, customer=customer_id, file=shown) from exc


def _label(file: str) -> str:
    """'Finished Goods Order List (sheet 'ExcelOut(PO)')' -> 'Finished Goods Order List'."""
    return file.split(" (")[0]


def _dunnes_name(name: str) -> str:
    """dunnes_so refuses a name ending in .xls/.xlsb/.ods/.csv, but the bytes were sniffed as .xlsx
    (only then is it called): give it the name with .xlsx so a renamed file is still read. The
    report's ``file`` is set back to the uploaded name afterwards."""
    stem, dot, suffix = name.rpartition(".")
    if dot and stem and f".{suffix.lower()}" in DUNNES_REFUSED_SUFFIXES:
        return f"{stem}.xlsx"
    return name
