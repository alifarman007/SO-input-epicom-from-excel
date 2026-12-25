"""Send to Epicoms: every sales order is sent as a version, and an upload of the same order again is compared
with the version sent last (what changed: quantities, and lines (sizes, colours, ...) added or removed).

Epicoms is not connected yet: its two APIs (send a sales order; tell whether a style and order are already in
Epicoms) will be given later. Until then the portal is its own stand-in, a **test store** on this server (the folder
SO_PORTAL_EPICOMS_STORE, by default portal/data/epicoms-test):

- POST /api/epicoms/check finds the sales order an upload belongs to: the same customer (Dockers: the same account)
  and at least one of the same styles and orders (a style with its PO or order plan number, where the file has one;
  the style alone where it has none). This upload is then the next version, and its lines are compared with the
  last version sent (``compare``).
- POST /api/epicoms/send saves the page's JSON (the order lines with their file numbers) as the next version.

A customer whose order comes in two steps (Kontoor: the master file first, every size null; then the PO files with the
sizes) sends in its report which version it was read on top of, ``based_on``: that is the order it belongs to, and it
must be the version sent last (else VERSION_CONFLICT: the file must be read again). There a style that gets its sizes is
one change ("sized"), not a line removed and ten lines added.

Store layout: <store>/<customer>/<so id>/so.json (the sales order: its styles and orders, and one entry per
version) and v1.json, v2.json, ... (each version as sent). Deleting the folder starts again from nothing.

When the Epicoms APIs are given, only TestStore is replaced (find the sales order, its last lines, send); the
comparison and the answers of the two routes stay as they are.
"""

from __future__ import annotations

import logging
import math
import re
import threading
from datetime import datetime
from pathlib import Path
from typing import Any, Callable, Iterable, Mapping

import kontoor_so

from .customers import CUSTOMERS, parse_account, parse_customer
from .errors import PortalError
from .files import read_json as _read_json
from .files import write_json as _write_json

log = logging.getLogger("so_portal")

MODE = "test"                                    # "test": the test store; the Epicoms APIs are not connected yet
REF_FIELDS = ("po", "order_plan_number")         # the order a line belongs to, where the file has one
DATE_FIELDS = ("delivery_date", "in_store_date")
VALUE_FIELDS = frozenset({"quantity", "file_no"})   # what is not part of a line's identity
MAX_LINES = 1_000_000
MAX_QUANTITY = 1_000_000_000_000                 # a quantity above this is a mistake (and sums must stay finite)
CHECK_HINT = "Press Check again: the page then compares the lines with the version sent last."
READ_AGAIN_HINT = "Press Run again (or upload the file again): it is then read on top of the version sent last."
WHOLE_HINT = ("Send the whole result of /api/extract (the page's JSON), with 'styles', 'pos', 'tab', 'title' and "
              "'based_on'.")
BODY_HINT = ("Send JSON: POST /api/epicoms/check {\"customer\", \"account\", \"orders\": [...]}; POST /api/epicoms/send "
             "{\"so_id\", \"version\", \"report\": {...the page's JSON...}}.")
_SO_ID = re.compile(r"^TEST-[A-Z0-9]+-(\d{4,})$")


# --- what makes two order lines "the same line" ------------------------------------------------------------------

def _text(value: Any) -> str:
    """A value as lines are matched on it: text without outer or double spaces, in upper case (None and "" are both
    empty); a whole number written as 3030.0 is "3030"."""
    if value is None:
        return ""
    if isinstance(value, float) and math.isfinite(value) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split()).upper()


def key_fields(line: Mapping[str, Any]) -> dict[str, Any]:
    """The fields that tell a line apart, as the line has them: every field but the quantity and the file number.
    A line with an in-store date (Walmart, as the page keeps it) is told apart by that date: its delivery date is
    worked out on the page (in-store date minus the days gap), it is not in the file."""
    skip = set(VALUE_FIELDS)
    if "in_store_date" in line:
        skip.add("delivery_date")
    return {key: value for key, value in line.items() if key not in skip}


def line_key(line: Mapping[str, Any]) -> tuple[tuple[str, str], ...]:
    """Two lines are the same line when their key_fields are the same, compared as text (case, spaces and empty
    fields ignored). The date goes under one name, so that a Walmart line of the page (in_store_date) and of
    /api/extract (delivery_date = the file's in-store date) are the same line."""
    parts: list[tuple[str, str]] = []
    for key, value in key_fields(line).items():
        text = _text(value)
        if text:
            parts.append(("date" if key in DATE_FIELDS else str(key), text))
    return tuple(sorted(parts))


def identity(lines: Iterable[Mapping[str, Any]]) -> set[tuple[str, str]]:
    """The styles and orders of these lines: (PO or order plan number, "" when the file has none; style)."""
    found: set[tuple[str, str]] = set()
    for line in lines:
        style = _text(line.get("style"))
        if not style:
            continue
        ref = next((text for text in (_text(line.get(field)) for field in REF_FIELDS) if text), "")
        found.add((ref, style))
    return found


def style_date(line: Mapping[str, Any]) -> tuple[str, str]:
    """Two steps (Kontoor): the style and CRD of a line. The colour, the PO and the sizes come later."""
    return _text(line.get("style")), _text(line.get("delivery_date"))


def size_key(line: Mapping[str, Any]) -> tuple[str, str, str, str]:
    """Two steps (Kontoor): what tells a line apart is its style, CRD and size, not the PO (more POs may be added to a
    size) nor the colour (typed on the page)."""
    return *style_date(line), _text(line.get("size_group")), _text(line.get("size"))


def _num(value: float | int) -> float | int:
    """A sum of quantities as JSON should show it: 12, not 12.000000000001 (a whole number as an int)."""
    if isinstance(value, float):
        value = round(value, 6)
        if value.is_integer():
            return int(value)
    return value


def _group(lines: list[Mapping[str, Any]], key_of: Callable[[Mapping[str, Any]], tuple] = line_key,
           ) -> dict[tuple, dict[str, Any]]:
    """key -> {lines: [indexes], quantity: sum, first: the first line}, in the order the lines come."""
    groups: dict[tuple, dict[str, Any]] = {}
    for index, line in enumerate(lines):
        key = key_of(line)
        group = groups.get(key)
        if group is None:
            groups[key] = group = {"lines": [], "quantity": 0, "first": line}
        group["lines"].append(index)
        group["quantity"] += line.get("quantity") or 0
    return groups


def _file_no(line: Mapping[str, Any]) -> str | None:
    return line["file_no"] if isinstance(line.get("file_no"), str) else None


def _entry(change: str, first: Mapping[str, Any], lines: list[int], quantity_before: Any, quantity_after: Any,
           file_no: Any) -> dict[str, Any]:
    """An entry of ``changes`` (see compare)."""
    return {"change": change, "key": key_fields(first), "lines": lines,
            "quantity_before": _num(quantity_before), "quantity_after": _num(quantity_after),
            "difference": _num(quantity_after - quantity_before), "file_no_before": file_no}


def _summary(before: list[Mapping[str, Any]], after: list[Mapping[str, Any]], counts: Mapping[str, int]) -> dict[str, Any]:
    quantity_before = sum((line.get("quantity") or 0) for line in before)
    quantity_after = sum((line.get("quantity") or 0) for line in after)
    return {"lines_before": len(before), "lines_after": len(after), **counts,
            "quantity_before": _num(quantity_before), "quantity_after": _num(quantity_after),
            "difference": _num(quantity_after - quantity_before)}


def compare(before: list[Mapping[str, Any]], after: list[Mapping[str, Any]]) -> dict[str, Any]:
    """What changed from the lines of the version sent last (``before``) to the lines of this upload (``after``).

    ``changes``: one entry per line that is not the same as before, in the order of ``after`` (then the removed
    ones, in the order of ``before``): {change: "changed" (another quantity) | "added" | "removed", key (the fields
    that tell the line apart), lines (its indexes in ``after``; [] when removed), quantity_before, quantity_after,
    difference, file_no_before}. Lines with the same key in one version count as one (quantities added up).
    ``carry``: per line of ``after``, what the same line had before ({file_no, delivery_date}), or None: the page
    gives it back to the line (the file number; Walmart: the delivery date worked out on the page).
    """
    old = _group(before)
    new = _group(after)
    changes: list[dict[str, Any]] = []
    counts = {"unchanged": 0, "changed": 0, "added": 0, "removed": 0}
    carry: list[dict[str, Any] | None] = [None] * len(after)
    for key, group in new.items():
        previous = old.get(key)
        if previous is None:
            counts["added"] += 1
            changes.append(_entry("added", group["first"], group["lines"], 0, group["quantity"], None))
            continue
        first = previous["first"]
        had = {"file_no": _file_no(first),
               "delivery_date": first.get("delivery_date") if "in_store_date" in first else None}
        if had["file_no"] or had["delivery_date"]:
            for index in group["lines"]:
                carry[index] = had
        if _num(previous["quantity"]) == _num(group["quantity"]):
            counts["unchanged"] += 1
        else:
            counts["changed"] += 1
            changes.append(_entry("changed", group["first"], group["lines"], previous["quantity"], group["quantity"],
                                  had["file_no"]))
    for key, group in old.items():
        if key not in new:
            counts["removed"] += 1
            changes.append(_entry("removed", group["first"], [], group["quantity"], 0, _file_no(group["first"])))
    return {"summary": _summary(before, after, counts), "changes": changes, "carry": carry}


def compare_two_steps(before: list[Mapping[str, Any]], after: list[Mapping[str, Any]]) -> dict[str, Any]:
    """``compare`` for a customer whose order comes in two steps (Kontoor): a line is told apart by its style, CRD and
    size, and there are two more kinds of change, each one entry per style and CRD:

    - "sized": the style had no size (one line, size null) and has them now. ``lines`` are its size lines, the
      quantities are those of the whole style. Its lines take over the file number the style had.
    - "coloured": the colour of the style is another one than before ({"colour_before", "colour_after"}, no quantities).
    """
    old, new = _group(before, size_key), _group(after, size_key)
    styles_before, styles_after = _group(before, style_date), _group(after, style_date)
    counts = {"unchanged": 0, "changed": 0, "added": 0, "removed": 0, "sized": 0, "coloured": 0}
    changes: list[dict[str, Any]] = []
    carry: list[dict[str, Any] | None] = [None] * len(after)

    def give(lines: list[int], file_no: str | None) -> None:
        for index in lines if file_no else ():
            carry[index] = {"file_no": file_no, "delivery_date": None}

    def has_sizes(lines: list[Mapping[str, Any]], group: Mapping[str, Any]) -> bool:
        return any(_text(lines[index].get("size")) for index in group["lines"])

    sized: set[tuple] = set()
    coloured: set[tuple] = set()
    for style, group in styles_after.items():
        previous = styles_before.get(style)
        if previous is None:
            continue
        first, was = group["first"], previous["first"]
        if _text(first.get("colour")) != _text(was.get("colour")):
            coloured.add(style)
        if has_sizes(after, group) and not has_sizes(before, previous):
            sized.add(style)
            give(group["lines"], _file_no(was))

    started: set[tuple] = set()
    for key, group in new.items():
        style, first = key[:2], group["first"]
        if style not in started:                     # the entries of the whole style, before those of its sizes
            started.add(style)
            whole = styles_after[style]
            pos = dict.fromkeys(str(after[index]["po"]) for index in whole["lines"] if after[index].get("po"))
            about = {name: value for name, value in first.items() if name not in ("po", "size", "size_group")}
            if style in coloured:
                counts["coloured"] += 1
                changes.append({**_entry("coloured", about, whole["lines"], 0, 0, _file_no(styles_before[style]["first"])),
                                "quantity_before": None, "quantity_after": None, "difference": None,
                                "colour_before": styles_before[style]["first"].get("colour"),
                                "colour_after": first.get("colour")})
            if style in sized:
                previous = styles_before[style]
                counts["sized"] += 1
                changes.append(_entry("sized", {"po": ", ".join(pos) or None, **about}, whole["lines"],
                                      previous["quantity"], whole["quantity"], _file_no(previous["first"])))
        if style in sized:
            continue
        previous = old.get(key)
        if previous is None:
            counts["added"] += 1
            changes.append(_entry("added", first, group["lines"], 0, group["quantity"], None))
            continue
        give(group["lines"], _file_no(previous["first"]))
        if _num(previous["quantity"]) != _num(group["quantity"]):
            counts["changed"] += 1
            changes.append(_entry("changed", first, group["lines"], previous["quantity"], group["quantity"],
                                  _file_no(previous["first"])))
        elif style not in coloured:
            counts["unchanged"] += 1
    for key, group in old.items():
        if key not in new and key[:2] not in sized:
            counts["removed"] += 1
            changes.append(_entry("removed", group["first"], [], group["quantity"], 0, _file_no(group["first"])))
    return {"summary": _summary(before, after, counts), "changes": changes, "carry": carry}


# --- the test store (the stand-in for Epicoms) -------------------------------------------------------------------

def _now() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def _when(text: Any) -> float:
    """An ISO time as a number, to tell which sales order was sent last (0 when it cannot be read)."""
    try:
        return datetime.fromisoformat(str(text)).timestamp()
    except (TypeError, ValueError, OverflowError, OSError):
        return 0.0


def store_error(store: Path, exc: BaseException, doing: str, customer: str | None = None) -> PortalError:
    """EPICOMS_ERROR (503): the test store cannot be read or written."""
    detail = " ".join(f"{type(exc).__name__}: {exc}".split())[:300]
    return PortalError("EPICOMS_ERROR", f"The Epicoms test store cannot be {doing} ({detail}).", 503,
                       f"Check that the portal server may write to {store} (SO_PORTAL_EPICOMS_STORE).", customer=customer)


class TestStore:
    """The stand-in for Epicoms until its APIs are given: the sales orders sent from the page, one folder each
    (<folder>/<customer>/<so id>/so.json + v1.json, v2.json, ...). Safe for the threads of one portal process: every
    read and write holds the lock (on Windows a file cannot be replaced while another thread reads it)."""

    __test__ = False                    # (not a pytest test class)

    def __init__(self, folder: Path) -> None:
        self.folder = Path(folder)
        self._lock = threading.RLock()

    def _customer_folder(self, customer: str) -> Path:
        return self.folder / customer

    def orders(self, customer: str) -> list[dict[str, Any]]:
        """Every sales order of the customer in the store (its so.json). One that cannot be read is left out."""
        with self._lock:
            return self._orders(customer)

    def _orders(self, customer: str) -> list[dict[str, Any]]:
        folder = self._customer_folder(customer)
        try:
            entries = sorted(folder.iterdir()) if folder.is_dir() else []
        except OSError as exc:
            raise store_error(self.folder, exc, "read", customer) from exc
        found: list[dict[str, Any]] = []
        for entry in entries:
            if not _SO_ID.match(entry.name) or not (entry / "so.json").is_file():
                continue
            try:
                order = _read_json(entry / "so.json")
                versions = order["versions"]
                if (order.get("so_id") != entry.name or not isinstance(versions, list) or not versions
                        or not all(isinstance(v, dict) and type(v.get("version")) is int for v in versions)):
                    raise ValueError("not a sales order")
            except (OSError, ValueError, KeyError, TypeError) as exc:
                log.warning("Epicoms test store: %s left out (%s)", entry / "so.json", exc)
                continue
            found.append(order)
        return found

    def find(self, customer: str, account: str | None, styles: set[tuple[str, str]]) -> dict[str, Any] | None:
        """The sales order these styles and orders belong to: of the same customer and account, the one that has
        the most of them in its last version (when equal: the one sent last). None when none has any of them."""
        best: dict[str, Any] | None = None
        best_score: tuple[int, float, int] = (0, 0.0, 0)
        for order in self.orders(customer):
            if order.get("account") != account:
                continue
            have = {tuple(item) for item in order.get("identity") or [] if isinstance(item, list) and len(item) == 2}
            shared = len(styles & have)
            # (sent in the same second: the higher number was made last)
            score = (shared, _when(order["versions"][-1].get("sent_at")), int(_SO_ID.match(order["so_id"]).group(1)))
            if shared and score > best_score:
                best, best_score = order, score
        return best

    def _last_report(self, customer: str, order: Mapping[str, Any]) -> dict[str, Any]:
        """The sales order's last version as it was sent, the page's whole JSON (``order``: from ``orders``, whose so_id
        is the name of its folder)."""
        last = order["versions"][-1]
        path = self._customer_folder(customer) / order["so_id"] / f"v{last['version']}.json"
        try:
            with self._lock:
                report = _read_json(path)["report"]
            if not isinstance(report["orders"], list):
                raise ValueError("its order lines are no list")
        except (OSError, ValueError, KeyError, TypeError) as exc:
            raise store_error(self.folder, exc, "read", customer) from exc
        return report

    def lines(self, customer: str, order: Mapping[str, Any]) -> list[dict[str, Any]]:
        """The order lines of the sales order's last version, as they were sent."""
        return [line for line in self._last_report(customer, order)["orders"] if isinstance(line, dict)]

    def last_reports(self, customer: str) -> list[tuple[str, int, dict[str, Any]]]:
        """(so_id, version, the page's JSON) of the last version of every sales order of the customer; the one sent last
        is at the end."""
        with self._lock:
            orders = sorted(self._orders(customer), key=lambda order: (_when(order["versions"][-1].get("sent_at")),
                                                                       int(_SO_ID.match(order["so_id"]).group(1))))
            return [(order["so_id"], int(order["versions"][-1]["version"]), self._last_report(customer, order))
                    for order in orders]

    def read_on(self, customer: str, report: Mapping[str, Any]) -> dict[str, Any] | None:
        """Two steps (Kontoor): the sales order this report is the next version of, None for a new one. It says so itself
        (``based_on``). VERSION_CONFLICT when that is not the version sent last: it lacks what was sent since."""
        based_on = _based_on(report.get("based_on"), customer)
        with self._lock:
            if based_on is None:
                sent = {so_id: (version, last) for so_id, version, last in self.last_reports(customer)}
                so_id = kontoor_so.find_order(report, {key: last for key, (_, last) in sent.items()})
                if so_id is None:
                    return None
                raise _read_again(f"This order was sent meanwhile: it is {so_id}, version {sent[so_id][0]}.", customer)
            so_id, version = based_on
            order = next((order for order in self._orders(customer) if order["so_id"] == so_id), None)
            if order is None:
                raise _read_again(f"This file was read on top of version {version} of {so_id}, which is no longer in the "
                                  "Epicoms test store (it was deleted?).", customer)
            last = int(order["versions"][-1]["version"])
            if last != version:
                raise _read_again(f"This file was read on top of version {version} of {so_id}, but version {last} was sent "
                                  f"since ({order['versions'][-1].get('sent_at')}).", customer)
            return order

    def last_sent(self, customer: str, account: str | None,
                  styles: set[tuple[str, str]]) -> tuple[dict[str, Any] | None, list[dict[str, Any]]]:
        """The sales order these styles and orders belong to (see ``find``) and the lines of its last version, read
        in one go (a send cannot come in between)."""
        with self._lock:
            order = self.find(customer, account, styles)
            return order, (self.lines(customer, order) if order else [])

    def last_read(self, customer: str,
                  report: Mapping[str, Any]) -> tuple[dict[str, Any] | None, list[dict[str, Any]]]:
        """``last_sent`` for a customer whose order comes in two steps (see ``read_on``)."""
        with self._lock:
            order = self.read_on(customer, report)
            return order, (self.lines(customer, order) if order else [])

    def send(self, customer: str, account: str | None, report: Mapping[str, Any], lines: list[dict[str, Any]],
             expected_so: str | None, expected_version: int) -> dict[str, Any]:
        """Save ``report`` as the next version of its sales order (a new sales order when none has its styles and
        orders). ``expected_so`` and ``expected_version`` are what the page was told by the check: when the store
        changed since (another upload of the same order was sent meanwhile), VERSION_CONFLICT (409)."""
        two_steps = CUSTOMERS[customer].two_steps
        styles = {style_date(line) for line in lines} if two_steps else identity(lines)
        with self._lock:
            order = self.read_on(customer, report) if two_steps else self.find(customer, account, styles)
            current = order["so_id"] if order else None
            last = order["versions"][-1] if order else None
            version = (int(last["version"]) if last else 0) + 1
            if current != expected_so or version != expected_version:
                raise _conflict(order, last, expected_so, expected_version, customer)
            sent_at = _now()
            quantity = _num(sum((line.get("quantity") or 0) for line in lines))
            file = report.get("file") if isinstance(report.get("file"), str) else None
            new = order is None
            try:
                if order is None:
                    order = {"so_id": self._new_id(customer), "customer": customer, "account": account,
                             "created_at": sent_at, "identity": [], "versions": []}
                entry = {"version": version, "sent_at": sent_at, "file": file, "lines": len(lines), "quantity": quantity}
                folder = self._customer_folder(customer) / order["so_id"]
                try:
                    _write_json(folder / f"v{version}.json", {"so_id": order["so_id"], "version": version,
                                                              "sent_at": sent_at, "customer": customer, "account": account,
                                                              "file": file, "lines": len(lines), "quantity": quantity,
                                                              "report": report})
                    order = {**order, "identity": sorted([list(item) for item in styles]),
                             "versions": [*order["versions"], entry]}
                    _write_json(folder / "so.json", order, indent=2)
                except BaseException:
                    if new:                     # no half-made sales order is left behind
                        (folder / f"v{version}.json").unlink(missing_ok=True)
                        try:
                            folder.rmdir()
                        except OSError:
                            pass
                    raise
            except (OSError, ValueError, TypeError) as exc:
                raise store_error(self.folder, exc, "written", customer) from exc
        return {"so_id": order["so_id"], **entry}

    def _new_id(self, customer: str) -> str:
        """TEST-DUNNES-0001, -0002, ...: the next number of the customer (called with the lock held)."""
        folder = self._customer_folder(customer)
        numbers = [int(m.group(1)) for entry in (folder.iterdir() if folder.is_dir() else [])
                   if (m := _SO_ID.match(entry.name))]
        return f"TEST-{re.sub(r'[^A-Z0-9]', '', customer.upper())}-{max(numbers, default=0) + 1:04d}"


def _conflict(order: Mapping[str, Any] | None, last: Mapping[str, Any] | None, expected_so: str | None,
              expected_version: int, customer: str) -> PortalError:
    """VERSION_CONFLICT (409): the store is not what the page was told (another send came first, or the store was
    cleared)."""
    if order is None:
        message = (f"{expected_so} is no longer in the Epicoms test store (it was deleted?), so this is a new sales "
                   "order (version 1).") if expected_so else (f"This upload cannot be version {expected_version}: "
                                                               "nothing of this order was sent yet.")
    elif expected_so is None or expected_so != order["so_id"]:
        message = (f"This order was sent meanwhile: it is {order['so_id']}, version {last['version']} (sent "
                   f"{last.get('sent_at')}), so this upload is version {int(last['version']) + 1}.")
    else:
        message = (f"Version {last['version']} of {order['so_id']} was sent meanwhile ({last.get('sent_at')}), so this "
                   f"upload is version {int(last['version']) + 1}, not {expected_version}.")
    return PortalError("VERSION_CONFLICT", message, 409, CHECK_HINT, customer=customer)


def _read_again(message: str, customer: str) -> PortalError:
    """VERSION_CONFLICT (409) of a report that was not read on top of the version sent last."""
    return PortalError("VERSION_CONFLICT", message, 409, READ_AGAIN_HINT, customer=customer)


# --- the two routes: reading the request, the answer ------------------------------------------------------------

def bad_request(message: str, customer: str | None = None) -> PortalError:
    return PortalError("BAD_REQUEST", message, 400, BODY_HINT, customer=customer)


def _customer(value: Any) -> str:
    """The customer id of the request: amazon, dunnes, ... (auto is not enough here)."""
    if value is not None and not isinstance(value, str):
        raise bad_request(f"'customer' must be a text: one of {', '.join(CUSTOMERS)}.")
    chosen = parse_customer(value)                     # INVALID_CUSTOMER
    if chosen is None:
        raise bad_request(f"Say which customer: 'customer' is one of {', '.join(CUSTOMERS)}.")
    return chosen


def _account(customer: str, value: Any) -> str | None:
    if value is not None and not isinstance(value, str):
        raise bad_request("'account' must be a text (Dockers: liverpool).", customer)
    return parse_account(CUSTOMERS[customer], value)   # BAD_REQUEST (Dockers only)


def _lines(value: Any, where: str, customer: str) -> list[dict[str, Any]]:
    """The order lines of the request, checked: a list of objects, each with a quantity that is a number."""
    if not isinstance(value, list):
        raise bad_request(f"'{where}' must be a list of order lines.", customer)
    if len(value) > MAX_LINES:
        raise bad_request(f"'{where}' has {len(value):,} lines; at most {MAX_LINES:,}.", customer)
    for index, line in enumerate(value):
        if not isinstance(line, dict):
            raise bad_request(f"{where}[{index}] is not an order line (an object).", customer)
        if not _is_quantity(line.get("quantity")):
            raise bad_request(f"{where}[{index}].quantity is not a number of units (from -{MAX_QUANTITY:,} to "
                              f"{MAX_QUANTITY:,}).", customer)
    return value


def _based_on(value: Any, customer: str) -> tuple[str, int] | None:
    """Two steps (Kontoor): the 'based_on' of a report, (so_id, version); None for a new order."""
    if value is None:
        return None
    if isinstance(value, dict) and isinstance(value.get("so_id"), str) and type(value.get("version")) is int:
        return value["so_id"], value["version"]
    raise PortalError("BAD_REQUEST", "'based_on' must be {\"so_id\", \"version\"} as /api/extract gave it, or null.", 400,
                      WHOLE_HINT, customer=customer)


def _is_quantity(value: Any) -> bool:
    """None (no quantity: 0), or a number that is finite and not absurdly large (sums must stay finite)."""
    if value is None:
        return True
    if isinstance(value, bool) or not isinstance(value, (int, float)):
        return False
    try:
        return math.isfinite(value) and abs(value) <= MAX_QUANTITY
    except OverflowError:                       # an int too large for a float
        return False


def check(store: TestStore, body: Any) -> dict[str, Any]:
    """POST /api/epicoms/check: the version this upload becomes when it is sent, and what changed since the version
    sent last. ``body``: {customer, account (Dockers), orders: the order lines (the page sends them with file_no)};
    Kontoor also {based_on, tab, title}, as its report has them."""
    if not isinstance(body, dict):
        raise bad_request("The request must be a JSON object.")
    customer = _customer(body.get("customer"))
    account = _account(customer, body.get("account"))
    lines = _lines(body.get("orders"), "orders", customer)
    two_steps = CUSTOMERS[customer].two_steps
    order, sent_lines = (store.last_read(customer, body) if two_steps else
                         store.last_sent(customer, account, identity(lines)))
    answer: dict[str, Any] = {"mode": MODE, "customer": customer, "account": account, "found": order is not None,
                              "so_id": None, "version": 1, "previous": None, "summary": None, "changes": [],
                              "carry": None}
    if order is None:
        return answer
    last = order["versions"][-1]
    result = (compare_two_steps if two_steps else compare)(sent_lines, lines)
    answer.update({"so_id": order["so_id"], "version": int(last["version"]) + 1,
                   "previous": {"version": last["version"], "sent_at": last.get("sent_at"), "file": last.get("file"),
                                "lines": last.get("lines"), "quantity": last.get("quantity")}, **result})
    return answer


def send(store: TestStore, body: Any) -> dict[str, Any]:
    """POST /api/epicoms/send: save the page's JSON as the next version of its sales order. ``body``: {so_id (null for
    a new one) and version, as the check said; report: the page's JSON (status PASS, the order lines)}."""
    if not isinstance(body, dict):
        raise bad_request("The request must be a JSON object.")
    report = body.get("report")
    if not isinstance(report, dict):
        raise bad_request("'report' must be the result as a JSON object (the page's JSON).")
    customer = _customer(report.get("customer"))
    account = _account(customer, report.get("account"))
    lines = _lines(report.get("orders"), "report.orders", customer)
    so_id = body.get("so_id")
    version = body.get("version")
    if so_id is not None and (not isinstance(so_id, str) or not so_id.strip()):
        raise bad_request("'so_id' must be the sales order the check named, or null for a new one.", customer)
    if isinstance(version, bool) or not isinstance(version, int) or version < 1:
        raise bad_request("'version' must be the version the check named (1, 2, ...).", customer)
    status = report.get("status")
    if status != "PASS":
        raise PortalError("NOT_SENDABLE", f"Only a PASS result can be sent to Epicoms; this one is "
                                          f"{status if isinstance(status, str) and status else 'not PASS'}.", 422,
                          "Fix the problems the page lists, then upload the file again.", customer=customer,
                          file=report.get("file") if isinstance(report.get("file"), str) else None)
    if not lines:
        raise PortalError("NOT_SENDABLE", "There are no order lines to send.", 422,
                          "Upload an order file with order lines.", customer=customer)
    if CUSTOMERS[customer].two_steps:             # the next file is read on top of this one: it must be whole
        try:
            kontoor_so.SalesOrder.from_report(report)
        except ValueError as exc:
            raise PortalError("BAD_REQUEST", f"This is no whole {CUSTOMERS[customer].name} result: {exc}.", 400, WHOLE_HINT,
                              customer=customer) from exc
    saved = store.send(customer, account, report, lines, so_id.strip() if isinstance(so_id, str) else None, version)
    return {"status": "SENT", "mode": MODE, "customer": customer, "account": account, **saved,
            "message": f"Sent as version {saved['version']} of {saved['so_id']}"
                       + (" (test mode: kept on the portal server until Epicoms is connected)." if MODE == "test" else ".")}
