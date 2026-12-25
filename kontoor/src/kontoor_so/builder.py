"""extract_orders: a Kontoor file, and the sales orders kept so far, to the JSON-ready report.

Kontoor's order comes in two steps. The master file (one tab per buying month) gives style, CRD and quantity: the sales
order, with every ``size`` null. The PO files come 30 to 60 days later, one by one, and fill the sizes of their styles.

- A PO is matched on **style and CRD**, never on the style alone (the same style is in "Sep Buy" and "Oct Buy", with
  another CRD) and never on the In-DC date (it differs between the files).
- The lines of a PO are kept under its PO number: the same PO again replaces them. The quantity of a size is the sum over
  the POs of its style and CRD, and that total takes the place of the master quantity.
- A colour typed by hand is never overwritten.
- What does not match is told (``not_used``), never guessed.
"""

from __future__ import annotations

from datetime import datetime, timezone
from typing import Any, Iterable, Mapping

from ._version import __version__
from .errors import InputFileError
from .excel import Source, Workbook, column_letter, header_key, open_workbook
from .master import read_master, tab_names
from .order import PO, Key, SalesOrder, SizeLine
from .po_file import POFile, is_po_file, read_po_file
from .rules import CHECK_FAILED, DEFAULT_EXCEPTIONS, PASS, Issue, clean_exceptions, count, some, style_key

SCHEMA_VERSION = "1"
MASTER, PO_KIND = "master", "po"
# not_used of a PO: why. The other reasons are those of the PO's tab (see po_file.py: TOTAL_DIFFERS, SIZE_UNKNOWN, ...).
# OTHER_ORDER needs nothing: the PO is in the order of another month already.
NO_MATCH, CRD_CHANGED, OTHER_ORDER = "NO_MATCH", "CRD_CHANGED", "OTHER_ORDER"


def file_kind(source: Source | Workbook, *, name: str | None = None) -> str | None:
    """"master" for a master file, "po" for a PO file, None for any other workbook. Never raises for a workbook that can
    be opened."""
    book = open_workbook(source, name=name)
    try:
        if tab_names(book):
            return MASTER
        return PO_KIND if is_po_file(book) else None
    except InputFileError:
        return None


def is_order_file(source: Source) -> bool:
    """True when the workbook is a Kontoor master file or PO file (by its headings and labels)."""
    try:
        return file_kind(source) is not None
    except InputFileError:
        return False


def extract_orders(source: Source, *, name: str | None = None, tab: str | None = None,
                   exceptions: Iterable[str] = DEFAULT_EXCEPTIONS,
                   saved: Mapping[str, Mapping[str, Any]] | None = None) -> dict[str, Any]:
    """Read a Kontoor file (a path, bytes or a binary file) and return the report of its sales order.

    ``tab``: the month tab of a master file ("Oct Buy"); TabError when it must be chosen. ``exceptions``: the styles
    whose colour is typed by hand. ``saved``: the sales orders so far, id -> the last report of each, the one sent last
    at the end. A PO file is put into the one it fits; a master file sent again keeps the sizes and the typed colours of
    its order. Raises InputFileError when the file cannot be read or is no Kontoor file; every other problem is in the
    report ("CHECK FAILED", or a warning)."""
    book = open_workbook(source, name=name)
    try:
        exceptions = clean_exceptions(exceptions)
        orders = {key: SalesOrder.from_report(report) for key, report in (saved or {}).items()}
        labels = {key: (f"{key} ('{report.get('tab')}')" if report.get("tab") else str(key))
                  for key, report in (saved or {}).items()}
        if tab_names(book):
            return _from_master(book, tab, exceptions, orders, saved or {})
        if is_po_file(book):
            return _from_po_file(read_po_file(book), exceptions, orders, labels, saved or {})
    finally:
        book.close()
    sheets = some(f"'{sheet}'" for sheet in book.sheet_names) or "none"
    raise InputFileError(f"'{book.name}' is neither the Kontoor master file (a tab per month with the headings Style, Buy "
                         f"Request Qty and Target CRD) nor a Kontoor PO file (tabs with a 'PO : ' line). Sheets: {sheets}.")


def find_order(report: Mapping[str, Any], saved: Mapping[str, Mapping[str, Any]]) -> str | None:
    """The sales order of ``saved`` (id -> its last report) that a month tab was sent as before; None: it is a new one.

    The same order is of the same month tab and has at least one of its styles with the same CRD; under another tab name
    (it was renamed) it must have half of them, as two months may share a style and CRD. The same tab under the same title
    ("Carryover Buy - Oct (Season: Sum 27)") is the same order even when every CRD was moved. ``report``: the report of a
    master file (its "tab", "title" and "orders" are used)."""
    mine = _keys(report)
    scores: dict[str, tuple[int, ...]] = {}
    for key, other in saved.items():
        theirs = _keys(other)
        shared = len(mine & theirs)
        styles = len({style for style, _ in mine} & {style for style, _ in theirs})
        same_tab = header_key(report.get("tab")) == header_key(other.get("tab"))
        same_title = bool(header_key(report.get("title"))) and header_key(report.get("title")) == header_key(other.get("title"))
        if shared and (same_tab or 2 * shared >= min(len(mine), len(theirs))) or styles and same_tab and same_title:
            scores[key] = (shared, same_tab, styles)
    return _best(scores)


def _keys(report: Mapping[str, Any]) -> set[Key]:
    return {(style_key(line.get("style")), str(line.get("delivery_date") or "")) for line in report.get("orders") or ()
            if isinstance(line, Mapping)}


# --- step 1: the master file ------------------------------------------------------------------------

def _from_master(book: Workbook, wanted: str | None, exceptions: list[str], orders: dict[str, SalesOrder],
                 saved: Mapping[str, Mapping[str, Any]]) -> dict[str, Any]:
    tab, order = read_master(book, tab=wanted, exceptions=exceptions)
    before = find_order({"tab": tab.name, "title": tab.title, "orders": order.lines(())[0]}, saved)
    not_used: list[dict[str, Any]] = []
    kept = 0
    if before is not None:                                       # the master again: the sizes sent before are kept
        last = orders[before]
        had = {row.key: row.colour for row in last.rows}
        typed: dict[str, set[str]] = {}                          # style -> its colours: a style whose CRD was moved
        for row in last.rows:
            if row.colour:
                typed.setdefault(row.key[0], set()).add(row.colour)
        for row in order.rows:
            same_style = typed.get(row.key[0], set())
            row.colour = had[row.key] if row.key in had else next(iter(same_style)) if len(same_style) == 1 else None
        for po in last.pos.values():
            lines = [line for line in po.lines if order.row_of(line)]
            gone = [line for line in po.lines if not order.row_of(line)]
            if lines:
                order.pos[po.number] = PO(po.number, po.file, lines)
                kept += 1
            not_used += [_not_used(po.number, None, line.style, line.delivery_date, quantity, NO_MATCH,
                                   f"it was used before, but this master file has {_has(order, line, tab.name)}. Its sizes "
                                   "are no longer in the order") for line, quantity in _by_style(gone)]
    notes = _colour_notes(order, exceptions)
    head = f"{count(len(order.rows), 'style')}, {tab.quantity:,} pcs in '{tab.name}'{_crds(order)}. "
    if kept:
        head += f"The sizes of {count(kept, 'PO')} sent before are kept. "
    elif order.rows:
        head += "No sizes yet: they come with the PO files. "
    source = {"kind": MASTER, "sheet": tab.name, "title": tab.title, "header_row": tab.header_row,
              "rows": len(tab.data_rows),
              "columns": {name: {"header": tab.headings[name], "column": column_letter(column)}
                          for name, column in tab.columns.items()}}
    validation = {"note": "The quantity of the styles must equal the grand total under them (when the tab has one).",
                  "file_quantity": tab.total[1] if tab.total else None, "order_quantity": tab.quantity, "failures": []}
    return _report(book.name, MASTER, tab.name, tab.title, order, exceptions, head + notes, tab.errors, tab.warnings,
                   not_used, before, source, validation)


# --- step 2: a PO file ------------------------------------------------------------------------------

def _from_po_file(file: POFile, exceptions: list[str], orders: dict[str, SalesOrder], labels: dict[str, str],
                  saved: Mapping[str, Mapping[str, Any]]) -> dict[str, Any]:
    pos = file.usable()
    target = _best({key: _fit(order, pos) for key, order in orders.items()})
    warnings = _file_warnings(file)
    problems = [_not_used(tab.number, tab.sheet, ", ".join(tab.styles) or None, tab.crd.isoformat() if tab.crd else None,
                          tab.total if tab.total is not None else tab.quantity, *tab.problem)
                for tab in file.tabs if tab.problem is not None and tab.problem[0] != "PO_COPY"]
    source = {"kind": PO_KIND, "tabs": len(file.tabs), "skipped_sheets": file.skipped,
              "columns": {name: {"header": header, "column": None} for name, header in (
                  ("size", "Size"), ("dimension", "Dimension"), ("quantity", "Current Quantity"),
                  ("delivery_date", "Del. Date Exception"))}}
    if target is None:
        return _no_order(file, pos, exceptions, problems, warnings, source, bool(orders))
    order, last = orders[target], saved[target]
    tab = str(last.get("tab") or target)
    others = {key: other for key, other in orders.items() if key != target}
    sheets = {tab_.number: tab_.sheet for tab_ in file.tabs if tab_.problem is None}
    used, not_used = _apply(order, pos, sheets, tab, others, labels)
    not_used = problems + not_used
    errors: list[Issue] = []
    filled = {order.row_of(line).key for po in used for line in po.lines}
    used_quantity = sum(po.quantity for po in used)
    if not used:
        errors.append(Issue("NO_PO_USED", f"None of the {count(len(file.tabs), 'PO')} could be used, so nothing changed: "
                                          "see the list of POs that are not used."))
        head = "No sizes were filled in. "
    else:
        head = (f"{count(len(used), 'PO')} filled in the sizes of {count(len(filled), 'style')} of '{tab}' "
                f"({used_quantity:,} pcs). ")
    by_hand = list(dict.fromkeys(item["po"] for item in not_used if item["reason"] != OTHER_ORDER))
    if by_hand and used:
        warnings.insert(0, Issue("POS_NOT_USED", f"{count(len(by_hand), 'PO')} of this file {'is' if len(by_hand) == 1 else 'are'} "
                                 f"not used ({some(by_hand)}): check by hand, see the list of POs that are not used."))
    # the check: every piece of the file is in the order or in the list of what is not used
    file_quantity = sum(tab_.total if tab_.total is not None else tab_.quantity for tab_ in file.tabs
                        if tab_.problem is None or tab_.problem[0] != "PO_COPY")
    left = sum(item["quantity"] for item in not_used)
    failures = []
    if used_quantity + left != file_quantity:
        failures.append(Issue("FILE_TOTAL", f"The POs that are used hold {used_quantity:,} pcs and the others {left:,}, but "
                                            f"the file has {file_quantity:,}."))
    validation = {"note": "The sizes of every PO must add up to its 'Total for PO'. Every PO of the file is in the order or in "
                          "'not_used'.",
                  "file_quantity": file_quantity, "order_quantity": used_quantity, "not_used_quantity": left,
                  "failures": [failure.to_dict() for failure in failures]}
    return _report(file.name, PO_KIND, last.get("tab"), last.get("title"), order, exceptions,
                   head + _progress(order, exceptions) + _colour_notes(order, exceptions), errors, warnings, not_used, target,
                   source, validation, failures)


def _fit(order: SalesOrder, pos: list[PO]) -> tuple[int, int, int]:
    """How well a PO file fits a sales order: (style + CRD groups it would fill in anew or change, groups that match, POs
    that are in it already). A file that covers two months goes to one of them first; once that one is sent, the same file
    goes to the other."""
    new = match = known = 0
    for po in pos:
        before = order.pos.get(po.number)
        known += before is not None
        for line, _ in _by_style(po.lines):
            if order.row_of(line) is None:
                continue
            match += 1
            new += before is None or _content(before.lines, line.key) != _content(po.lines, line.key)
    return (new, match, known) if match or known else (0, 0, 0)


def _apply(order: SalesOrder, pos: list[PO], sheets: dict[str, str], tab: str, others: dict[str, SalesOrder],
           labels: dict[str, str]) -> tuple[list[PO], list[dict[str, Any]]]:
    """Put the POs into the order (it is changed): (what was used of each, what was not)."""
    used: list[PO] = []
    not_used: list[dict[str, Any]] = []
    for po in pos:
        before = order.pos.get(po.number)
        elsewhere = {key: other.pos[po.number] for key, other in others.items() if po.number in other.pos}
        lines: list[SizeLine] = []
        keep: list[SizeLine] = []
        for style, dates in po.crds().items():
            mine = [line for line in po.lines if line.key[0] == style]
            had = before.crds().get(style) if before else None
            if had and had != dates:                              # the CRD of a PO that is in the order has changed
                keep += [line for line in before.lines if line.key[0] == style]
                not_used += [_not_used(po.number, sheets.get(po.number), line.style, line.delivery_date, quantity,
                                       CRD_CHANGED, f"it was used before with CRD {some(sorted(had))} and now has "
                                       f"{line.delivery_date}. The sizes used before are kept")
                             for line, quantity in _by_style(mine)]
                continue
            moved = next(((key, other.crds()[style]) for key, other in elsewhere.items()
                          if other.crds().get(style) and other.crds()[style] != dates), None)
            for line, quantity in _by_style(mine):
                if moved is not None:
                    not_used.append(_not_used(po.number, sheets.get(po.number), line.style, line.delivery_date, quantity,
                                              CRD_CHANGED, f"it is in {labels[moved[0]]} with CRD {some(sorted(moved[1]))} and "
                                                           f"now has {line.delivery_date}"))
                elif order.row_of(line) is None:
                    there = [labels[key] for key, other in elsewhere.items()
                             if _content(other.lines, line.key) == _content(po.lines, line.key)]
                    fits = [labels[key] for key, other in others.items() if other.row_of(line) is not None]
                    why = (f"it is in {some(there)} already" if there else
                           f"it fits {some(fits)}: send this order, then upload the file again" if fits else
                           f"'{tab}' has {_has(order, line, None)}")
                    not_used.append(_not_used(po.number, sheets.get(po.number), line.style, line.delivery_date, quantity,
                                              OTHER_ORDER if there else NO_MATCH, why))
                else:
                    lines += [item for item in mine if item.key == line.key]
        if lines:
            used.append(PO(po.number, po.file, lines))
            order.pos.pop(po.number, None)                       # the same PO again: its lines are replaced
            order.pos[po.number] = PO(po.number, po.file, keep + lines)
    return used, not_used


def _no_order(file: POFile, pos: list[PO], exceptions: list[str], problems: list[dict[str, Any]], warnings: list[Issue],
              source: dict[str, Any], any_order: bool) -> dict[str, Any]:
    """A PO file that fits no sales order: its own lines are shown, and nothing can be sent."""
    by_hand = {style_key(style) for style in exceptions}
    lines = [{"po": po.number, "style": line.style, "master_style": None,
              "colour": None if line.key[0] in by_hand else line.style, "size": line.size, "size_group": line.size_group,
              "delivery_date": line.delivery_date, "quantity": line.quantity} for po in pos for line in po.lines]
    if pos:
        why = ("None of its POs has the style and CRD of an order that was sent" if any_order else
               "No Kontoor order was sent yet")
        error = Issue("NO_MASTER", f"{why}. The sizes go into the order of a master file: upload the master file, choose its "
                                   "month and send it, then upload this PO file again.")
    else:
        error = Issue("NO_PO_USED", f"None of the {count(len(file.tabs), 'PO')} can be used: see the list of POs that are not "
                                    "used.")
    quantity = sum(po.quantity for po in pos)
    message = (f"{count(len(pos), 'PO')}, {quantity:,} pcs, read from the file, but there is no order to put the sizes in. ")
    return _json(file.name, PO_KIND, None, None, lines, [], [], problems, None, message, [error], warnings, source,
                 {"note": "The sizes of every PO must add up to its 'Total for PO'.", "file_quantity": quantity,
                  "order_quantity": quantity, "failures": []}, [],
                 {"lines": len(lines), "quantity": quantity, "styles": len({line["style"] for line in lines}),
                  "pos": len(pos), "delivery_dates": len({line["delivery_date"] for line in lines})})


# --- the report -------------------------------------------------------------------------------------

def _report(file: str, kind: str, tab: str | None, title: str | None, order: SalesOrder, exceptions: list[str], message: str,
            errors: list[Issue], warnings: list[Issue], not_used: list[dict[str, Any]], based_on: str | None,
            source: dict[str, Any], validation: dict[str, Any], failures: Iterable[Issue] = ()) -> dict[str, Any]:
    lines, styles = order.lines(exceptions)
    sized = [style for style in styles if style["sizes"]]
    totals = {"lines": len(lines), "quantity": sum(line["quantity"] for line in lines), "styles": len(styles),
              "sized_styles": len(sized), "unsized_styles": len(styles) - len(sized), "pos": len(order.pos),
              "delivery_dates": len({line["delivery_date"] for line in lines}),
              "master_quantity": sum(style["master_quantity"] for style in styles),
              "difference": sum(style["difference"] for style in styles)}
    return _json(file, kind, tab, title, lines, styles, [po.to_dict() for po in order.pos.values()], not_used, based_on,
                 message, errors, warnings, source, validation, list(failures), totals)


def _json(file: str, kind: str, tab: str | None, title: str | None, lines: list[dict[str, Any]], styles: list[dict[str, Any]],
          pos: list[dict[str, Any]], not_used: list[dict[str, Any]], based_on: str | None, message: str, errors: list[Issue],
          warnings: list[Issue], source: dict[str, Any], validation: dict[str, Any], failures: list[Issue],
          totals: dict[str, Any]) -> dict[str, Any]:
    problems = len(errors) + len(failures)
    tail = f"{problems} error(s), see errors." if problems else f"No errors ({len(warnings)} warning(s))."
    return {
        "status": CHECK_FAILED if problems else PASS, "message": message + tail, "file": file,
        "kind": kind, "tab": tab, "title": title, "based_on": based_on,
        "orders": lines, "totals": totals, "styles": styles, "pos": pos, "not_used": not_used,
        "validation": validation, "errors": [e.to_dict() for e in errors], "warnings": [w.to_dict() for w in warnings],
        "source": source, "schema_version": SCHEMA_VERSION, "tool": f"kontoor-so {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }


def _best(scores: Mapping[str, tuple[int, ...]]) -> str | None:
    """The id with the highest score; of equals the last one (it was sent last). None when every score is 0."""
    best = None
    for key, score in scores.items():
        if any(score) and (best is None or score >= scores[best]):
            best = key
    return best


def _by_style(lines: Iterable[SizeLine]) -> list[tuple[SizeLine, int]]:
    """A line of each style + CRD, and the quantity of them all."""
    groups: dict[Key, tuple[SizeLine, int]] = {}
    for line in lines:
        first, quantity = groups.get(line.key, (line, 0))
        groups[line.key] = (first, quantity + line.quantity)
    return list(groups.values())


def _content(lines: Iterable[SizeLine], key: Key) -> list[tuple]:
    return sorted((line.size_group or "", line.size, line.quantity) for line in lines if line.key == key)


def _not_used(po: str, sheet: str | None, style: str | None, crd: str | None, quantity: int, reason: str,
              message: str) -> dict[str, Any]:
    return {"po": po, "sheet": sheet, "style": style, "delivery_date": crd, "quantity": quantity, "reason": reason,
            "message": message[:1].upper() + message[1:] + "."}


def _has(order: SalesOrder, line: SizeLine, tab: str | None) -> str:
    """What the order has of this line's style: 'no style X', or 'style X with CRD ..., not ...'."""
    dates = order.dates_of(line.style)
    where = f" in '{tab}'" if tab else ""
    if not dates:
        return f"no style {line.style}{where}"
    return f"style {line.style} with CRD {some(dates)}{where}, not {line.delivery_date}"


def _file_warnings(file: POFile) -> list[Issue]:
    warnings = [Issue("PO_COPY", f"PO {tab.number}: {tab.problem[1]}.", tab.sheet, tab.row) for tab in file.tabs
                if tab.problem is not None and tab.problem[0] == "PO_COPY"]
    missing = file.missing()
    if missing:
        warnings.append(Issue("PO_WITHOUT_TAB", f"The export lists {count(len(file.listed), 'PO')}, but {len(missing)} "
                              f"{'has' if len(missing) == 1 else 'have'} no tab in the file: {some(missing)}."))
    return warnings


def _crds(order: SalesOrder) -> str:
    dates = sorted({row.delivery_date for row in order.rows if row.delivery_date})
    return "" if not dates else (f"; CRD {dates[0]}" if len(dates) == 1 else f"; {len(dates)} CRDs, {dates[0]} to {dates[-1]}")


def _progress(order: SalesOrder, exceptions: list[str]) -> str:
    """'23 of 36 styles still have no size. The order is 215,000 pcs, +5,600 against the master (2 styles differ). '"""
    _, styles = order.lines(exceptions)
    without = sum(1 for style in styles if not style["sizes"])
    total, difference = (sum(style[name] for style in styles) for name in ("quantity", "difference"))
    differ = sum(1 for style in styles if style["difference"])
    still = (f"{without} of {count(len(styles), 'style')} still {'has' if without == 1 else 'have'} no size. " if without else
             f"All {count(len(styles), 'style')} have their sizes. ")
    return still + f"The order is {total:,} pcs" + (
        f", {difference:+,} against the master ({count(differ, 'style')} differ{'s' if differ == 1 else ''}). " if differ else
        ", as in the master. ")


def _colour_notes(order: SalesOrder, exceptions: list[str]) -> str:
    """'11 exception styles still need a colour. '"""
    by_hand = {style_key(style) for style in exceptions}
    open_ = sum(1 for row in order.rows if style_key(row.style) in by_hand and not row.colour)
    return f"{count(open_, 'exception style')} still need{'s' if open_ == 1 else ''} a colour. " if open_ else ""
