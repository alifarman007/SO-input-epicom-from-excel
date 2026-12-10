"""AEX workbook -> order lines {source, style, colour, size, delivery_date, quantity}, checks, report."""

from __future__ import annotations

import os
import re
from collections import defaultdict
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, BinaryIO, Union

from ._version import __version__
from .aex import ITEM_INFO, ONLINE_SUMMARY, PACK_IS_SHEET, STORE_LIST, STORE_SUMMARY, Extraction, Issue, extract, text
from .allocate import clean, initial_set_lots, repl_lots, summary_item
from .errors import InputFileError

Source = Union[str, "os.PathLike[str]", bytes, bytearray, BinaryIO]

SCHEMA_VERSION = "1"
PASS, FAIL, CHECK_FAILED, NOT_CHECKED = "PASS", "FAIL", "CHECK FAILED", "NOT CHECKED"
SOURCE_RANK = {"STORE_IS": 0, "STORE_REPL": 1, "ONLINE_REPL": 2}
LABELS = {"STORE_IS": "Store IS", "STORE_REPL": "Store REPL", "ONLINE_REPL": "Online REPL"}
ALL = "*"   # a Type table without dates: compared per source

CHECKS = {
    "a": "Initial Set: order units = Total Units on Pack Details - IS",
    "b": "Initial Set packs: Ratio adds up to Pack Qty, Pack Qty x Total Packs = Total Units, "
         "Store List packs = Total Packs",
    "c": "REPL: order units = Repl Quantity on the Store / Online REPL sheets",
    "d": "REPL tables: Vendor Pack x # Of Vendor Packs = Repl Quantity, lines add up to the 'Total for' row",
    "e": "Units per type and in-store date = the Type table of the Store Summary / Online Summary",
    "f": "Online Summary Total Units = Pack Details - Online REPL, per item",
    "g": "Every style / colour / size is on the Item Info sheet",
}
_TYPE_SOURCES = {STORE_SUMMARY: {"IS": "STORE_IS", "REP": "STORE_REPL", "REPL": "STORE_REPL"},
                 ONLINE_SUMMARY: {"REP": "ONLINE_REPL", "REPL": "ONLINE_REPL"}}


def read_source(source: Source, name: str | None = None) -> tuple[str, bytes]:
    if isinstance(source, (bytes, bytearray)):
        return name or "upload.xlsx", bytes(source)
    if isinstance(source, (str, os.PathLike)):
        path = Path(source)
        if not path.is_file():
            raise InputFileError(f"File not found: {path}")
        return name or path.name, path.read_bytes()
    return name or Path(str(getattr(source, "name", "") or "upload.xlsx")).name, source.read()


def extract_orders(source: Source, *, name: str | None = None) -> dict[str, Any]:
    """Read a Walmart AEX workbook (path, bytes or binary file) and return the report.

    ``name`` is the file name shown in the report (useful for uploaded bytes).
    Raises :class:`InputFileError` when the file cannot be read at all; every other problem is
    reported inside the result (``status`` is then ``"CHECK FAILED"``).
    """
    file_name, content = read_source(source, name)
    try:
        extraction = extract(content)
    except InputFileError as exc:
        raise InputFileError(f"Cannot read '{file_name}': {exc}") from exc
    return build_report(file_name, extraction)


# --- sizes -----------------------------------------------------------------------------------

def size_key(size: str) -> tuple[int, float, str]:
    """XS(4/5) < S(6/7) < M(8) < L(10/12) < XL(14/16) < XXL(18); 0X < 1X; numbers by value."""
    token = size.upper().replace(" ", "")
    prefix = token.split("(", 1)[0]
    order = {"XXS": 0, "XS": 1, "S": 2, "M": 3, "L": 4, "XL": 5, "XXL": 6, "XXXL": 7}
    if prefix in order:
        return 0, order[prefix], token
    if prefix.endswith("XL") and prefix[:-2].isdigit():
        return 0, 4 + int(prefix[:-2]), token
    if prefix.endswith("X") and prefix[:-1].isdigit():
        return 1, int(prefix[:-1]), token
    number = re.match(r"\d+(?:\.\d+)?", token)
    if number:
        return 2, float(number.group()), token
    return 3, 0, token


def _size_core(size: str) -> str:
    """'LP(10/12) PLUS' and 'L(10/12) PLUS' -> '(10/12)PLUS': two spellings of one size."""
    compact = size.replace(" ", "")
    start = compact.find("(")
    return compact[start:] if start > 0 else compact


def _item_info_sizes(lines: dict[tuple, int], ex: Extraction, warnings: list[Issue]) -> dict[tuple, int]:
    """Write each size as Item Info does when the AEX spells it another way (the IS sheet has
    'LP(10/12) Plus' where Item Info and the Online REPL have 'L(10/12) Plus')."""
    listed: dict[tuple[str, str], set[str]] = defaultdict(set)
    for item in ex.item_info or []:
        listed[(clean(item.style), clean(item.colour))].add(clean(item.size))
    out: dict[tuple, int] = defaultdict(int)
    renamed: dict[tuple[str, str], list] = defaultdict(lambda: [set(), 0])
    spellings: dict[tuple[str, str, str], set[str]] = defaultdict(set)
    for (source, day, style, colour, size), quantity in lines.items():
        sizes = listed.get((style, colour))
        if sizes and size not in sizes:
            same = [s for s in sizes if _size_core(s) == _size_core(size)]
            if len(same) == 1:
                renamed[(size, same[0])][0].add(style)
                renamed[(size, same[0])][1] += quantity
                size = same[0]
        spellings[(style, colour, _size_core(size))].add(size)
        out[(source, day, style, colour, size)] += quantity
    for (old, new), (styles, units) in renamed.items():
        warnings.append(Issue("SIZE_RENAMED", f"Size {old} is written {new} on Item Info; {new} was used "
                              f"({len(styles)} style{'s' if len(styles) != 1 else ''}: {', '.join(sorted(styles))}; "
                              f"{units:,} units).", ITEM_INFO, units))
    for (style, colour, _), names in spellings.items():
        if len(names) > 1:
            warnings.append(Issue("SIZE_SPELLING", f"{style} / {colour}: one size is written {len(names)} ways "
                                  f"({', '.join(sorted(names))}); they are separate order lines.", None))
    return out


# --- checks ----------------------------------------------------------------------------------

def _check(letter: str, failures: list[dict[str, Any]], status: str | None = None, **details) -> dict[str, Any]:
    return {"check": letter, "name": CHECKS[letter], "status": status or (FAIL if failures else PASS), **details,
            "failures": failures}


def _failure(letter: str, message: str, expected: Any = None, found: Any = None, **where) -> dict[str, Any]:
    return {"check": letter, **where, "expected": expected, "found": found, "message": message}


def _check_a(ex: Extraction, units: dict[str, int]) -> dict[str, Any]:
    expected, found = sum(t.total_units or 0 for t in ex.is_tables), units.get("STORE_IS", 0)
    failures = [_failure("a", f"Pack Details - IS row {t.row} (pack {t.pack_name}): no Total Units.", sheet=PACK_IS_SHEET)
                for t in ex.is_tables if t.total_units is None]
    if expected != found:
        failures.append(_failure("a", f"Initial Set: Pack Details - IS gives {expected:,} units, the orders have "
                                 f"{found:,}.", expected, found, sheet=PACK_IS_SHEET))
    return _check("a", failures, expected=expected, found=found)


def _check_b(ex: Extraction) -> dict[str, Any]:
    store_packs: dict[str, int] = defaultdict(int)
    for store in ex.store_list:
        for name, count in store.packs.items():
            store_packs[clean(name)] += count
    failures, failed = [], set()
    for t in ex.is_tables:
        units = t.pack_qty * t.total_packs if None not in (t.pack_qty, t.total_packs) else None
        rules = (("Ratio adds up to Pack Qty", t.pack_qty, sum(line.ratio or 0 for line in t.lines)),
                 ("Pack Qty x Total Packs = Total Units", t.total_units, units),
                 ("Store List packs = Total Packs", t.total_packs, store_packs.get(clean(t.pack_name), 0)))
        for rule, expected, found in rules:
            if expected is None or expected != found:
                failed.add(t.index)
                failures.append(_failure("b", f"Pack {t.pack_name} (Pack Details - IS row {t.row}): {rule} - expected "
                                         f"{expected}, found {found}.", expected, found, sheet=PACK_IS_SHEET,
                                         pack=t.pack_name, rule=rule))
    return _check("b", failures, packs_checked=len(ex.is_tables), packs_failed=len(failed))


def _check_c(ex: Extraction, units: dict[str, int]) -> dict[str, Any]:
    expected: dict[str, int] = defaultdict(int)
    for t in ex.repl_tables:
        expected[t.source] += t.quantity
    sources = [s for s in ("STORE_REPL", "ONLINE_REPL") if s in expected or units.get(s)]
    found = {s: units.get(s, 0) for s in sources}
    failures = [_failure("c", f"{LABELS[s]}: the REPL tables give {expected.get(s, 0):,} units, the orders have "
                         f"{found[s]:,}.", expected.get(s, 0), found[s], source=s)
                for s in sources if expected.get(s, 0) != found[s]]
    return _check("c", failures, expected={s: expected.get(s, 0) for s in sources}, found=found)


def _check_d(ex: Extraction, warnings: list[Issue]) -> dict[str, Any]:
    failures, lines = [], 0
    for t in ex.repl_tables:
        where = f"{t.sheet} table {t.index} (REPL Date {t.repl_date or text(t.raw_date)}, row {t.row})"
        if t.total_row is None:
            warnings.append(Issue("NO_TOTAL_ROW", f"{where} has no 'Total for' row; its total was not checked.",
                                  t.sheet))
        else:
            for what, stated, found in (("Repl Quantity", t.stated_qty, t.quantity),
                                        ("# Of Vendor Packs", t.stated_packs, t.vendor_packs)):
                if stated != found:
                    failures.append(_failure("d", f"{where}: the 'Total for' row (row {t.total_row}) says {what} "
                                             f"{stated}, the lines add up to {found:,}.", stated, found, sheet=t.sheet,
                                             row=t.total_row))
        for line in t.lines:
            lines += 1
            if None not in (line.vendor_pack, line.vendor_packs, line.repl_qty):
                product = line.vendor_pack * line.vendor_packs
                if product != line.repl_qty:
                    failures.append(_failure("d", f"{t.sheet} row {line.row} ({line.style} / {line.colour} / "
                                             f"{line.size}): Vendor Pack {line.vendor_pack} x # Of Vendor Packs "
                                             f"{line.vendor_packs} = {product:,}, but Repl Quantity is "
                                             f"{line.repl_qty:,}.", line.repl_qty, product, sheet=t.sheet, row=line.row))
    return _check("d", failures, tables_checked=len(ex.repl_tables), lines_checked=lines)


def _check_e(ex: Extraction, orders: list[dict[str, Any]], warnings: list[Issue]) -> dict[str, Any]:
    if not ex.type_tables:
        return _check("e", [], NOT_CHECKED, rows_checked=0)
    failures, checked = [], 0
    for table in ex.type_tables:
        mapping = _TYPE_SOURCES[table.sheet]
        expected: dict[tuple, int] = defaultdict(int)
        for row in table.rows:
            source = mapping.get(row.type)
            if source is None:
                warnings.append(Issue("UNKNOWN_TYPE", f"{table.sheet} row {row.row}: type {row.type!r} ({row.units:,} "
                                      "units) is not IS or REP; it was not compared.", table.sheet, row.units))
                continue
            expected[(source, row.in_store if table.dated else ALL)] += row.units
        found: dict[tuple, int] = defaultdict(int)
        for o in orders:
            if o["source"] in mapping.values():
                found[(o["source"], o["delivery_date"] if table.dated else ALL)] += o["quantity"]
        for key in sorted(expected.keys() | found.keys(), key=lambda k: (SOURCE_RANK[k[0]], k[1] or "")):
            checked += 1
            if expected.get(key, 0) != found.get(key, 0):
                when = "" if key[1] == ALL else f" {key[1] or 'without a delivery date'}"
                failures.append(_failure("e", f"{table.sheet}: {LABELS[key[0]]}{when} - the Type table says "
                                         f"{expected.get(key, 0):,} units, the orders have {found.get(key, 0):,}.",
                                         expected.get(key, 0), found.get(key, 0), sheet=table.sheet, source=key[0],
                                         delivery_date=None if key[1] == ALL else key[1]))
    return _check("e", failures, rows_checked=checked)


def _check_f(ex: Extraction, orders: list[dict[str, Any]]) -> dict[str, Any]:
    if not ex.online_items:
        return _check("f", [], NOT_CHECKED, items_checked=0)
    totals = {(clean(i.style), clean(i.colour)): i.total_units for i in ex.online_items}
    found: dict[tuple[str, str], int] = defaultdict(int)
    for o in orders:
        if o["source"] == "ONLINE_REPL":
            found[summary_item((o["style"], o["colour"]), totals)] += o["quantity"]
    failures = []
    for item in [*totals, *(k for k in found if k not in totals)]:
        expected, got = totals.get(item), found.get(item, 0)
        if item not in totals:
            failures.append(_failure("f", f"{item[0]} / {item[1]}: {got:,} Online REPL units, but the item is not on "
                                     "the Online Summary.", None, got, sheet=ONLINE_SUMMARY, style=item[0],
                                     colour=item[1]))
        elif expected != got:
            failures.append(_failure("f", f"{item[0]} / {item[1]}: Online Summary Total Units {expected}, Pack "
                                     f"Details - Online REPL gives {got:,}.", expected, got, sheet=ONLINE_SUMMARY,
                                     style=item[0], colour=item[1]))
    return _check("f", failures, items_checked=len(totals))


def _check_g(ex: Extraction, orders: list[dict[str, Any]]) -> dict[str, Any]:
    if ex.item_info is None:
        return _check("g", [], NOT_CHECKED, lines_checked=0)
    listed = {(clean(i.style), clean(i.colour), clean(i.size)) for i in ex.item_info}
    missing: dict[tuple[str, str, str], int] = defaultdict(int)
    for o in orders:
        if (o["style"], o["colour"], o["size"]) not in listed:
            missing[(o["style"], o["colour"], o["size"])] += o["quantity"]
    failures = [_failure("g", f"{style} / {colour} / size {size} ({units:,} units) is not on Item Info.",
                         "listed on Item Info", f"{style} / {colour} / {size}", sheet=ITEM_INFO, style=style,
                         colour=colour, size=size)
                for (style, colour, size), units in missing.items()]
    return _check("g", failures, lines_checked=len(orders))


# --- report ----------------------------------------------------------------------------------

def build_report(file_name: str, ex: Extraction) -> dict[str, Any]:
    errors, warnings = list(ex.errors), list(ex.warnings)
    if ex.is_tables and not ex.store_list:
        errors.append(Issue("STORE_LIST_MISSING", "No Store List rows, so no Initial Set pack can be given to a "
                            "cluster; the Initial Set units are not in the orders.", STORE_LIST,
                            sum(t.total_units or 0 for t in ex.is_tables)))
    lots = initial_set_lots(ex, errors, warnings) + repl_lots(ex, errors)

    raw: dict[tuple, int] = defaultdict(int)   # (source, date, style, colour, size) -> quantity
    descriptions: dict[str, str] = {}
    for lot in lots:
        for (style, description, colour, size), per_pack in lot.sizes.items():
            raw[(lot.source, lot.in_store, style, colour, size)] += per_pack * lot.count
            if description:
                descriptions.setdefault(style, description)
    lines = _item_info_sizes(raw, ex, warnings)
    keys = sorted((k for k, q in lines.items() if q),
                  key=lambda k: (SOURCE_RANK.get(k[0], 9), k[1] or "9999", k[2], k[3], size_key(k[4])))
    orders = [{"source": source, "style": style, "colour": colour, "size": size, "delivery_date": day,
               "quantity": lines[(source, day, style, colour, size)]} for source, day, style, colour, size in keys]
    if not orders:
        errors.append(Issue("NO_ORDER_LINES", "No units found on Pack Details - IS, Store REPL or Online REPL."))

    units: dict[str, int] = defaultdict(int)
    for o in orders:
        units[o["source"]] += o["quantity"]
    checks = [_check_a(ex, units), _check_b(ex), _check_c(ex, units), _check_d(ex, warnings),
              _check_e(ex, orders, warnings), _check_f(ex, orders), _check_g(ex, orders)]
    failures = [f for check in checks for f in check["failures"]]

    sources = []
    for source in sorted(units, key=lambda s: SOURCE_RANK.get(s, 9)):
        by_date: dict[str | None, int] = defaultdict(int)
        for o in orders:
            if o["source"] == source:
                by_date[o["delivery_date"]] += o["quantity"]
        sources.append({"source": source, "lines": sum(1 for o in orders if o["source"] == source),
                        "quantity": units[source],
                        "delivery_dates": [{"delivery_date": d, "quantity": q}
                                           for d, q in sorted(by_date.items(), key=lambda kv: kv[0] or "9999")]})
    styles = []
    for style in sorted({o["style"] for o in orders}):
        own = [o for o in orders if o["style"] == style]
        styles.append({"style": style, "description": descriptions.get(style),
                       "colours": sorted({o["colour"] for o in own}), "quantity": sum(o["quantity"] for o in own)})

    total = sum(units.values())
    dates = sorted({o["delivery_date"] for o in orders if o["delivery_date"]})
    undated = sum(o["quantity"] for o in orders if not o["delivery_date"])
    span = f" ({dates[0]} to {dates[-1]})" if len(dates) > 1 else (f" ({dates[0]})" if dates else "")
    summary = (f"{len(orders):,} order lines, {total:,} units, {len(styles)} styles, {len(dates)} delivery "
               f"dates{span}: " + ", ".join(f"{LABELS[s['source']]} {s['quantity']:,}" for s in sources) + ".")
    status = PASS if not errors and not failures else CHECK_FAILED
    if status == PASS:
        message = f"{summary} All checks passed."
    else:
        parts = ([f"{len(failures)} check failure(s)"] if failures else []) + ([f"{len(errors)} error(s)"] if errors else [])
        message = (f"CHECK FAILED: {' and '.join(parts)}. {summary}"
                   + (f" {undated:,} units have no delivery date." if undated else "")
                   + " See validation.failures and errors.")

    return {
        "status": status,
        "message": message,
        "file": file_name,
        "fineline": ex.fineline,
        "fineline_description": ex.fineline_description,
        "orders": orders,
        "totals": {"lines": len(orders), "quantity": total, "styles": len(styles), "delivery_dates": len(dates),
                   "undated_quantity": undated},
        "validation": {"status": FAIL if failures else PASS, "checks": checks, "failures": failures},
        "errors": [e.to_dict() for e in errors],
        "warnings": [w.to_dict() for w in warnings],
        "sources": sources,
        "styles": styles,
        "aex": {"season": ex.season, "department": ex.department, "fineline": ex.fineline, "supplier": ex.supplier,
                "supplier_id": ex.supplier_id, "factory_id": ex.factory_id, "sheets": ex.sheets},
        "schema_version": SCHEMA_VERSION,
        "tool": f"walmart-so {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }
