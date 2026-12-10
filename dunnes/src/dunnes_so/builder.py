"""Turn the parsed sheets into order lines, run the checks, and build the JSON-ready report."""

from __future__ import annotations

import heapq
from datetime import datetime, timezone
from typing import Any

from ._version import __version__
from .excel import Sheet, Source, Workbook, load_workbook
from .extract import (COLUMN_TITLES, REQUIRED_PO_COLUMNS, FoundDate, Issue, Pack, POSheet, SkuInfo, find_po_header,
                      find_sku_sheets, has_packing_title, has_totals_label, name_starts_with_number, parse_po_sheet,
                      parse_sku, po_from_sheet_name)

SCHEMA_VERSION = "1"
PASS, FAIL, CHECK_FAILED = "PASS", "FAIL", "CHECK FAILED"

CHECKS = {
    "a": "Sum of quantities = Totals Total Units",
    "b": "Sum of No of Packs over the pack header rows = Totals No of Packs",
    "c": "Ratio packs: sum of No in Pack = Pack Qty, and Pack Qty x No of Packs = Total Units",
    "d": "Solid packs: No in Pack x No of Packs = Total Units, and No in Pack = Pack Qty",
    "e": "Every colour and size is on the SKU sheet",
}


def extract_orders(source: Source, *, name: str | None = None) -> dict[str, Any]:
    """Read a Dunnes Order Commit workbook (path, bytes or binary file) and return the report.

    ``name`` is the file name shown in the report (useful for uploaded bytes).
    Raises :class:`dunnes_so.InputFileError` when the file cannot be read at all; every other
    problem is reported inside the result (``status`` is then ``"CHECK FAILED"``).
    """
    return build_report(load_workbook(source, name=name))


def _po_key(po: str) -> tuple[int, int, str]:
    return (0, int(po), po) if po.isdigit() else (1, 0, po)


def _ok(expected: Any, found: Any) -> str:
    return PASS if expected is not None and found is not None and expected == found else FAIL


# --- delivery date --------------------------------------------------------------------------------

def _choose_date(found: list[FoundDate], where: str, warnings: list[Issue]) -> FoundDate | None:
    """The date of the most preferred label; other labels with a different date are reported."""
    for item in found:
        if item.value is None:
            what = f"{item.raw!r} in {item.value_cell}" if item.value_cell else "nothing"
            warnings.append(Issue("DELIVERY_DATE_UNREADABLE", f"'{item.label}' label in {item.label_cell} has "
                                  f"{what} next to it, not a date.", item.sheet, cell=item.label_cell))
    readable = [item for item in found if item.value is not None]
    if not readable:
        return None
    best = min(readable, key=lambda item: item.priority)
    others = sorted({item.value for item in readable} - {best.value})
    if others:
        warnings.append(Issue("DELIVERY_DATE_CONFLICT", f"{where}: used {best.value.isoformat()} ('{best.label}' "
                              f"in {best.sheet}!{best.value_cell}); other labels give "
                              f"{', '.join(d.isoformat() for d in others)}.", best.sheet, cell=best.value_cell))
    if best.note:
        warnings.append(Issue("DELIVERY_DATE_DAY_FIRST", f"{where}: {best.note}.", best.sheet, cell=best.value_cell))
    return best


# --- checks a-e -----------------------------------------------------------------------------------

def _pack_failures(pack: Pack, sheet: POSheet) -> list[dict[str, Any]]:
    """Check c (ratio pack) or d (solid pack) for one pack; returns the failed rules."""
    rules: list[tuple[str, Any, Any]] = []
    if pack.kind == "ratio":
        found_sum = sum(s.no_in_pack for s in pack.sizes) if pack.sizes else None
        units = pack.pack_qty * pack.no_of_packs if None not in (pack.pack_qty, pack.no_of_packs) else None
        rules.append(("Sum of No in Pack = Pack Qty", pack.pack_qty, found_sum))
        rules.append(("Pack Qty x No of Packs = Total Units", pack.total_units, units))
    else:
        no_in_pack = pack.sizes[0].no_in_pack if pack.sizes else None
        units = no_in_pack * pack.no_of_packs if None not in (no_in_pack, pack.no_of_packs) else None
        rules.append(("No in Pack x No of Packs = Total Units", pack.total_units, units))
        rules.append(("No in Pack = Pack Qty", pack.pack_qty, no_in_pack))
    failures = []
    for rule, expected, found in rules:
        if _ok(expected, found) == FAIL:
            failures.append({
                "po": sheet.po, "sheet": sheet.sheet, "row": pack.row, "check": "c" if pack.kind == "ratio" else "d",
                "pack": pack.code, "colour": pack.colour, "rule": rule, "expected": expected, "found": found,
                "message": f"Pack {pack.code} ({pack.kind}, row {pack.row}): {rule} - expected {expected}, "
                           f"found {found}.",
            })
    return failures


def _sku_failures(sheet: POSheet, sku: SkuInfo | None) -> list[dict[str, Any]]:
    """Check e: each colour (by name) and size (exactly as written) of the PO is on the SKU sheet."""
    if sku is None or sku.header_row is None:
        reason = "there is no SKU sheet" if sku is None else "the SKU sheet has no Colour / Size list"
        return [{"po": sheet.po, "sheet": sheet.sheet, "row": None, "check": "e", "expected": "SKU colour/size list",
                 "found": None, "message": f"PO {sheet.po}: colours and sizes cannot be checked: {reason}."}]
    sizes_by_colour: dict[str, set[str]] = {}
    name_of_code: dict[str, str] = {}
    for item in sku.items:
        colour = item.colour or (item.colour_code.upper() if item.colour_code else None)
        sizes_by_colour.setdefault(colour, set()).add(item.size)
        if item.colour and item.colour_code:
            name_of_code.setdefault(item.colour_code.upper(), item.colour)
    missing: dict[tuple[str, str], list[int]] = {}
    for pack in sheet.packs:
        if not pack.colour:
            continue
        for s in pack.sizes:
            if s.size not in sizes_by_colour.get(pack.colour, ()):
                missing.setdefault((pack.colour, s.size), []).append(s.row)
    failures = []
    for (colour, size), rows in missing.items():
        if colour in sizes_by_colour:
            reason = f"size {size} is not listed for {colour} on the SKU sheet"
        elif colour in name_of_code:
            reason = (f"colour {colour} is the SKU code of {name_of_code[colour]}; the PO sheet should give the "
                      "colour name")
        else:
            reason = f"colour {colour} is not on the SKU sheet"
        failures.append({"po": sheet.po, "sheet": sheet.sheet, "row": rows[0], "rows": rows, "check": "e",
                         "colour": colour, "size": size, "expected": "listed on the SKU sheet",
                         "found": f"{colour} / {size}",
                         "message": f"PO {sheet.po}: {reason} (rows {', '.join(map(str, rows))})."})
    return failures


def _pack_detail(pack: Pack, status: str) -> dict[str, Any]:
    return {"pack": pack.code, "kind": pack.kind, "row": pack.row, "colour": pack.colour, "ean": pack.ean,
            "no_of_packs": pack.no_of_packs, "pack_qty": pack.pack_qty, "total_units": pack.total_units,
            "counted": pack.counted, "check": status,
            "sizes": [{"size": s.size, "no_in_pack": s.no_in_pack, "quantity": s.quantity, "row": s.row}
                      for s in pack.sizes]}


def _validate(sheet: POSheet, sku: SkuInfo | None) -> tuple[dict[str, Any], list[dict[str, Any]]]:
    units = sum(s.quantity for p in sheet.packs if p.counted for s in p.sizes)
    packs = sum(p.no_of_packs for p in sheet.packs if p.no_of_packs is not None)
    failures: list[dict[str, Any]] = []
    checks: list[dict[str, Any]] = []

    for letter, expected, found, what in (("a", sheet.total_units, units, "total units"),
                                          ("b", sheet.total_packs, packs, "total packs")):
        status = _ok(expected, found)
        checks.append({"check": letter, "name": CHECKS[letter], "status": status, "expected": expected,
                       "found": found, "sheet": sheet.sheet, "row": sheet.totals_row})
        if status == FAIL:
            where = f"Totals row {sheet.totals_row}" if sheet.totals_row else "no Totals row"
            failures.append({"po": sheet.po, "sheet": sheet.sheet, "row": sheet.totals_row, "check": letter,
                             "expected": expected, "found": found,
                             "message": f"PO {sheet.po}: {what} - Totals says {expected} ({where}), the rows add "
                                        f"up to {found}."})

    pack_results: list[dict[str, Any]] = []
    for letter, kind in (("c", "ratio"), ("d", "solid")):
        kind_packs = [p for p in sheet.packs if p.kind == kind]
        kind_failures = []
        for pack in kind_packs:
            pack_failed = _pack_failures(pack, sheet)
            kind_failures.extend(pack_failed)
            pack_results.append(_pack_detail(pack, PASS if not pack_failed else FAIL))
        checks.append({"check": letter, "name": CHECKS[letter], "status": FAIL if kind_failures else PASS,
                       "packs_checked": len(kind_packs), "packs_failed": len({f["row"] for f in kind_failures}),
                       "failures": kind_failures})
        failures.extend(kind_failures)

    e_failures = _sku_failures(sheet, sku)
    pairs = {(p.colour, s.size) for p in sheet.packs if p.colour for s in p.sizes}
    checks.append({"check": "e", "name": CHECKS["e"], "status": FAIL if e_failures else PASS,
                   "pairs_checked": len(pairs), "failures": e_failures})
    failures.extend(e_failures)

    pack_results.sort(key=lambda p: p["row"])
    result = {"po": sheet.po, "po_type": sheet.po_type, "sheet": sheet.sheet,
              "status": FAIL if failures else PASS, "header_row": sheet.header_row, "totals_row": sheet.totals_row,
              "checks": checks, "packs": pack_results, "ignored_cells": sheet.ignored_cells}
    return result, failures


# --- sort order -----------------------------------------------------------------------------------

def _size_sequences(sheets: list[POSheet]) -> list[list[str]]:
    """The size orders the PO sheets show: each ratio pack's sizes, and each run of solid packs of one
    colour (rows without an empty row between them), top to bottom."""
    sequences: list[list[str]] = []
    for sheet in sheets:
        run: list[str] = []
        run_key: tuple[int, str | None] | None = None
        for pack in sheet.packs:
            sizes = [s.size for s in pack.sizes]
            if pack.kind == "ratio":
                sequences.append(sizes)
                continue
            key = (pack.block, pack.colour)
            if key != run_key and run:
                sequences.append(run)
                run = []
            run_key = key
            run += sizes
        if run:
            sequences.append(run)
    return sequences


def _merged_order(sequences: list[list[str]]) -> dict[str, int]:
    """One order that keeps every sequence's order where they agree (8 before 10 in every pack),
    so a pack that starts at 10 does not push 8 to the end. Ties and contradictions: first seen."""
    first_seen: dict[str, int] = {}
    after: dict[str, set[str]] = {}
    for sequence in sequences:
        for item in sequence:
            first_seen.setdefault(item, len(first_seen))
            after.setdefault(item, set())
        for a, b in zip(sequence, sequence[1:]):
            if a != b:
                after[a].add(b)
    incoming = {item: 0 for item in first_seen}
    for item in first_seen:
        for nxt in after[item]:
            incoming[nxt] += 1
    heap = [(first_seen[item], item) for item in first_seen if incoming[item] == 0]
    heapq.heapify(heap)
    order: list[str] = []
    done: set[str] = set()
    while len(order) < len(first_seen):
        if heap:
            _, item = heapq.heappop(heap)
            if item in done:
                continue
        else:   # sequences contradict each other (a cycle): take the earliest seen item left
            item = min((i for i in first_seen if i not in done), key=first_seen.__getitem__)
        done.add(item)
        order.append(item)
        for nxt in after[item]:
            incoming[nxt] -= 1
            if incoming[nxt] == 0 and nxt not in done:
                heapq.heappush(heap, (first_seen[nxt], nxt))
    return {item: rank for rank, item in enumerate(order)}


def _colour_order(sheets: list[POSheet]) -> dict[str, int]:
    """Colours of one PO in the order they first appear on its sheet(s)."""
    order: dict[str, int] = {}
    for sheet in sheets:
        for pack in sheet.packs:
            if pack.colour:
                order.setdefault(pack.colour, len(order))
    return order


# --- report ---------------------------------------------------------------------------------------

def _looks_like_po(sheet: Sheet, columns: dict[str, int] | None = None) -> bool:
    """Signs that a sheet is meant to be a PO sheet, so a problem reading it is an error, not a skip."""
    return (has_packing_title(sheet) or has_totals_label(sheet) or (bool(sheet.cells) and name_starts_with_number(sheet))
            or (columns is not None and "pack" in columns))


def build_report(workbook: Workbook) -> dict[str, Any]:
    errors: list[Issue] = []
    warnings: list[Issue] = []
    skipped: list[dict[str, str]] = []

    # 1. SKU sheet: style number, colour / size list
    sku_sheets = find_sku_sheets(workbook.sheets)
    sku = parse_sku(sku_sheets[0], errors) if sku_sheets else None
    if sku is None:
        errors.append(Issue("SKU_SHEET_NOT_FOUND", "No 'SKU' sheet, so the style number is unknown and colours / "
                            "sizes cannot be checked."))
    for extra in sku_sheets[1:]:
        skipped.append({"sheet": extra.name, "reason": f"another SKU sheet; only '{sku.sheet}' is used"})
        warnings.append(Issue("EXTRA_SKU_SHEET", f"Sheet '{extra.name}' also looks like a SKU sheet; only "
                              f"'{sku.sheet}' was used.", extra.name))

    # 2. PO sheets: every other sheet, hidden ones too
    po_sheets: list[POSheet] = []
    for sheet in workbook.sheets:
        if any(sheet is s for s in sku_sheets):
            continue
        hidden = "hidden sheet; " if sheet.hidden else ""
        header = find_po_header(sheet)
        if header is None:
            if _looks_like_po(sheet):
                errors.append(Issue("HEADER_NOT_FOUND", f"Sheet '{sheet.name}' looks like a PO sheet but has no "
                                    "header row (Packs, Colour, Size, No in Pack, Pack Qty, No of Packs, Total "
                                    "Units) in the first 30 rows; it was not read.", sheet.name))
                skipped.append({"sheet": sheet.name, "reason": f"{hidden}PO sheet without a header row (error)"})
            else:
                skipped.append({"sheet": sheet.name, "reason": f"{hidden}not a PO sheet: no 'Packing Details' "
                                "title, header row or Totals row"})
            continue
        header_row, columns = header
        missing = [COLUMN_TITLES[f] for f in REQUIRED_PO_COLUMNS if f not in columns]
        if missing:
            if _looks_like_po(sheet, columns):
                errors.append(Issue("MISSING_COLUMNS", f"Sheet '{sheet.name}': the header row {header_row} has no "
                                    f"{', '.join(missing)} column; the sheet was not read.", sheet.name, header_row))
                skipped.append({"sheet": sheet.name, "reason": f"{hidden}missing column(s) {', '.join(missing)} "
                                "(error)"})
            else:
                skipped.append({"sheet": sheet.name, "reason": f"{hidden}not a PO sheet: some PO column names but "
                                "no Packs column, 'Packing Details' title or Totals row"})
            continue
        po, po_type = po_from_sheet_name(sheet.name)
        if po is None:
            errors.append(Issue("NO_PO_NUMBER", f"Sheet '{sheet.name}' is a PO sheet but its name has no PO "
                                "number; it was not read.", sheet.name))
            skipped.append({"sheet": sheet.name, "reason": f"{hidden}no PO number in the sheet name (error)"})
            continue
        po_sheets.append(parse_po_sheet(sheet, po, po_type, header_row, columns, errors, warnings))
        if sheet.hidden:
            warnings.append(Issue("HIDDEN_PO_SHEET", f"Sheet '{sheet.name}' is hidden; it was read as PO {po}. "
                                  "Check that it belongs to this order.", sheet.name))
    if not po_sheets:
        errors.append(Issue("NO_PO_SHEETS", "No PO sheet (a 'Packing Details' sheet with a header row) was found."))

    by_po: dict[str, list[POSheet]] = {}
    for sheet in po_sheets:
        by_po.setdefault(sheet.po, []).append(sheet)
    for po, sheets in by_po.items():
        if len(sheets) > 1:
            errors.append(Issue("DUPLICATE_PO", f"PO {po} is on {len(sheets)} sheets "
                                f"({', '.join(repr(s.sheet) for s in sheets)}); their quantities were added "
                                "together. Check that one is not a copy of the other."))

    # 3. Delivery date per PO: its own sheet first, else the SKU sheet
    sku_date = _choose_date(sku.dates, "SKU sheet", warnings) if sku else None
    chosen: dict[str, FoundDate | None] = {}
    for po, sheets in by_po.items():
        own = _choose_date([d for s in sheets for d in s.dates], f"PO {po}", warnings)
        if own and sku_date and own.value != sku_date.value:
            warnings.append(Issue("DELIVERY_DATE_CONFLICT", f"PO {po}: used {own.value.isoformat()} from its own "
                                  f"sheet; the SKU sheet says {sku_date.value.isoformat()}.", own.sheet,
                                  cell=own.value_cell))
        chosen[po] = own or sku_date

    # 4. Quantity per PO + colour + size (ratio and solid packs added together), in file order
    style = sku.style if sku else None
    size_rank = _merged_order(_size_sequences(po_sheets))
    orders = []
    for po in sorted(by_po, key=_po_key):
        quantities: dict[tuple[str, str], int] = {}
        for sheet in by_po[po]:
            for pack in sheet.packs:
                if pack.counted:
                    for s in pack.sizes:
                        quantities[(pack.colour, s.size)] = quantities.get((pack.colour, s.size), 0) + s.quantity
        colour_rank = _colour_order(by_po[po])
        found_date = chosen.get(po)
        for (colour, size), quantity in sorted(quantities.items(),
                                               key=lambda kv: (colour_rank[kv[0][0]], size_rank[kv[0][1]])):
            if quantity == 0:
                continue
            orders.append({"po": po, "style": style, "colour": colour, "size": size,
                           "delivery_date": found_date.value.isoformat() if found_date else None,
                           "quantity": quantity})

    # 5. Checks a-e per PO sheet
    validation_pos, failures = [], []
    for sheet in sorted(po_sheets, key=lambda s: _po_key(s.po)):
        result, sheet_failures = _validate(sheet, sku)
        validation_pos.append(result)
        failures.extend(sheet_failures)

    # 6. Per-PO summary (same numbers as the order lines)
    pos_out = []
    for po in sorted(by_po, key=_po_key):
        lines = [o for o in orders if o["po"] == po]
        colours: list[dict[str, Any]] = []
        for line in lines:
            if not colours or colours[-1]["colour"] != line["colour"]:
                colours.append({"colour": line["colour"], "quantity": 0, "sizes": []})
            colours[-1]["quantity"] += line["quantity"]
            colours[-1]["sizes"].append({"size": line["size"], "quantity": line["quantity"]})
        found_date = chosen.get(po)
        pos_out.append({
            "po": po, "po_type": "/".join(dict.fromkeys(s.po_type for s in by_po[po])),
            "sheets": [s.sheet for s in by_po[po]],
            "delivery_date": found_date.value.isoformat() if found_date else None,
            "delivery_date_source": found_date.source() if found_date else None,
            "lines": len(lines), "quantity": sum(o["quantity"] for o in lines),
            "packs": sum(p.no_of_packs for s in by_po[po] for p in s.packs if p.no_of_packs is not None),
            "colours": colours,
        })

    total = sum(o["quantity"] for o in orders)
    status = PASS if not failures and not errors else CHECK_FAILED
    po_names = ", ".join(f"{p['po']} {p['po_type']}".strip() for p in pos_out)
    summary = f"{len(orders)} order lines, {total:,} units from {len(pos_out)} PO(s)" + (f" ({po_names})." if po_names
                                                                                       else ".")
    if status == PASS:
        message = f"{summary} All checks passed."
    else:
        parts = [f"{len(failures)} check(s) failed"] if failures else []
        parts += [f"{len(errors)} error(s)"] if errors else []
        message = f"CHECK FAILED: {' and '.join(parts)}. {summary} See validation.failures and errors."

    return {
        "status": status,
        "message": message,
        "file": workbook.name,
        "style": style,
        "style_description": sku.style_description if sku else None,
        "orders": orders,
        "totals": {"lines": len(orders), "quantity": total, "pos": len(pos_out)},
        "validation": {"status": FAIL if failures else PASS, "pos": validation_pos, "failures": failures},
        "errors": [e.to_dict() for e in errors],
        "warnings": [w.to_dict() for w in warnings],
        "skipped_sheets": skipped,
        "pos": pos_out,
        "sku": _sku_out(sku),
        "schema_version": SCHEMA_VERSION,
        "tool": f"dunnes-so {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }


def _sku_out(sku: SkuInfo | None) -> dict[str, Any] | None:
    if sku is None:
        return None
    colours: dict[str, dict[str, Any]] = {}
    for item in sku.items:
        key = item.colour or (item.colour_code or "").upper()
        entry = colours.setdefault(key, {"code": item.colour_code, "colour": item.colour, "sizes": []})
        if item.size not in entry["sizes"]:
            entry["sizes"].append(item.size)
    return {"sheet": sku.sheet, "style": sku.style, "style_description": sku.style_description,
            "supplier": {"code": sku.supplier_code, "name": sku.supplier_name},
            "colours": list(colours.values())}
