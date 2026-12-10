"""Order Commit file + master data -> order lines {style, colour, size, delivery_date, quantity}."""

from __future__ import annotations

import re
from collections import defaultdict
from datetime import datetime, timezone
from typing import Any

from ._version import __version__
from .errors import InputFileError
from .excel import Sheet, Source, cell, find_header, header_key, parse_date, parse_quantity, read_workbook, text
from .master import Master, MasterInput, load_master

SCHEMA_VERSION = "2"
PASS, FAIL, CHECK_FAILED = "PASS", "FAIL", "CHECK FAILED"
CHECK = "Sum of order quantities = sum of Requested Quantity in the commit file"

COMMIT_SHEET = "Vendor Central Excel Output"
FEEDBACK_SHEET = "Vendor Central Feedback"  # Amazon's reply template: same headers, never read

# Header names of the commit columns (case, spaces and punctuation ignored), most preferred first.
COMMIT_FIELDS: dict[str, tuple[str, ...]] = {
    "c_asin": ("casin", "childasin", "asin"),
    "quantity": ("requestedquantity", "requestedqty"),
    "delivery_date": ("exfactorydate", "exfactory"),
    "model_number": ("modelnumber",),    # only to name a C-ASIN that is not in the master
    "commitment_id": ("commitmentid",),  # only to spot a row that is in the file twice
}
_REQUIRED = ("c_asin", "quantity", "delivery_date")
_TITLES = {"c_asin": "C-ASIN", "quantity": "Requested Quantity", "delivery_date": "Ex-Factory Date"}

_TOTAL_LABEL = re.compile(r"\b(total|sum)\b", re.IGNORECASE)

# Reasons a row is not in the orders: code -> (one, many) for the status message.
_REASONS = {
    "C_ASIN_NOT_FOUND": ("C-ASIN not in the master", "C-ASINs not in the master"),
    "MASTER_INCOMPLETE": ("C-ASIN with an incomplete master record", "C-ASINs with an incomplete master record"),
    "MISSING_C_ASIN": ("row without a C-ASIN", "rows without a C-ASIN"),
    "INVALID_QUANTITY": ("row with an invalid quantity", "rows with an invalid quantity"),
    "MISSING_DELIVERY_DATE": ("row without an Ex-Factory Date", "rows without an Ex-Factory Date"),
    "INVALID_DELIVERY_DATE": ("row with an unreadable Ex-Factory Date", "rows with an unreadable Ex-Factory Date"),
    "NO_DATA_ROWS": ("empty sheet", "empty sheets"),
}


def issue(code: str, message: str, *, c_asin: str | None = None, rows: list[int] | None = None,
          quantity: int | None = None) -> dict[str, Any]:
    """One entry of ``errors`` or ``warnings``."""
    return {"code": code, "c_asin": c_asin or None, "rows": rows or [], "quantity": quantity, "message": message}


def build_sales_orders(source: Source, *, master: Master | MasterInput = None,
                       name: str | None = None) -> dict[str, Any]:
    """Read an Amazon Order Commit file (path, bytes or binary file) and return the report.

    ``master``: a loaded :class:`Master` (load once with ``load_master()`` and reuse), or the
    master file / folder to read; default ``data/masters``. ``name`` is the file name shown in
    the report (useful for uploaded bytes).
    Raises :class:`InputFileError` / :class:`MasterDataError` when a file cannot be used at all;
    every other problem is reported inside the result (``status`` is then ``"CHECK FAILED"``).
    """
    if not isinstance(master, Master):
        master = load_master(master)
    file_name, sheets = read_workbook(source, name=name)
    return build_report(file_name, sheets, master)


def _choose_sheet(sheets: list[Sheet]) -> tuple[Sheet, int, dict[str, int], list[dict[str, Any]]]:
    """The 'Vendor Central Excel Output' sheet, else the visible sheet with the columns and most rows."""
    for sheet in sheets:
        if header_key(sheet.name) == header_key(COMMIT_SHEET):
            header_row, columns, best_row = find_header(sheet.rows, COMMIT_FIELDS, _REQUIRED)
            if header_row is None:
                missing = ", ".join(_TITLES[f] for f in _REQUIRED if f not in columns)
                raise InputFileError(f"Sheet '{sheet.name}' has no {missing} column (looked for the header row "
                                     f"in rows 1-30; closest: row {best_row + 1}).")
            return sheet, header_row, columns, []
    found = []
    for sheet in sheets:
        if not sheet.visible or header_key(sheet.name) == header_key(FEEDBACK_SHEET):
            continue
        header_row, columns, _ = find_header(sheet.rows, COMMIT_FIELDS, _REQUIRED)
        if header_row is not None:
            found.append((len(sheet.rows) - header_row, sheet, header_row, columns))
    if not found:
        raise InputFileError(f"No '{COMMIT_SHEET}' sheet, and no other sheet has the C-ASIN, Requested Quantity "
                             f"and Ex-Factory Date columns. Sheets: {', '.join(s.name for s in sheets) or 'none'}.")
    _, sheet, header_row, columns = max(found, key=lambda f: f[0])
    warning = issue("COMMIT_SHEET", f"There is no '{COMMIT_SHEET}' sheet, so sheet '{sheet.name}' was read.")
    return sheet, header_row, columns, [warning]


def _is_total_row(c_asin: str, row: list[Any]) -> bool:
    """Excel subtotal / total rows: 'AEMN00001M25 Total', 'Grand Total', or a blank C-ASIN next to 'Total'."""
    if c_asin:
        return bool(_TOTAL_LABEL.search(c_asin))
    return any(isinstance(v, str) and _TOTAL_LABEL.search(v) for v in row)


def build_report(file_name: str, sheets: list[Sheet], master: Master) -> dict[str, Any]:
    sheet, header_row, columns, warnings = _choose_sheet(sheets)
    warnings = list(master.warnings) + warnings

    lines: dict[tuple[str, str, str, str], int] = defaultdict(int)   # (date, style, colour, size) -> quantity
    used_rows: dict[str, list[int]] = defaultdict(list)              # C-ASIN -> rows in the orders
    used_qty: dict[str, int] = defaultdict(int)
    missing: dict[tuple[str, str], dict[str, Any]] = {}               # (code, C-ASIN) -> rows / quantity / model
    errors: list[dict[str, Any]] = []
    commitments: dict[str, list[int]] = defaultdict(list)
    total_rows: list[int] = []
    commit_rows = zero_rows = 0
    expected = 0

    for r in range(header_row + 1, len(sheet.rows)):
        row, excel_row = sheet.rows[r], r + 1
        c_asin = text(cell(row, columns["c_asin"])).upper()
        raw_qty = cell(row, columns["quantity"])
        if not c_asin and text(raw_qty) == "":
            continue  # empty row
        if _is_total_row(c_asin, row):
            total_rows.append(excel_row)
            continue
        commit_rows += 1
        try:
            quantity = parse_quantity(raw_qty)
        except ValueError:
            errors.append(issue("INVALID_QUANTITY", f"Row {excel_row}: Requested Quantity {text(raw_qty)!r} is not a "
                                f"whole number, so the row is not in the orders.", c_asin=c_asin, rows=[excel_row]))
            continue
        if quantity == 0:
            zero_rows += 1
            continue
        expected += quantity
        if not c_asin:
            errors.append(issue("MISSING_C_ASIN", f"Row {excel_row}: quantity {quantity:,} but no C-ASIN.",
                                rows=[excel_row], quantity=quantity))
            continue
        item = master.get(c_asin)
        if item is None:
            code = "MASTER_INCOMPLETE" if c_asin in master.incomplete else "C_ASIN_NOT_FOUND"
            entry = missing.setdefault((code, c_asin), {"rows": [], "quantity": 0, "model": ""})
            entry["rows"].append(excel_row)
            entry["quantity"] += quantity
            entry["model"] = entry["model"] or text(cell(row, columns.get("model_number")))
            continue
        raw_date = cell(row, columns["delivery_date"])
        try:
            delivery = parse_date(raw_date)
        except ValueError:
            errors.append(issue("INVALID_DELIVERY_DATE", f"Row {excel_row}: Ex-Factory Date {text(raw_date)!r} is not "
                                f"a date (use an Excel date or YYYY-MM-DD); {quantity:,} units not in the orders.",
                                c_asin=c_asin, rows=[excel_row], quantity=quantity))
            continue
        if delivery is None:
            errors.append(issue("MISSING_DELIVERY_DATE", f"Row {excel_row}: no Ex-Factory Date; {quantity:,} units "
                                f"not in the orders.", c_asin=c_asin, rows=[excel_row], quantity=quantity))
            continue
        lines[(delivery.isoformat(), item.style, item.colour, item.size)] += quantity
        used_rows[c_asin].append(excel_row)
        used_qty[c_asin] += quantity
        commitment = text(cell(row, columns.get("commitment_id")))
        if commitment:
            commitments[commitment].append(excel_row)

    for (code, c_asin), entry in missing.items():
        count = len(entry["rows"])
        what = f"{count:,} row{'s' if count != 1 else ''}, {entry['quantity']:,} units not in the orders"
        if code == "C_ASIN_NOT_FOUND":
            model = f" (Model number {entry['model']} in the commit file)" if entry["model"] else ""
            message = f"C-ASIN {c_asin}{model} is not in the master: {what}."
        else:
            message = f"C-ASIN {c_asin} is in the master but cannot be used ({master.incomplete[c_asin]}): {what}."
        errors.append(issue(code, message, c_asin=c_asin, rows=entry["rows"], quantity=entry["quantity"]))
    if commit_rows == 0:
        errors.append(issue("NO_DATA_ROWS", f"Sheet '{sheet.name}' has a header row (row {header_row + 1}) but no "
                            f"order rows."))
    errors.sort(key=lambda e: (e["rows"][0] if e["rows"] else 0))

    for c_asin in sorted(master.others.keys() & used_rows.keys(), key=lambda a: used_rows[a][0]):
        record = master.records[c_asin]
        other = "; ".join(f"{o.item.style} / {o.item.colour} / {o.item.size} ({o.where()})"
                          for o in master.others[c_asin])
        warnings.append(issue("MASTER_CONFLICT", f"C-ASIN {c_asin} has different records in the master. Used "
                              f"{record.item.style} / {record.item.colour} / {record.item.size} ({record.where()}); "
                              f"other: {other}.", c_asin=c_asin, rows=used_rows[c_asin], quantity=used_qty[c_asin]))
    repeated = sorted(r for rows in commitments.values() if len(rows) > 1 for r in rows)
    if repeated:
        ids = sum(1 for rows in commitments.values() if len(rows) > 1)
        warnings.append(issue("DUPLICATE_COMMITMENT", f"{ids:,} Commitment_ID{'s are' if ids != 1 else ' is'} on more "
                              f"than one row ({len(repeated):,} rows). All of them are counted; check the rows are "
                              f"not a copy.", rows=repeated))
    if total_rows:
        warnings.append(issue("TOTAL_ROW_SKIPPED", f"{len(total_rows):,} total row{'s' if len(total_rows) != 1 else ''} "
                              f"skipped (not counted): row{'s' if len(total_rows) != 1 else ''} "
                              f"{', '.join(map(str, total_rows[:20]))}{' ...' if len(total_rows) > 20 else ''}.",
                              rows=total_rows))

    keys = sorted(lines, key=lambda k: (k[0], k[1], k[2], size_key(k[3])))
    orders = [{"style": style, "colour": colour, "size": size, "delivery_date": day, "quantity": lines[(day, style,
              colour, size)]} for day, style, colour, size in keys]
    found = sum(lines.values())
    dates = sorted({k[0] for k in keys})
    styles = len({k[1] for k in keys})
    rows_with_errors = sum(len(e["rows"]) for e in errors)
    passed = not errors and found == expected
    status = PASS if passed else CHECK_FAILED

    span = f" ({dates[0]} to {dates[-1]})" if len(dates) > 1 else (f" ({dates[0]})" if dates else "")
    message = (f"{len(orders):,} order line{'s' if len(orders) != 1 else ''}, {found:,} units, {styles:,} "
               f"style{'s' if styles != 1 else ''}, {len(dates):,} delivery date{'s' if len(dates) != 1 else ''}{span}.")
    if passed:
        message += " All checks passed." if commit_rows > zero_rows else " No row has a quantity: nothing to order."
    else:
        counts: dict[str, int] = defaultdict(int)
        for e in errors:
            counts[e["code"]] += 1
        reasons = "; ".join(f"{n:,} {_REASONS[code][0] if n == 1 else _REASONS[code][1]}" for code, n in counts.items())
        message += (f" Not in the orders: {rows_with_errors:,} row{'s' if rows_with_errors != 1 else ''} "
                    f"({expected - found:,} units) - {reasons}.")

    return {
        "status": status,
        "message": message,
        "file": file_name,
        "orders": orders,
        "totals": {"lines": len(orders), "quantity": found, "styles": styles, "delivery_dates": len(dates)},
        "validation": {
            "status": PASS if passed else FAIL,
            "check": CHECK,
            "expected": expected,
            "found": found,
            "sheet": sheet.name,
            "header_row": header_row + 1,
            "commit_rows": commit_rows,
            "rows_used": sum(len(v) for v in used_rows.values()),
            "zero_quantity_rows": zero_rows,
            "rows_with_errors": rows_with_errors,
            "total_rows_skipped": len(total_rows),
        },
        "errors": errors,
        "warnings": warnings,
        "master": master.summary(),
        "schema_version": SCHEMA_VERSION,
        "tool": f"so-builder {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }


# --- size order: XS < S < M < L < XL, 2T < 3T, 28W x 30L < 28W x 32L, 0-3 Months < 3-6 Months ---------
_NUMBER = re.compile(r"\d+(?:\.\d+)?")
_LETTER_SIZE = re.compile(r"(\d+x|x*)(small|medium|large|s|m|l)(.*)")
_FIT = {"petite": 0, "slim": 1, "short": 1, "": 2, "regular": 2, "reg": 2, "long": 3, "plus": 4, "husky": 4,
        "tall": 4, "big": 5}


def size_key(size: str) -> tuple[int, float, float, int, str]:
    low = size.lower().strip()
    try:
        return _size_key(low)
    except (ValueError, OverflowError):  # e.g. a number too long to convert
        return 9, 0.0, 0.0, 0, low


def _size_key(low: str) -> tuple[int, float, float, int, str]:
    compact = re.sub(r"[\s\-_]+", "", low)
    numbers = [float(n) for n in _NUMBER.findall(low)] + [0.0, 0.0]
    words = re.findall(r"[a-z]+", low)
    if "month" in low:
        return 0, numbers[0], numbers[1], 0, low
    toddler = re.fullmatch(r"(\d+)t", compact)
    if toddler:
        return 1, float(toddler[1]), 0.0, 0, low
    letter = _LETTER_SIZE.fullmatch(compact)
    if letter:
        prefix, word, rest = letter.groups()
        xs = int(prefix[:-1]) if prefix[:1].isdigit() else len(prefix)
        rank = {"s": -xs, "m": 1, "l": 2 + xs}[word[0]]
        return 2, float(rank), 0.0, _FIT.get(rest, 9), low
    first = _NUMBER.match(low)
    if first:
        zeros = first.group()
        value = -float(len(zeros) - 1) if len(zeros) > 1 and set(zeros) == {"0"} else numbers[0]  # 00 < 0
        return 3, value, numbers[1], min((_FIT.get(w, 9) for w in words), default=2), low
    return 9, 0.0, 0.0, 0, low
