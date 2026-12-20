"""The Liverpool reader: the Dockers Liverpool Order Commit file (sheet "EPIC").

One row of the sheet is one PO + style + colour + size. An order line is made of:

- po: PO; style: Style; upc: UPC; colour: Color; size: SIZE (the waist + inseam code, e.g. "3030");
- delivery_date: the delivery date column (the file spells it "Dalivery Date");
- quantity: Final QTY (not "Booking Qty", which is Final QTY + 3 % + 5).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from typing import Any

from ._version import __version__
from .errors import InputFileError
from .excel import Workbook, cell, column_letter, header_key, is_blank, parse_date, parse_quantity, text

SCHEMA_VERSION = "1"
PASS, CHECK_FAILED = "PASS", "CHECK FAILED"
SHEET = "EPIC"
HEADER_SEARCH_ROWS = 30
MAX_LISTED = 20                      # parts in a row list, then "and N more"
MAX_SHEETS_SHOWN = 10
MAX_TEXT = 60                        # characters of a cell's text shown in a message, then "…"
# field: header aliases in header_key form (preferred first)
FIELDS = {
    "po": ("po", "pono", "ponumber", "purchaseorder"),
    "style": ("style", "styleno", "stylenumber"),
    "upc": ("upc", "upccode", "upcno"),
    "colour": ("color", "colour", "colorname", "colourname"),
    "size": ("size",),
    "delivery_date": ("daliverydate", "deliverydate", "deldate", "delivery"),
    "quantity": ("finalqty", "finalquantity", "qty", "quantity", "orderqty"),
}
REQUIRED = ("style", "colour", "size", "delivery_date", "quantity")
LABELS = {"style": "Style", "colour": "Color", "size": "SIZE", "delivery_date": "Delivery Date",
          "quantity": "Final QTY"}
SIZE_1, BOOKING = "size1", "bookingqty"      # columns that are not used (shown in source.not_used)
# the label of a total row: a text that ends with the word Total, or "Total Qty" and the like
_TOTAL_LABEL = re.compile(r"(?:.*\b)?(?:sub-?)?totals?(?:\s+(?:qty|quantity|units|pcs|pieces))?\s*:?", re.IGNORECASE)


@dataclass
class Issue:
    code: str
    message: str
    sheet: str | None = None
    row: int | None = None
    cell: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {"code": self.code, "sheet": self.sheet, "row": self.row, "cell": self.cell, "message": self.message}


@dataclass
class Line:
    po: str | None
    style: str
    upc: str | None
    colour: str
    size: str
    delivery_date: date | None
    quantity: int
    rows: list[int] = field(default_factory=list)
    added: list[int] = field(default_factory=list)       # the quantity of each row, in row order

    def to_dict(self) -> dict[str, Any]:
        return {"po": self.po, "style": self.style, "upc": self.upc, "colour": self.colour, "size": self.size,
                "delivery_date": self.delivery_date.isoformat() if self.delivery_date else None,
                "quantity": self.quantity}


def row_list(rows: list[int]) -> str:
    """[5, 9, 10, 11, 20] -> 'rows 5, 9-11, 20' (at most MAX_LISTED parts, then 'and N more')."""
    parts: list[str] = []
    start = last = None
    for row in sorted(set(rows)):
        if start is not None and row == last + 1:
            last = row
            continue
        if start is not None:
            parts.append(f"{start}-{last}" if last > start else str(start))
        start = last = row
    if start is not None:
        parts.append(f"{start}-{last}" if last > start else str(start))
    shown = ", ".join(parts[:MAX_LISTED])
    if len(parts) > MAX_LISTED:
        shown += f" and {len(parts) - MAX_LISTED} more"
    return f"{'rows' if len(set(rows)) > 1 else 'row'} {shown}"


def is_total_label(value: Any) -> bool:
    """True for the label of a total row: "Total", "Grand Total", "Sub Total", "0032D-0001 Total" (Excel names
    a subtotal row so), "Total Qty". A text that only has the word in it ("Total Comfort Chino") is no label."""
    return (isinstance(value, str) and "total" in value.lower()
            and _TOTAL_LABEL.fullmatch(" ".join(value.split())) is not None)


def _is_total_row(row: list[Any], style: str, colour: str, size: str) -> bool:
    """A total row: one of its cells is a total label, and it has no style, colour or size of its own (each is
    empty or is that label)."""
    for value in (style, colour, size):
        if value and not is_total_label(value):
            return False
    return any(is_total_label(value) for value in row)


def _column_quantity(rows: list[list[Any]], first: int, column: int, skip: set[int]) -> int:
    """The units of the quantity column from row index ``first`` down, added up on their own: every whole
    number of 0 or more, but not the total rows (the Excel row numbers ``skip``). The check FILE_TOTAL compares
    the order lines with this figure, so a row that the reader loses does not go unseen."""
    total = 0
    for r in range(first, len(rows)):
        if r + 1 in skip:
            continue
        try:
            total += parse_quantity(cell(rows[r], column))
        except ValueError:
            pass
    return total


def _combo(values: tuple[str, str, str]) -> str:
    """'A1 / NAVY / 3030' for a message."""
    return " / ".join(_shown(value) for value in values)


def _shown(value: Any) -> str:
    """The text of a cell for a message: at most MAX_TEXT characters."""
    shown = text(value)
    return shown if len(shown) <= MAX_TEXT else shown[:MAX_TEXT] + "…"


# --- finding the sheet ---------------------------------------------------------------------------

def _columns(row: list[Any]) -> dict[str, int]:
    keys = [header_key(v) for v in row]
    columns: dict[str, int] = {}
    for name, aliases in FIELDS.items():
        for alias in aliases:
            if alias in keys:
                columns[name] = keys.index(alias)
                break
    return columns


def _find_header(rows: list[list[Any]]) -> tuple[int, dict[str, int]] | tuple[None, list[str]]:
    """(header row index, columns) of the first row with every required column; else (None, the columns
    that the best row lacks)."""
    best: list[str] = list(REQUIRED)
    for r, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        columns = _columns(row)
        missing = [name for name in REQUIRED if name not in columns]
        if not missing:
            return r, columns
        if len(missing) < len(best):
            best = missing
    return None, best


def _locate(book: Workbook) -> tuple[str, list[list[Any]], int, dict[str, int]]:
    """(the sheet, its rows, the header row index, the columns). The sheet EPIC when the workbook has one: no
    other sheet is read then, as the others may be old copies ("EPIC (2)"). Without a sheet EPIC: the first
    sheet with the order columns."""
    wanted = book.find_sheet(SHEET)
    closest: tuple[str, list[str], bool] | None = None          # sheet, the columns it lacks, is it empty
    for sheet in ([wanted] if wanted else book.sheet_names):
        rows = book.read(sheet)
        header, found = _find_header(rows)
        if header is not None:
            return sheet, rows, header, found      # type: ignore[return-value]
        if closest is None or len(found) < len(closest[1]):
            closest = (sheet, list(found), all(is_blank(v) for row in rows for v in row))
    columns = f"the Liverpool order columns ({', '.join(LABELS[n] for n in REQUIRED)})"
    where = f"in its first {HEADER_SEARCH_ROWS} rows"
    ask = "Is this the Dockers Liverpool order file (sheet 'EPIC')?"
    lacks = ", ".join(LABELS[n] for n in closest[1]) if closest and len(closest[1]) < len(REQUIRED) else ""
    if wanted:
        if closest and closest[2]:
            raise InputFileError(f"Sheet '{wanted}' of '{book.name}' is empty: it has no header row with "
                                 f"{columns}. {ask}")
        why = f": it lacks the column(s) {lacks}" if lacks else ""
        only = " The other sheets are not read." if len(book.sheet_names) > 1 else ""
        raise InputFileError(f"Sheet '{wanted}' of '{book.name}' has no header row with {columns} {where}{why}."
                             f"{only} {ask}")
    names = ", ".join(f"'{n}'" for n in book.sheet_names[:MAX_SHEETS_SHOWN])
    if len(book.sheet_names) > MAX_SHEETS_SHOWN:
        names += f" and {len(book.sheet_names) - MAX_SHEETS_SHOWN} more"
    near = f" The closest is sheet '{closest[0]}': it lacks the column(s) {lacks}." if closest and lacks else ""
    raise InputFileError(f"'{book.name}' has no sheet 'EPIC', and no other sheet has a header row with {columns} "
                         f"{where}. Sheets: {names or 'none'}.{near} {ask}")


# --- the report ----------------------------------------------------------------------------------

def build_report(book: Workbook, *, account: str = "liverpool", account_name: str = "Liverpool") -> dict[str, Any]:
    """Read the order sheet of ``book`` and build the report (see the package README)."""
    sheet, rows, header, columns = _locate(book)
    letters = {name: column_letter(c) for name, c in columns.items()}
    errors: list[Issue] = []
    warnings: list[Issue] = []

    def issue(kind: list[Issue], code: str, message: str, row: int | None = None,
              field_name: str | None = None) -> None:
        where = f"{letters[field_name]}{row}" if row is not None and field_name in letters else None
        kind.append(Issue(code, message, sheet, row, where))

    bad_cells = book.error_cells(sheet)          # {"L4": "#DIV/0!"}: calamine reads an Excel error as an empty cell
    lines: dict[tuple, Line] = {}
    data_rows: list[int] = []
    total_rows: set[int] = set()
    not_used = 0
    booking_total = 0
    booking_col = next((c for c, v in enumerate(rows[header]) if header_key(v) == BOOKING), None)
    size1_col = next((c for c, v in enumerate(rows[header]) if header_key(v) == SIZE_1), None)
    blank_qty: list[int] = []
    missing_date: list[int] = []
    month_first: list[int] = []
    upc_seen: dict[str, tuple[tuple[str, str, str], int]] = {}
    upc_conflicts: dict[str, list[tuple[int, str]]] = {}

    for r in range(header + 1, len(rows)):
        row, number = rows[r], r + 1
        style = text(cell(row, columns["style"]))
        colour = text(cell(row, columns["colour"]))
        size = text(cell(row, columns["size"]))
        raw_qty = cell(row, columns["quantity"])
        if not (style or colour or size or not is_blank(raw_qty)):
            continue                                              # a spacer or trailing row
        if _is_total_row(row, style, colour, size):
            total_rows.add(number)
            continue                                              # "Grand Total", "0032D Total"
        data_rows.append(number)
        if booking_col is not None:
            try:
                booking_total += parse_quantity(cell(row, booking_col))
            except ValueError:
                pass
        if bad_cells:                                             # "#DIV/0!" is no quantity (and no blank cell)
            raw_qty = bad_cells.get(f"{letters['quantity']}{number}", raw_qty)
        if is_blank(raw_qty):
            if style and colour and size:
                blank_qty.append(number)
            continue
        try:
            quantity = parse_quantity(raw_qty)
        except ValueError:
            issue(errors, "INVALID_NUMBER", f"Row {number}: the quantity {_shown(raw_qty)!r} is not a whole "
                  "number of 0 or more.", number, "quantity")
            continue
        if quantity == 0:
            continue                                              # a size that was not ordered
        lacks = [label for label, value in (("style", style), ("colour", colour), ("size", size)) if not value]
        if lacks:
            not_used += quantity
            hint = " If it is a total row, write 'Total' in it or remove it." if len(lacks) == 3 else ""
            issue(errors, "MISSING_VALUE", f"Row {number}: no {', no '.join(lacks)} for {quantity:,} units; "
                  f"the row is not used.{hint}", number, "style" if not style else "colour" if not colour else "size")
            continue
        po = text(cell(row, columns.get("po"))) or None
        upc = text(cell(row, columns.get("upc"))) or None
        raw_date = cell(row, columns["delivery_date"])
        if bad_cells:
            raw_date = bad_cells.get(f"{letters['delivery_date']}{number}", raw_date)
        delivery: date | None = None
        if is_blank(raw_date):
            missing_date.append(number)
        else:
            delivery, how = parse_date(raw_date, date_1904=book.date_1904)
            if delivery is None:
                issue(errors, "INVALID_DATE", f"Row {number}: the delivery date {_shown(raw_date)!r} is not a date.",
                      number, "delivery_date")
            elif how == "month/day/year":
                month_first.append(number)
        if upc is not None:
            combo = (style, colour, size)
            known = upc_seen.setdefault(upc, (combo, number))
            if known[0] != combo:
                upc_conflicts.setdefault(upc, [(known[1], _combo(known[0]))]).append((number, _combo(combo)))
        key = (po, style, upc, colour, size, delivery)
        line = lines.get(key)
        if line is None:
            line = lines[key] = Line(po, style, upc, colour, size, delivery, 0)
        line.quantity += quantity
        line.rows.append(number)
        line.added.append(quantity)

    order_lines = list(lines.values())
    for line in order_lines:
        if len(line.rows) > 1:
            added = " + ".join(f"{q:,}" for q in line.added)
            issue(warnings, "DUPLICATE_ROWS", f"{row_list(line.rows)} are the same PO, style, UPC, colour, size and "
                  f"delivery date ({_shown(line.style)} {_shown(line.colour)} {_shown(line.size)}): one order line "
                  f"with {added} = {line.quantity:,} units.", line.rows[0], "quantity")
    for upc, items in upc_conflicts.items():
        shown = "; ".join(f"row {n}: {what}" for n, what in items[:5])
        more = f"; and {len(items) - 5} more" if len(items) > 5 else ""
        issue(warnings, "UPC_CONFLICT", f"UPC {_shown(upc)} is on different style / colour / size: {shown}{more}.",
              items[0][0], "upc")
    if blank_qty:
        issue(warnings, "BLANK_QUANTITY", f"{len(blank_qty)} row(s) have a style, colour and size but no quantity "
              f"({row_list(blank_qty)}); no order line.", blank_qty[0], "quantity")
    if month_first:
        issue(warnings, "DATE_READ_MONTH_FIRST", f"The delivery date of {row_list(month_first)} is a text with "
              "no day-first reading; it was read month first (month/day/year).", month_first[0], "delivery_date")
    if missing_date:
        issue(errors, "MISSING_DELIVERY_DATE", f"{len(missing_date)} order line row(s) have no delivery date "
              f"({row_list(missing_date)}).", missing_date[0], "delivery_date")
    if "upc" in columns:
        no_upc = [n for line in order_lines if line.upc is None for n in line.rows]
        if no_upc:
            count = sum(1 for line in order_lines if line.upc is None)
            issue(warnings, "MISSING_UPC", f"{count} order line{'s have' if count != 1 else ' has'} no UPC "
                  f"({row_list(no_upc)}).", min(no_upc), "upc")

    hidden = book.hidden_rows(sheet)
    hidden_count = None if hidden is None else sum(1 for n in data_rows if n in hidden)
    if hidden_count:
        warnings.insert(0, Issue("HIDDEN_ROWS", f"{hidden_count} of the {len(data_rows)} data rows are hidden in "
                                 f"sheet '{sheet}' (a filter, or hidden rows). They are read all the same: the "
                                 "order lines hold every row.", sheet, None, None))

    orders = [line.to_dict() for line in order_lines]
    order_quantity = sum(line.quantity for line in order_lines)
    if not order_lines and not errors:
        issue(errors, "NO_ORDER_LINES", f"Sheet '{sheet}' has no row with a quantity.")
    quantity_header = text(rows[header][columns["quantity"]])
    # the check: the quantity column, added up on its own, against what the rows above were turned into
    file_quantity = _column_quantity(rows, header + 1, columns["quantity"], total_rows)
    failures: list[Issue] = []
    if order_quantity + not_used != file_quantity:
        issue(failures, "FILE_TOTAL", f"The order lines hold {order_quantity:,} units and the unused rows "
              f"{not_used:,}, but column '{_shown(quantity_header)}' of the file adds up to {file_quantity:,}.")
    dates = sorted({line.delivery_date for line in order_lines if line.delivery_date})
    totals = {
        "lines": len(order_lines), "quantity": order_quantity,
        "styles": len({line.style for line in order_lines}), "pos": len({line.po for line in order_lines if line.po}),
        "delivery_dates": len(dates),
        "undated_quantity": sum(line.quantity for line in order_lines if line.delivery_date is None),
    }
    problems = len(errors) + len(failures)
    status = CHECK_FAILED if problems else PASS
    if order_lines:
        when = (f"delivery date {dates[0]}" if len(dates) == 1 else
                f"{len(dates)} delivery dates, {dates[0]} to {dates[-1]}" if dates else "no delivery date")
        head = (f"{totals['lines']:,} order line{'s' if totals['lines'] != 1 else ''}, {order_quantity:,} units: "
                f"{totals['styles']} style{'s' if totals['styles'] != 1 else ''}, {totals['pos']} PO"
                f"{'s' if totals['pos'] != 1 else ''}; {when}. ")
    else:
        head = "No order lines: the file has no usable row. "
    tail = f"{problems} error(s), see errors." if problems else f"No errors ({len(warnings)} warning(s))."

    not_used_columns: list[dict[str, Any]] = []
    if size1_col is not None:
        not_used_columns.append({"header": text(rows[header][size1_col]), "column": column_letter(size1_col)})
    if booking_col is not None:
        not_used_columns.append({"header": text(rows[header][booking_col]), "column": column_letter(booking_col),
                                 "quantity": booking_total})
    return {
        "status": status,
        "message": head + tail,
        "file": book.name,
        "account": account,
        "account_name": account_name,
        "orders": orders,
        "totals": totals,
        "validation": {
            "note": f"The units of every data row of sheet '{sheet}' ({quantity_header}) must equal the units of "
                    "the order lines plus the units of the rows that could not be used.",
            "file_quantity": file_quantity, "order_quantity": order_quantity, "not_used_quantity": not_used,
            "failures": [f.to_dict() for f in failures],
        },
        "errors": [e.to_dict() for e in errors],
        "warnings": [w.to_dict() for w in warnings],
        "source": {
            "sheet": sheet, "header_row": header + 1, "rows": len(data_rows), "hidden_rows": hidden_count,
            "columns": {name: {"header": text(rows[header][columns[name]]), "column": letters[name]}
                        for name in FIELDS if name in columns},
            "not_used": not_used_columns,
        },
        "schema_version": SCHEMA_VERSION,
        "tool": f"dockers-so {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }
