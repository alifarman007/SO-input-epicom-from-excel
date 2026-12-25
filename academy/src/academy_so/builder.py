"""extract_orders: read an Academy Order Commit file and build the JSON-ready report.

The sheet "Complex Pack Item Details" has a row for every item that a PO orders on its own, and one for every pack the item
comes in. An order line is the sum of all the rows of one PO + style + colour + size + delivery date:

- po: PURCHASE ORDER; colour: SUPP DIFF 1; size: DIFF 2; delivery_date: NOT BEFORE;
- style: VPN (Component), never VPN: in a pack row that is the number of the pack ("190512DKRED01P001");
- quantity: Total Item Eaches, never UOP QTY: in a pack row that is the number of packs.

The pack rows and the non-pack rows of an item are both real quantity: every row is added, none is taken for a duplicate.
The sheet "Pivot" is not read.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from datetime import date, datetime, timezone
from typing import Any

from ._version import __version__
from .errors import InputFileError
from .excel import (YEARS, Source, Workbook, cell, column_letter, header_key, is_blank, is_date_value,
                    open_workbook, parse_date, parse_quantity, text)

SCHEMA_VERSION = "1"
PASS, CHECK_FAILED = "PASS", "CHECK FAILED"
SHEET = "Complex Pack Item Details"
IGNORED_SHEET = "Pivot"
HEADER_SEARCH_ROWS = 30
MAX_LISTED = 20                      # parts in a row list, then "and N more"
MAX_SHEETS_SHOWN = 10
MAX_TEXT = 60                        # characters of a cell's text shown in a message, then "…"
# field of an order line: the heading of the column it comes from (all are needed)
COLUMNS = {"po": "PURCHASE ORDER", "style": "VPN (Component)", "colour": "SUPP DIFF 1", "size": "DIFF 2",
           "delivery_date": "NOT BEFORE", "quantity": "Total Item Eaches"}
KEY_FIELDS = ("po", "style", "colour", "size")      # a row without one of these cannot be an order line
NOT_USED = ("VPN", "UOP QTY")        # columns that look like the style and the quantity, but are not
# columns that are only looked at to check the rows (a file without them is read all the same)
CHECKED = {"location": "LOCATION", "item": "ITEM", "pack": "PACK INDICATOR", "pack_item": "PACK ITEM",
           "units_per_pack": "PACK QTY BREAKOUT", "packs": "Pack Order Packs"}
SAME_ROW = ("item", "location", "pack_item")        # with the PO and the date: what tells two rows apart (all are needed)
PACK_ROW = "packitem"                # PACK INDICATOR of a pack row, as header_key gives it (the others: NON PACK ITEM)
# the label of a total row: a text that ends with the word Total (or TTL), or "Total Qty" and the like
_TOTAL_LABEL = re.compile(r"(?:.*\b)?(?:(?:sub-?)?totals?|ttl)(?:\s+(?:qty|quantity|units|pcs|pieces|eaches))?\s*:?",
                          re.IGNORECASE)
# a word that no PO and no size has: "TOTAL_QTY", "Total 6 sizes", "SUM" (a style or a colour may: "Total Eclipse Plaid")
_TOTAL_WORD = re.compile(r"total|\bttl\b|\bsum\b", re.IGNORECASE)
_LETTER_SIZE = re.compile(r"(?:(\d)\s*X|(X*))[\s.-]*(SMALL|MEDIUM|LARGE|S|M|L)", re.IGNORECASE)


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
    po: str
    style: str
    colour: str
    size: str
    delivery_date: date | None
    quantity: int = 0

    def to_dict(self) -> dict[str, Any]:
        return {"po": self.po, "style": self.style, "colour": self.colour, "size": self.size,
                "delivery_date": self.delivery_date.isoformat() if self.delivery_date else None,
                "quantity": self.quantity}


def extract_orders(source: Source, *, name: str | None = None) -> dict[str, Any]:
    """Read an Academy Order Commit file (a path, bytes or a binary file) and return the report.

    ``name``: the file name shown in the report (for uploaded bytes). Raises InputFileError when the file cannot be read
    or is not the expected file; every other problem is reported inside the result ("CHECK FAILED").
    """
    book = open_workbook(source, name=name)
    try:
        return build_report(book)
    finally:
        book.close()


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
    """True for the label of a total row: "Total", "Grand Total", "13356579 Total" (Excel names a subtotal row so),
    "Total Qty", "TTL". A text that only has the word in it ("Total Eclipse Plaid") is no label."""
    return (isinstance(value, str) and any(word in value.lower() for word in ("total", "ttl"))
            and _TOTAL_LABEL.fullmatch(" ".join(value.split())) is not None)


def _total_label(row: list[Any], po: str, style: str, colour: str, size: str) -> str | None:
    """The text that makes the row a total row; None for every other row. ``row``: its cells, up to the end of the table.

    A sum typed under the sizes of a PO is no order line, even when the rest of the row is filled in like one. In the size,
    in the PO, and in a row that has no PO, style, colour and size, the word is enough ("Total 6 sizes"); in any other cell
    the whole text must be a total label, as a colour may be "Total Eclipse Plaid"."""
    for value in (size, po):
        if _TOTAL_WORD.search(value):
            return value
    says_total = is_total_label if po or style or colour or size else _TOTAL_WORD.search
    return next((text(value) for value in row if isinstance(value, str) and says_total(value)), None)


def size_rank(size: str) -> int:
    """Letter sizes in wearing order (XSMALL, SMALL, MEDIUM, LARGE, XLARGE, XXLARGE; also XS, S, M, L, XL, 2XL); every
    other size ("32X30") comes after them and keeps its place in the file."""
    match = _LETTER_SIZE.fullmatch(size)
    if match is None:
        return 1000
    x = int(match[1]) if match[1] else len(match[2])
    letter = match[3][0].upper()
    if letter == "M":
        return 1000 if x else 100
    return 99 - x if letter == "S" else 101 + x


def _shown(value: Any) -> str:
    """The text of a cell for a message: at most MAX_TEXT characters."""
    shown = text(value)
    return shown if len(shown) <= MAX_TEXT else shown[:MAX_TEXT] + "…"


def _number(value: Any) -> int | None:
    """A quantity, or None when the cell holds none."""
    try:
        return parse_quantity(value)
    except ValueError:
        return None


# --- finding the sheet ---------------------------------------------------------------------------

def _find(keys: list[str], wanted: dict[str, str]) -> dict[str, int]:
    """field -> column index, for the fields of ``wanted`` whose heading is in the row (``keys``: its header_keys)."""
    return {name: keys.index(header_key(heading)) for name, heading in wanted.items() if header_key(heading) in keys}


def _find_header(rows: list[list[Any]]) -> tuple[int, dict[str, int]] | tuple[None, list[str]]:
    """(header row index, columns) of the first row with every column of COLUMNS; else (None, the columns that the
    best row lacks)."""
    best = list(COLUMNS)
    for r, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        columns = _find([header_key(value) for value in row], COLUMNS)
        missing = [name for name in COLUMNS if name not in columns]
        if not missing:
            return r, columns
        if len(missing) < len(best):
            best = missing
    return None, best


def _sheet_list(book: Workbook, names: list[str]) -> str:
    """'A', 'B' (hidden): at most MAX_SHEETS_SHOWN, then 'and N more'."""
    shown = ", ".join(f"'{name}'{' (hidden)' if name in book.hidden_sheets else ''}" for name in names[:MAX_SHEETS_SHOWN])
    return shown + (f" and {len(names) - MAX_SHEETS_SHOWN} more" if len(names) > MAX_SHEETS_SHOWN else "")


def _locate(book: Workbook) -> tuple[str, list[list[Any]], int, dict[str, int]]:
    """(the sheet, its rows, the header row index, the columns). The sheet "Complex Pack Item Details" when the workbook
    has one: no other sheet is read then. Without it (it was renamed): the only sheet with the order columns, but never the
    sheet "Pivot". When several have them, the order may be split over them, or some are old copies: that is not guessed,
    the file is refused."""
    wanted = book.find_sheet(SHEET)
    others = [name for name in book.sheet_names if header_key(name) != header_key(IGNORED_SHEET)]
    fits: list[tuple[str, list[list[Any]], int, dict[str, int]]] = []
    closest: tuple[str, list[str]] | None = None                # sheet, the columns it lacks
    for sheet in ([wanted] if wanted else others):
        rows = book.read(sheet)
        header, found = _find_header(rows)
        if header is not None:
            fits.append((sheet, rows, header, found))      # type: ignore[arg-type]
        elif closest is None or len(found) < len(closest[1]):
            closest = (sheet, list(found))
    if len(fits) == 1:
        return fits[0]
    if fits:
        raise InputFileError(f"'{book.name}' has no sheet '{SHEET}', and {len(fits)} other sheets have the order columns: "
                             f"{_sheet_list(book, [fit[0] for fit in fits])}. Put the whole order in one sheet, name it "
                             f"'{SHEET}' and use the file again.")
    columns = f"the order columns ({', '.join(COLUMNS.values())}) in its first {HEADER_SEARCH_ROWS} rows"
    ask = f"Is this the Academy Order Commit file (sheet '{SHEET}')?"
    lacks = ", ".join(COLUMNS[name] for name in closest[1]) if closest and len(closest[1]) < len(COLUMNS) else ""
    if wanted:
        why = f": it lacks the column(s) {lacks}" if lacks else ""
        raise InputFileError(f"Sheet '{wanted}' of '{book.name}' has no header row with {columns}{why}. {ask}")
    near = f" The closest is sheet '{closest[0]}': it lacks the column(s) {lacks}." if closest and lacks else ""
    raise InputFileError(f"'{book.name}' has no sheet '{SHEET}', and no other sheet has a header row with {columns}. "
                         f"Sheets: {_sheet_list(book, book.sheet_names) or 'none'}.{near} {ask}")


# --- the report ----------------------------------------------------------------------------------

def build_report(book: Workbook) -> dict[str, Any]:
    """Read the order sheet of ``book`` and build the report (see the package README)."""
    sheet, rows, header, columns = _locate(book)
    keys = [header_key(value) for value in rows[header]]
    # the table ends at the first column without a heading: a note or a pivot table beside it is no part of the order
    width = next((c for c in range(max(columns.values()) + 1, len(keys)) if not keys[c]), len(keys))
    checked = _find(keys[:width], CHECKED)
    letters = {name: column_letter(c) for name, c in columns.items()}
    errors: list[Issue] = []
    warnings: list[Issue] = []

    def issue(kind: list[Issue], code: str, message: str, row: int | None = None,
              field_name: str | None = None) -> None:
        where = f"{letters[field_name]}{row}" if row is not None and field_name in letters else None
        kind.append(Issue(code, message, sheet, row, where))

    if header_key(sheet) != header_key(SHEET):
        others = [name for name in book.sheet_names if name != sheet and header_key(name) != header_key(IGNORED_SHEET)]
        if others or sheet in book.hidden_sheets:      # part of the order, or its new copy, may be in one of them
            issue(warnings, "OTHER_SHEET", f"There is no sheet '{SHEET}': {_sheet_list(book, [sheet])} was read, the only "
                  f"one with the order columns. Not read: {_sheet_list(book, others) or 'none'}.")

    bad_cells = book.error_cells(sheet)          # {"L4": "#DIV/0!"}: calamine reads an Excel error as an empty cell

    def value_of(name: str, row: list[Any], number: int) -> Any:
        """The cell of a field; "#DIV/0!" for one that shows an Excel error (it is no blank cell)."""
        return bad_cells.get(f"{letters[name]}{number}", cell(row, columns[name]))

    lines: dict[tuple, Line] = {}
    data_rows: list[int] = []
    total_rows: set[int] = set()
    typed_totals: list[tuple[int, int, str]] = []       # total rows filled in like an order line: row, quantity, label
    not_used = pack_rows = pack_quantity = 0
    blank_qty: list[int] = []
    missing_date: list[int] = []
    guessed: list[tuple[int, str, date]] = []           # row, the text, the date it was read as
    pack_differs: list[tuple[int, int, int, int]] = []  # row, quantity, units per pack, packs
    seen: set[tuple] = set()
    repeated: list[tuple[int, int]] = []                # row, quantity
    tells_repeats = all(name in checked for name in SAME_ROW)     # (without PACK ITEM, a pack and its item look the same)

    for r in range(header + 1, len(rows)):
        row, number = rows[r], r + 1
        po, style, colour, size = (text(value_of(name, row, number)) for name in KEY_FIELDS)
        raw_qty = value_of("quantity", row, number)
        if not (style or colour or size or not is_blank(raw_qty)):
            continue                                              # a spacer or trailing row
        label = _total_label(row[:width], po, style, colour, size)
        if label:
            total_rows.add(number)
            if any(value and value != label for value in (style, colour, size)):
                typed_totals.append((number, _number(raw_qty) or 0, label))
            continue                                              # "Grand Total", "13356579 Total"
        data_rows.append(number)
        if is_blank(raw_qty):
            if style and colour and size:
                blank_qty.append(number)
            continue
        quantity = _number(raw_qty)
        if quantity is None:
            issue(errors, "INVALID_NUMBER", f"Row {number}: the quantity {_shown(raw_qty)!r} is not a whole "
                  "number of 0 or more.", number, "quantity")
            continue
        if quantity == 0:
            continue                                              # not ordered
        lacks = [name for name, value in zip(KEY_FIELDS, (po, style, colour, size))
                 if not value or f"{letters[name]}{number}" in bad_cells]
        if lacks:
            not_used += quantity
            hint = " If it is a total row, write 'Total' in it or remove it." if len(lacks) == len(KEY_FIELDS) else ""
            issue(errors, "MISSING_VALUE", f"Row {number}: no {', no '.join(COLUMNS[name] for name in lacks)} for "
                  f"{quantity:,} units; the row is not used.{hint}", number, lacks[0])
            continue
        raw_size = cell(row, columns["size"])
        if is_date_value(raw_size) or (isinstance(raw_size, (int, float)) and parse_date(raw_size)[0]):
            not_used += quantity
            issue(errors, "INVALID_SIZE", f"Row {number}: the size is a date ({size}), as Excel makes of a size like "
                  f"10-12; the row ({quantity:,} units) is not used. Type the size again as a text.", number, "size")
            continue
        raw_date = value_of("delivery_date", row, number)
        delivery: date | None = None
        if is_blank(raw_date):
            missing_date.append(number)
        else:
            delivery, guess = parse_date(raw_date, date_1904=book.date_1904)
            if delivery is None:
                issue(errors, "INVALID_DATE", f"Row {number}: the delivery date {_shown(raw_date)!r} is not a date "
                      f"from {YEARS[0]} to {YEARS[1]} (a text date is read month first: 6/25/2027).", number,
                      "delivery_date")
            elif guess:
                guessed.append((number, _shown(raw_date), delivery))
        key = (po, style, colour, size, delivery)
        line = lines.setdefault(key, Line(*key))
        line.quantity += quantity                                 # pack and non-pack rows: all of them count
        if "pack" in checked and header_key(cell(row, checked["pack"])) == PACK_ROW:
            pack_rows += 1
            pack_quantity += quantity
            per_pack, packs = (_number(cell(row, checked.get(name))) for name in ("units_per_pack", "packs"))
            if per_pack is not None and packs is not None and per_pack * packs != quantity:
                pack_differs.append((number, quantity, per_pack, packs))
        same = (po, delivery, *(text(cell(row, checked.get(name))) for name in SAME_ROW))
        if tells_repeats and same[2]:                             # (a row without an ITEM: not told)
            if same in seen:
                repeated.append((number, quantity))
            seen.add(same)

    def read_as(name: str, value: Any) -> Any:
        """What a cell is read as: a date and its Excel number (pasted as a value) are the same, and so are 5 and "5"."""
        found = (parse_date(value, date_1904=book.date_1904)[0] if name == "delivery_date" else
                 _number(value) if name == "quantity" else None)
        return text(value) if found is None else found

    # a column, or the whole table, copied to revise it there: which of the two is right is not guessed
    beside = _find(keys[width:], COLUMNS)
    second_table = len(beside) == len(COLUMNS)
    if second_table:
        issue(errors, "HEADING_TWICE", "The sheet has a second table with the order columns beside the first (from column "
              f"{column_letter(width + min(beside.values()))} on). Only the first is read. Delete the table that is not to "
              "be used.", header + 1)
    for name, heading in {} if second_table else COLUMNS.items():
        twice = [c for c, key in enumerate(keys) if key == header_key(heading)]
        differ = next((n for n in data_rows if len({read_as(name, cell(rows[n - 1], c)) for c in twice}) > 1), None)
        if differ is not None:
            values = " and ".join(_shown(cell(rows[differ - 1], c)) or "blank" for c in twice)
            issue(errors, "HEADING_TWICE", f"'{heading}' is the heading of columns "
                  f"{' and '.join(map(column_letter, twice))}, and they are not the same (row {differ}: {values}). "
                  f"Column {letters[name]} is read. Delete the column that is not to be used, or give it another "
                  "heading.", header + 1, name)
    if typed_totals:
        number, _, label = typed_totals[0]
        issue(warnings, "TOTAL_ROWS", f"{len(typed_totals)} row(s) with a style, colour or size are totals, not order "
              f"lines, and are not counted ({row_list([t[0] for t in typed_totals])}; "
              f"{sum(t[1] for t in typed_totals):,} units). Row {number} says '{_shown(label)}'.", number, "quantity")
    if repeated:
        again = [number for number, _ in repeated]
        issue(warnings, "DUPLICATE_ROWS", f"{len(again)} row(s) have the same PO, location, pack and item as a row above "
              f"them ({row_list(again)}; {sum(q for _, q in repeated):,} units). They are counted, as every row is: if "
              "they were pasted twice, delete them and use the file again.", again[0], "quantity")
    if pack_differs:
        number, quantity, per_pack, packs = pack_differs[0]
        issue(warnings, "PACK_QUANTITY", f"{len(pack_differs)} pack row(s) have a {COLUMNS['quantity']} that is not "
              f"{CHECKED['units_per_pack']} x {CHECKED['packs']} ({row_list([p[0] for p in pack_differs])}; row {number}: "
              f"{quantity:,}, not {per_pack:,} x {packs:,} = {per_pack * packs:,}). The order lines use "
              f"{COLUMNS['quantity']}.", number, "quantity")
    if blank_qty:
        issue(warnings, "BLANK_QUANTITY", f"{len(blank_qty)} row(s) have a style, colour and size but no quantity "
              f"({row_list(blank_qty)}): no units are counted for them.", blank_qty[0], "quantity")
    if guessed:
        number, shown, read_as = guessed[0]
        issue(warnings, "DATE_READ_MONTH_FIRST", f"The delivery date of {row_list([g[0] for g in guessed])} is a text, "
              f"not an Excel date. It was read month first, as in the US: {shown!r} is {read_as}. Check it.", number,
              "delivery_date")
    if missing_date:
        issue(errors, "MISSING_DELIVERY_DATE", f"{len(missing_date)} order line row(s) have no delivery date "
              f"({row_list(missing_date)}).", missing_date[0], "delivery_date")
    hidden = book.hidden_rows(sheet)
    hidden_count = None if hidden is None else sum(1 for n in data_rows if n in hidden)
    if hidden_count:
        warnings.insert(0, Issue("HIDDEN_ROWS", f"{hidden_count} of the {len(data_rows)} data rows are hidden in "
                                 f"sheet '{sheet}' (a filter, or hidden rows). They are read all the same: the "
                                 "order lines hold every row.", sheet, None, None))

    # the POs, styles and colours in file order; the letter sizes of each from the smallest to the largest (in the file,
    # the pack rows come first, and a pack need not have every size)
    blocks: dict[tuple, int] = {}
    for line in lines.values():
        blocks.setdefault((line.po, line.style, line.colour, line.delivery_date), len(blocks))
    order_lines = sorted(lines.values(), key=lambda line: (
        blocks[(line.po, line.style, line.colour, line.delivery_date)], size_rank(line.size)))
    order_quantity = sum(line.quantity for line in order_lines)
    if not order_lines and not errors:
        issue(errors, "NO_ORDER_LINES", f"Sheet '{sheet}' has no row with a quantity.")
    # the check: the quantity column, added up on its own, against what the rows above were turned into, so that a row
    # the reader loses does not go unseen
    file_quantity = sum(_number(cell(rows[r], columns["quantity"])) or 0
                        for r in range(header + 1, len(rows)) if r + 1 not in total_rows)
    quantity_header = text(rows[header][columns["quantity"]])
    failures: list[Issue] = []
    if order_quantity + not_used != file_quantity:
        issue(failures, "FILE_TOTAL", f"The order lines hold {order_quantity:,} units and the unused rows "
              f"{not_used:,}, but column '{_shown(quantity_header)}' of the file adds up to {file_quantity:,}.")
    dates = sorted({line.delivery_date for line in order_lines if line.delivery_date})
    totals = {
        "lines": len(order_lines), "quantity": order_quantity,
        "styles": len({line.style for line in order_lines}), "pos": len({line.po for line in order_lines}),
        "delivery_dates": len(dates),
        "undated_quantity": sum(line.quantity for line in order_lines if line.delivery_date is None),
    }
    problems = len(errors) + len(failures)
    if order_lines:
        when = (f"delivery date {dates[0]}" if len(dates) == 1 else
                f"{len(dates)} delivery dates, {dates[0]} to {dates[-1]}" if dates else "no delivery date")
        packed = f" ({order_quantity - pack_quantity:,} non-pack + {pack_quantity:,} in packs)" if pack_rows else ""
        head = (f"{totals['lines']:,} order line{'s' if totals['lines'] != 1 else ''}, {order_quantity:,} units{packed}: "
                f"{totals['styles']} style{'s' if totals['styles'] != 1 else ''}, {totals['pos']} PO"
                f"{'s' if totals['pos'] != 1 else ''}; {when}. ")
    else:
        head = "No order lines: the file has no usable row. "
    tail = f"{problems} error(s), see errors." if problems else f"No errors ({len(warnings)} warning(s))."
    return {
        "status": CHECK_FAILED if problems else PASS,
        "message": head + tail,
        "file": book.name,
        "orders": [line.to_dict() for line in order_lines],
        "totals": totals,
        "validation": {
            "note": f"The units of every data row of sheet '{sheet}' ({quantity_header}, pack and non-pack rows) must "
                    "equal the units of the order lines plus the units of the rows that could not be used.",
            "file_quantity": file_quantity, "order_quantity": order_quantity, "not_used_quantity": not_used,
            "failures": [f.to_dict() for f in failures],
        },
        "errors": [e.to_dict() for e in errors],
        "warnings": [w.to_dict() for w in warnings],
        "source": {
            "sheet": sheet, "header_row": header + 1, "rows": len(data_rows), "hidden_rows": hidden_count,
            "pack_rows": pack_rows, "pack_quantity": pack_quantity,
            "columns": {name: {"header": text(rows[header][column]), "column": letters[name]}
                        for name, column in columns.items()},
            "not_used": [{"header": text(rows[header][column]), "column": column_letter(column)}
                         for column in _find(keys[:width], {name: name for name in NOT_USED}).values()],
        },
        "schema_version": SCHEMA_VERSION,
        "tool": f"academy-so {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }
