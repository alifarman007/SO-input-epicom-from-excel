"""extract_orders: read a Kiabi order file and build the JSON-ready report.

The file is the order of one style: one row per shipment and colour, below two heading rows and a total row ("Report").
An order line is made of:

- shipment: Shipment; delivery_date: FCR Negotiated Date (*). Both are merged over the colour rows of the shipment,
  so only its first row has them;
- style: not in the sheet, the caller gives it (see style.py);
- colour: Colorway;
- size and quantity: Purchase Plan Size Breakdown Qty, e.g. "34:190; 40:278" (size 34: 190 units, size 40: 278).

The quantity that counts is Supplier Confirmed Qty: the sizes of a row must add up to it, and a row with 0 there is no
order. The Supply Plan columns are not read (where Kiabi changed its plan and the supplier did not accept it yet, they
differ from what is confirmed, and so do the sizes).

The columns are found by their headings: they are not in the same place in every file (the size breakdown is column
AC in one and AI in another).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from typing import Any

from ._version import __version__
from .errors import InputFileError
from .excel import (Source, Workbook, cell, column_letter, date_order, header_key, is_blank, open_workbook, parse_date,
                    parse_quantity, reads_two_ways, text)
from .style import choose_style

SCHEMA_VERSION = "1"
PASS, CHECK_FAILED = "PASS", "CHECK FAILED"
HEADER_SEARCH_ROWS = 30
MAX_LISTED = 20                      # parts in a row list, then "and N more"
MAX_OFF_ROWS = 10                    # rows or shipments named one by one in a message, then "and N more"
MAX_SHEETS_SHOWN = 10
MAX_TEXT = 60                        # characters of a cell's text shown in a message, then "…"
# field: headings in header_key form (preferred first)
FIELDS = {
    "shipment": ("shipment",),
    "colour": ("colorway", "colourway"),
    "sizes": ("purchaseplansizebreakdownqty", "sizebreakdownqty", "sizebreakdown"),
    "delivery_date": ("fcrnegotiateddate",),
    "confirmed": ("supplierconfirmedqty",),
    "shipment_total": ("supplierconfirmedtotalqty",),
    "pending": ("pendingforsupplieraccept",),
}
REQUIRED = ("shipment", "colour", "sizes", "delivery_date", "confirmed")
LABELS = {"shipment": "Shipment", "colour": "Colorway", "sizes": "Purchase Plan Size Breakdown Qty",
          "delivery_date": "FCR Negotiated Date (*)", "confirmed": "Supplier Confirmed Qty",
          "shipment_total": "Supplier Confirmed Total Qty"}
# the label of a total row: Kiabi's "Report", a text that ends with the word Total ("Grand Total"; Excel's Subtotal writes
# "007 Total"), or "Total Qty" and the like
_TOTAL_LABEL = re.compile(r"report|(?:.*\b)?(?:sub-?)?totals?(?:\s+(?:qty|quantity|units|pcs|pieces))?\s*:?", re.IGNORECASE)
WHOLE_FILE = frozenset({"report", "total", "totals", "grandtotal"})      # the labels (header_key) of a whole file's total
_LETTER_SIZES = {name: rank for rank, names in enumerate((
    ("XXXS", "3XS"), ("XXS", "2XS"), ("XS",), ("S",), ("M",), ("L",), ("XL",), ("XXL", "2XL"), ("XXXL", "3XL"),
    ("XXXXL", "4XL"), ("XXXXXL", "5XL"), ("6XL",))) for name in names}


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
    shipment: str | None
    style: str
    colour: str
    size: str
    delivery_date: date | None
    quantity: int = 0

    def to_dict(self) -> dict[str, Any]:
        return {"shipment": self.shipment, "style": self.style, "colour": self.colour, "size": self.size,
                "delivery_date": self.delivery_date.isoformat() if self.delivery_date else None,
                "quantity": self.quantity}


@dataclass(frozen=True)
class DateCell:
    """A delivery date as a cell of the file gives it."""

    row: int
    day: date | None                                        # None: the cell is no date
    shown: str
    month_first: bool                                       # a text that was read month first
    two_ways: bool                                          # a text with two readings, in a file that has both


@dataclass
class Shipment:
    """The rows of one shipment, one below the other."""

    number: str | None = None
    total: int | None = None                                # its own Supplier Confirmed Total Qty
    confirmed: int = 0                                      # what its rows add up to (Supplier Confirmed Qty)
    rows: list[int] = field(default_factory=list)
    dates: list[DateCell] = field(default_factory=list)     # the dates in its rows, each once
    ordered: bool = False                                   # it has order lines
    loose: list[int] = field(default_factory=list)          # rows with order lines that nothing but their place puts here


# --- small helpers ---------------------------------------------------------------------------------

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


def parse_sizes(value: Any) -> list[tuple[str, int]]:
    """'34:190; 40:278' -> [('34', 190), ('40', 278)], in the order of the cell. Raises ValueError, with the part
    that is not 'size:quantity', for anything else."""
    if not isinstance(value, str):                        # e.g. "34:19" typed in Excel, which makes it a time
        raise ValueError(_shown(value))
    found: list[tuple[str, int]] = []
    for part in re.split(r"[;\n]", value):
        if not part.strip():
            continue                                      # after the last ";"
        size, _, quantity = part.partition(":")
        size = text(size)
        try:
            if not size:
                raise ValueError(part)
            found.append((size, parse_quantity(quantity)))
        except ValueError:
            raise ValueError(_shown(part)) from None
    return found


def size_order(size: str) -> tuple[int, int, str]:
    """A sort key that puts sizes in their usual order: XS S M L XL, then by number (34 36 38, 3A 4A 10A). An age in
    months comes before one in years (18M, 2A); any other size comes last."""
    key = size.upper()
    if key in _LETTER_SIZES:
        return 0, _LETTER_SIZES[key], key
    match = re.match(r"(\d{1,6})\s*([A-Z]*)", key)
    if match:
        return 1, int(match[1]) * (12 if match[2] in ("A", "ANS", "Y") else 1), key
    return 2, 0, key


def is_total_label(value: Any) -> bool:
    """True for the label of a total row ("Report", "Grand Total", "007 Total", "Total Qty"); a colour that only has the
    word in it ("TOTAL ECLIPSE") is none."""
    return isinstance(value, str) and _TOTAL_LABEL.fullmatch(" ".join(value.split())) is not None


def _shown(value: Any) -> str:
    """The text of a cell for a message: at most MAX_TEXT characters."""
    shown = text(value)
    return shown if len(shown) <= MAX_TEXT else shown[:MAX_TEXT] + "…"


def _number(value: Any) -> int | None:
    """A cell's whole number of 0 or more, or None."""
    try:
        return parse_quantity(value)
    except ValueError:
        return None


# --- finding the sheet -----------------------------------------------------------------------------

def _find_header(rows: list[list[Any]]) -> tuple[int, dict[str, int]] | tuple[None, list[str]]:
    """(the index of the last heading row, the columns) of the first place with every required heading; else (None,
    the headings that the best place lacks). The headings take two rows: the shipment's own are in the first one,
    those of its orders (Colorway ...) in the second. All of them in one row works too."""
    best: list[str] = list(REQUIRED)
    above: list[str] = []
    for r, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        keys = [header_key(value) for value in row]
        columns: dict[str, int] = {}
        for name, aliases in FIELDS.items():
            place = next((line.index(alias) for line in (keys, above) for alias in aliases if alias in line), None)
            if place is not None:
                columns[name] = place
        missing = [name for name in REQUIRED if name not in columns]
        if not missing:
            return r, columns
        if len(missing) < len(best):
            best = missing
        above = keys
    return None, best


def _locate(book: Workbook) -> tuple[str, list[list[Any]], int, dict[str, int], list[str]]:
    """(the sheet, its rows, the index of its last heading row, the columns, the other sheets that have the order
    headings too). The first sheet with the headings is read; a hidden sheet only when no other one has them."""
    found: tuple[str, list[list[Any]], int, dict[str, int]] | None = None
    more: list[str] = []
    closest: tuple[str, list[str]] | None = None          # a sheet, the headings it lacks
    for sheet in book.sheet_names:
        rows = book.read(sheet)
        header, columns = _find_header(rows)
        if header is None:
            if closest is None or len(columns) < len(closest[1]):
                closest = (sheet, list(columns))
        elif found is None:
            found = (sheet, rows, header, columns)        # type: ignore[assignment]
        else:
            more.append(sheet)
    if found is not None:
        return *found, more
    names = ", ".join(f"'{n}'" for n in book.sheet_names[:MAX_SHEETS_SHOWN])
    if len(book.sheet_names) > MAX_SHEETS_SHOWN:
        names += f" and {len(book.sheet_names) - MAX_SHEETS_SHOWN} more"
    near = ""
    if closest and len(closest[1]) < len(REQUIRED):
        near = f" The closest is sheet '{closest[0]}': it lacks {', '.join(LABELS[n] for n in closest[1])}."
    raise InputFileError(f"No sheet of '{book.name}' has the headings {', '.join(LABELS[n] for n in REQUIRED)} in its "
                         f"first {HEADER_SEARCH_ROWS} rows. Sheets: {names or 'none'}.{near} Is this the Kiabi Order "
                         "Commit file of a style?")


def is_order_file(source: Source) -> bool:
    """True when a sheet has the headings of a Kiabi order file. False for any other file; it never raises."""
    try:
        book = open_workbook(source)
        try:
            _locate(book)
            return True
        finally:
            book.close()
    except Exception:
        return False


# --- the report ------------------------------------------------------------------------------------

def extract_orders(source: Source, *, name: str | None = None, style: str | None = None) -> dict[str, Any]:
    """Read a Kiabi order file (a path, bytes or a binary file) and return the report.

    ``name``: the file name shown in the report (for uploaded bytes). ``style``: the style number of the file, which
    is not in the sheet; what comes after an @ is left out. None or "": the one in the file name, when it has one.
    Raises StyleMissingError when there is neither, StyleError for one that cannot be a style number, InputFileError
    when the file cannot be read or is not the expected file; every other problem is reported inside the result
    ("CHECK FAILED").
    """
    book = open_workbook(source, name=name)
    try:
        place = _locate(book)             # first: that it is not a Kiabi file is said before a style is asked for
        return _build(book, place, *choose_style(style, book.name))
    finally:
        book.close()


def _build(book: Workbook, place: tuple[str, list[list[Any]], int, dict[str, int], list[str]], style: str,
           style_in_file_name: str | None) -> dict[str, Any]:
    """The report of an open workbook, for the style number ``style`` (see the package README)."""
    sheet, rows, header, columns, more_sheets = place
    letters = {name: column_letter(c) for name, c in columns.items()}
    headings = {name: _heading(rows, header, c) for name, c in columns.items()}
    errors: list[Issue] = []
    warnings: list[Issue] = []

    def issue(kind: list[Issue], code: str, message: str, row: int | None = None,
              field_name: str | None = None) -> None:
        where = f"{letters[field_name]}{row}" if row is not None and field_name in letters else None
        kind.append(Issue(code, message, sheet, row, where))

    bad_cells = book.error_cells(sheet)          # {"L4": "#DIV/0!"}: calamine reads an Excel error as an empty cell

    def value_at(row: list[Any], number: int, name: str) -> Any:
        value = cell(row, columns.get(name))
        return bad_cells.get(f"{letters[name]}{number}", value) if bad_cells and name in columns else value

    lines: dict[tuple, Line] = {}
    shipment = Shipment()                        # the shipment of the row being read
    shipments = [shipment]
    # the shipment's cells are merged over its rows: these blocks, and the rows that they join to the row above
    blocks = [(top, bottom) for top, bottom in book.merged_blocks(sheet, [columns[name] for name in (
        "shipment", "delivery_date", "shipment_total") if name in columns]) if top > header]
    joined = {r for top, bottom in blocks for r in range(top + 1, bottom + 1)}
    order = date_order(cell(row, columns["delivery_date"]) for row in rows[header + 1:])
    data_rows: list[int] = []
    total_rows: set[int] = set()
    whole_file: list[tuple[int, int]] = []       # (row, units) of the total rows of the whole file ("Report")
    not_used = 0                                 # confirmed units of the rows that could not be used
    no_sizes: list[tuple[int, int]] = []         # (row, units) with confirmed units, but without sizes
    not_confirmed: list[int] = []                # rows with nothing confirmed: no order
    confirmed_empty = False                      # one of them has an empty cell, not a 0
    not_confirmed_sizes = 0                      # what their sizes add up to
    off_rows: list[tuple[int, str, int, int]] = []       # sizes that do not add up: row, colour, their sum, confirmed
    pending: set[int] = set()                    # rows that the file marks "Pending For Supplier Accept"
    used_dates: dict[int, tuple[DateCell, str]] = {}     # row -> the date cell and shipment, of the order lines only
    undated: list[int] = []
    two_dates: list[int] = []
    no_shipment: list[int] = []
    colour_rows: dict[tuple, list[tuple[int, tuple]]] = {}     # (shipment, colour, date) -> its rows, each with its sizes
    confirmed_total = since_total = 0            # confirmed units so far: of the file, since the last total row

    for r in range(header + 1, len(rows)):
        row, number = rows[r], r + 1
        own = text(value_at(row, number, "shipment"))
        raw_date = value_at(row, number, "delivery_date")
        colour = text(value_at(row, number, "colour"))
        raw_sizes = value_at(row, number, "sizes")
        raw_confirmed = value_at(row, number, "confirmed")
        confirmed = _number(raw_confirmed)

        # a total row: it has a total label, or it is a bare sum of the rows above it (Excel's AutoSum). A label in the
        # Colorway cell needs that sum too (or no quantity at all): "NOIR TOTAL" may be a colour
        if is_blank(raw_sizes) and (not colour or is_total_label(colour)):
            labels = [value for value in row if is_total_label(value)]
            is_sum = confirmed in (confirmed_total, since_total)
            bare_sum = confirmed and is_sum and not own and is_blank(raw_date) and r not in joined
            if bare_sum or labels and (not colour or is_sum or confirmed is None):
                total_rows.add(number)
                since_total = 0
                if confirmed is not None and any(header_key(label) in WHOLE_FILE for label in labels):
                    whole_file.append((number, confirmed))
                continue

        # whose shipment it is. The number, date and total are in the shipment's first row; the rows below it are blank
        # there, or repeat them. Where the cells are merged, a row without a number that no block joins to the row above
        # is the rest of a shipment whose first row was deleted
        total = _number(value_at(row, number, "shipment_total"))
        rest = bool(blocks) and not own and r not in joined
        if (own and own != shipment.number) or rest or (total is not None and total != shipment.total):
            shipment = Shipment(own or None, total)
            shipments.append(shipment)
        given = shipment.dates[0] if len(shipment.dates) == 1 else None          # its delivery date
        if not is_blank(raw_date):
            day, how = parse_date(raw_date, date_1904=book.date_1904, month_first=order == "month")
            given = DateCell(number, day, _shown(raw_date), how == "month/day/year", order == "both" and reads_two_ways(raw_date))
            if day not in [known.day for known in shipment.dates]:
                shipment.dates.append(given)
        day = given.day if given else None

        if not colour and is_blank(raw_sizes):
            if confirmed:
                not_used += confirmed
                issue(errors, "MISSING_VALUE", f"Row {number}: {confirmed:,} units in '{headings['confirmed']}' but no colour "
                      "and no sizes; the row is not used. If it is a total row, write 'Total' in its Shipment cell or remove "
                      "it.", number, "colour")
            continue                                               # a blank row
        data_rows.append(number)
        shipment.rows.append(number)
        shipment.confirmed += confirmed or 0
        confirmed_total += confirmed or 0
        since_total += confirmed or 0
        if text(value_at(row, number, "pending")).upper() in ("Y", "YES", "TRUE"):
            pending.add(number)
        for name in ("shipment", "colour"):
            if f"{letters[name]}{number}" in bad_cells:
                issue(errors, "INVALID_VALUE", f"Row {number}: the {headings[name]} cell shows the Excel error "
                      f"{bad_cells[f'{letters[name]}{number}']}.", number, name)
        if confirmed is None and not is_blank(raw_confirmed):
            issue(errors, "INVALID_NUMBER", f"Row {number}: '{headings['confirmed']}' {_shown(raw_confirmed)!r} is not a whole "
                  "number of 0 or more; the row is not used.", number, "confirmed")
            continue
        if confirmed is None and not is_blank(raw_sizes):
            issue(errors, "MISSING_VALUE", f"Row {number}: {_shown(colour) or 'no colour'} has sizes but no "
                  f"'{headings['confirmed']}'; the row is not used.", number, "confirmed")
            continue
        if not confirmed:                                          # nothing confirmed: no order, whatever its sizes say
            not_confirmed.append(number)
            confirmed_empty = confirmed_empty or confirmed is None
            try:
                not_confirmed_sizes += sum(units for _, units in parse_sizes(raw_sizes))
            except ValueError:
                pass
            continue
        if is_blank(raw_sizes):
            not_used += confirmed
            no_sizes.append((number, confirmed))
            continue
        try:
            sizes = parse_sizes(raw_sizes)
        except ValueError as exc:
            not_used += confirmed
            issue(errors, "INVALID_SIZES", f"Row {number}: the size breakdown has {str(exc)!r}, which is not "
                  "'size:quantity' (as in 34:190; 40:278); the row is not used.", number, "sizes")
            continue
        if not colour:
            not_used += confirmed
            issue(errors, "MISSING_VALUE", f"Row {number}: no colour for {confirmed:,} units; the row is not used.", number,
                  "colour")
            continue
        units = sum(quantity for _, quantity in sizes)
        if units != confirmed:
            off_rows.append((number, colour, units, confirmed))
        ordered = [(size, quantity) for size, quantity in sizes if quantity]      # 0: a size that was not ordered
        repeated = sorted({size for size, _ in ordered if sum(1 for s, _ in ordered if s == size) > 1}, key=size_order)
        if repeated:
            issue(warnings, "DUPLICATE_SIZE", f"Row {number}: size {', '.join(map(_shown, repeated))} is in the size "
                  "breakdown more than once; the quantities are added up.", number, "sizes")
        if not ordered:
            continue                                               # (its sizes are all 0: it is in off_rows)
        shipment.ordered = True
        if not own and r not in joined:                            # neither a number nor a merged cell
            shipment.loose.append(number)
        if given is not None:
            used_dates.setdefault(given.row, (given, shipment.number or "(no number)"))
        else:
            (two_dates if shipment.dates else undated).append(number)
        if shipment.number is None:
            no_shipment.append(number)
        colour_rows.setdefault((shipment.number, colour, day), []).append((number, tuple(sorted(ordered))))
        for size, quantity in sorted(ordered, key=lambda item: size_order(item[0])):
            key = (shipment.number, colour, size, day)
            line = lines.get(key)
            if line is None:
                line = lines[key] = Line(shipment.number, style, colour, size, day)
            line.quantity += quantity

    order_lines = list(lines.values())
    if no_sizes:
        found = [n for n, _ in no_sizes]
        issue(errors, "MISSING_SIZES", f"{row_list(found).capitalize()}: {sum(units for _, units in no_sizes):,} units in "
              f"'{headings['confirmed']}' but no size breakdown, so no order lines.", found[0], "sizes")
    if undated:
        issue(errors, "MISSING_DELIVERY_DATE", f"{row_list(undated).capitalize()}: the shipment has no "
              f"{LABELS['delivery_date']}, so the order lines have no delivery date.", undated[0], "delivery_date")
    wrong_dates: dict[tuple[str, str], list[int]] = {}
    for given, of in used_dates.values():
        if given.day is None:
            wrong_dates.setdefault((of, given.shown), []).append(given.row)
    for (of, shown), found in wrong_dates.items():
        issue(errors, "INVALID_DATE", f"{row_list(found).capitalize()}: the {LABELS['delivery_date']} {shown!r} of shipment "
              f"{_shown(of)} is not a date.", found[0], "delivery_date")
    if two_dates:
        issue(errors, "MISSING_DELIVERY_DATE", f"{row_list(two_dates).capitalize()}: no {LABELS['delivery_date']}, and the "
              "rows above of the same shipment have more than one.", two_dates[0], "delivery_date")
    if unclear := [given.row for given, _ in used_dates.values() if given.two_ways]:
        issue(errors, "DATE_ORDER", f"The {LABELS['delivery_date']} of {row_list(unclear)} can be read in two ways (day or month "
              "first), and the other dates of the file are written in both. Write them as real Excel dates.", unclear[0],
              "delivery_date")
    # the same shipment, colour and date on more than one row: a row that is there twice, or quantities to add up
    for same_sizes, kind, code, what in (
            (True, errors, "ROW_TWICE", "The same row (shipment, colour, delivery date and sizes) is in the file more than once"),
            (False, warnings, "DUPLICATE_ROWS", "The same shipment, colour and delivery date is on more than one row, and the "
                                                "quantities are added up per size")):
        found = [(number, colour, [n for n, _ in at]) for (number, colour, _), at in colour_rows.items()
                 if len(at) > 1 and (len({sizes for _, sizes in at}) < len(at)) is same_sizes]
        if found:
            shown = "; ".join(f"{row_list(at)} (shipment {_shown(number) or 'without number'}, {_shown(colour)})"
                              for number, colour, at in found[:MAX_OFF_ROWS])
            more = f"; and {len(found) - MAX_OFF_ROWS} more" if len(found) > MAX_OFF_ROWS else ""
            issue(kind, code, f"{what}: {shown}{more}.", found[0][2][0], "colour")
    if no_shipment:
        issue(warnings, "MISSING_SHIPMENT", f"{row_list(no_shipment).capitalize()}: no shipment number.", no_shipment[0],
              "shipment")
    if swapped := [given.row for given, _ in used_dates.values() if given.month_first]:
        issue(warnings, "DATE_READ_MONTH_FIRST", f"The {LABELS['delivery_date']} of {row_list(swapped)} is a text that was read "
              "month first (month/day/year).", swapped[0], "delivery_date")
    if style_in_file_name and style_in_file_name != style:
        warnings.append(Issue("STYLE_NOT_AS_FILE_NAME", f"The style number given is {style}, but the file name has "
                              f"{style_in_file_name}. Check that this is the file of style {style}."))
    waiting = sorted(pending & {n for n, *_ in [*off_rows, *no_sizes]} | pending & set(not_confirmed))
    if waiting:
        issue(warnings, "PENDING_ACCEPT", f"{len(waiting):,} of the {len(data_rows):,} rows do not fit '{headings['confirmed']}' "
              f"and are marked '{headings['pending']}' in the file ({row_list(waiting)}): their size breakdown goes with a "
              "change that the supplier has not accepted yet. Once it is accepted, upload a new export of the file.",
              waiting[0], "pending")
    if not_confirmed:
        sizes_there = f" (their size breakdown, {_count(not_confirmed_sizes, 'unit')}, is not used)" if not_confirmed_sizes else ""
        issue(warnings, "NOT_CONFIRMED", f"{row_list(not_confirmed).capitalize()}: '{headings['confirmed']}' is 0"
              f"{' or empty' if confirmed_empty else ''}, so no order lines{sizes_there}.", not_confirmed[0], "confirmed")
    if more_sheets:
        issue(warnings, "OTHER_SHEETS", f"Only sheet '{sheet}' is read, but {', '.join(map(repr, more_sheets))} "
              f"{'has' if len(more_sheets) == 1 else 'have'} the order headings too. A file is read as one style.")
    for name, c in columns.items():
        found = [column_letter(k) for r in (header - 1, header) if r >= 0 for k, value in enumerate(rows[r])
                 if header_key(value) == header_key(headings[name])]
        if len(found) > 1:
            issue(warnings, "HEADING_TWICE", f"'{headings[name]}' is the heading of columns {' and '.join(found)}; column "
                  f"{column_letter(c)} is read.")
    by_shipment = _by_shipment(shipments)
    no_total = sorted(n for s in by_shipment if s.number and s.ordered and s.total is None for n in s.rows)
    if no_total:
        where = (f"The file has no column '{LABELS['shipment_total']}'" if "shipment_total" not in columns else
                 f"{row_list(no_total).capitalize()}: no '{headings['shipment_total']}'")
        issue(warnings, "NOT_CHECKED", f"{where}, so it could not be checked that every row is under its own shipment (and has "
              "the right delivery date).")
    if book.is_xls:
        issue(warnings, "XLS_FILE", "In an old .xls file it cannot be told whether a filter hides rows; every row is read.")
    hidden = book.hidden_rows(sheet)
    hidden_count = None if hidden is None else sum(1 for n in data_rows if n in hidden)
    if hidden_count:
        warnings.insert(0, Issue("HIDDEN_ROWS", f"{hidden_count} of the {len(data_rows)} data rows are hidden in sheet "
                                 f"'{sheet}' (a filter, or hidden rows). They are read like the other rows.", sheet))
    if not order_lines and not errors and not off_rows:
        issue(errors, "NO_ORDER_LINES", f"Sheet '{sheet}' has no row with a confirmed quantity.")

    order_quantity = sum(line.quantity for line in order_lines)
    failures: list[Issue] = []
    # the confirmed column, added up on its own, against what the rows above were turned into
    file_quantity = sum(_number(cell(rows[r], columns["confirmed"])) or 0 for r in range(header + 1, len(rows))
                        if r + 1 not in total_rows)
    if off_rows:
        shown = "; ".join(f"row {n} {_shown(colour)}: sizes {units:,}, confirmed {confirmed:,}"
                          for n, colour, units, confirmed in off_rows[:MAX_OFF_ROWS])
        more = f"; and {len(off_rows) - MAX_OFF_ROWS} more" if len(off_rows) > MAX_OFF_ROWS else ""
        issue(failures, "ROW_TOTAL", f"The sizes of {_count(len(off_rows), 'row')} do not add up to "
              f"'{headings['confirmed']}': {shown}{more}.", off_rows[0][0], "sizes")
    if order_quantity + not_used - sum(units - confirmed for _, _, units, confirmed in off_rows) != file_quantity:
        issue(failures, "FILE_TOTAL", f"The order lines hold {order_quantity:,} units and the unused rows {not_used:,}, but "
              f"column '{headings['confirmed']}' adds up to {file_quantity:,}.")
    # A shipment's rows may be fewer than its total says (rows were deleted), but then only when a number or a merged cell
    # says that they are its rows; they are never more
    for found, more_or_less, why in (
            ([s for s in by_shipment if s.total is not None and s.confirmed > s.total], "more",
             "Rows of another shipment are among them (the file was sorted, or the first row of a shipment was deleted: their "
             "delivery date is wrong then), rows are in the file twice, or a quantity was raised by hand."),
            ([s for s in by_shipment if s.total is not None and s.confirmed < s.total and s.loose], "less",
             "Rows were deleted, and the shipment cells are not merged any more, so it cannot be told whether the rows without a "
             "shipment number are still under their own shipment. Write the shipment number and the date on every row, or upload "
             "Kiabi's own export.")):
        if found:
            shown = "; ".join(f"shipment {_shown(s.number) or '(no number)'} ({row_list(s.rows)}): {s.confirmed:,} units, not "
                              f"{s.total:,}" for s in found[:MAX_OFF_ROWS])
            more = f"; and {len(found) - MAX_OFF_ROWS} more" if len(found) > MAX_OFF_ROWS else ""
            issue(failures, "SHIPMENT_TOTAL", f"The rows of {_count(len(found), 'shipment')} add up to {more_or_less} than "
                  f"'{headings['shipment_total']}': {shown}{more}. {why}", found[0].rows[0], "shipment_total")
    if whole_file and file_quantity not in [units for _, units in whole_file]:
        total_row, units = whole_file[0]
        ask = "Were rows removed from the file?" if file_quantity < units else "Are rows in the file twice?"
        issue(warnings, "REPORT_TOTAL_DIFFERS", f"The total row {total_row} says {units:,} units, but the rows add up to "
              f"{file_quantity:,}. {ask}", total_row, "confirmed")

    dates = sorted({line.delivery_date for line in order_lines if line.delivery_date})
    totals = {
        "lines": len(order_lines), "quantity": order_quantity, "confirmed_quantity": file_quantity,
        "shipments": len({line.shipment for line in order_lines if line.shipment}),
        "colours": len({line.colour for line in order_lines}), "delivery_dates": len(dates),
        "undated_quantity": sum(line.quantity for line in order_lines if line.delivery_date is None),
    }
    problems = len(errors) + len(failures)
    if order_lines:
        when = (f"delivery date {dates[0]}" if len(dates) == 1 else
                f"{len(dates)} delivery dates, {dates[0]} to {dates[-1]}" if dates else "no delivery date")
        confirmed_is = "" if order_quantity == file_quantity else f" (supplier confirmed: {file_quantity:,})"
        head = (f"Style {style}: {_count(totals['lines'], 'order line')}, {_count(order_quantity, 'unit')}{confirmed_is}, "
                f"{_count(totals['shipments'], 'shipment')}, {_count(totals['colours'], 'colour')}; {when}. ")
    else:
        head = f"Style {style}: no order lines, the file has no usable row. "
    tail = f"{problems} error(s), see errors." if problems else f"No errors ({len(warnings)} warning(s))."

    def column(name: str) -> dict[str, str]:
        return {"header": headings[name], "column": letters[name]}

    return {
        "status": CHECK_FAILED if problems else PASS,
        "message": head + tail,
        "file": book.name,
        "style": style,
        "style_in_file_name": style_in_file_name,
        "orders": [line.to_dict() for line in order_lines],
        "totals": totals,
        "validation": {
            "note": "The sizes of a row must add up to its Supplier Confirmed Qty, and the units of the order lines plus "
                    "those of the rows that could not be used to the whole column (apart from the differences of the rows "
                    "in ROW_TOTAL).",
            "file_quantity": file_quantity, "order_quantity": order_quantity, "not_used_quantity": not_used,
            "failures": [f.to_dict() for f in failures],
        },
        "errors": [e.to_dict() for e in errors],
        "warnings": [w.to_dict() for w in warnings],
        "source": {
            "sheet": sheet, "header_row": header + 1, "rows": len(data_rows), "hidden_rows": hidden_count,
            "columns": {"shipment": column("shipment"), "colour": column("colour"), "size": column("sizes"),
                        "delivery_date": column("delivery_date"), "quantity": column("sizes")},
            "checked_with": {**column("confirmed"), "quantity": file_quantity},
        },
        "schema_version": SCHEMA_VERSION,
        "tool": f"kiabi-so {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }


def _by_shipment(shipments: list[Shipment]) -> list[Shipment]:
    """The shipments, each once: one that is in more than one place of the file (sorted, or rows that are there twice) has
    all its rows together. Two shipments with the same number and other totals stay two."""
    totals: dict[str, set[int]] = {}
    for s in shipments:
        if s.number and s.total is not None:
            totals.setdefault(s.number, set()).add(s.total)
    found: dict[Any, Shipment] = {}
    for index, s in enumerate(shipments):
        known = totals.get(s.number or "", set())
        total = next(iter(known)) if s.total is None and len(known) == 1 else s.total
        whole = found.setdefault((s.number, total) if s.number else index, Shipment(s.number, total))
        whole.confirmed += s.confirmed
        whole.rows += s.rows
        whole.ordered = whole.ordered or s.ordered
        whole.loose += s.loose
    return list(found.values())


def _heading(rows: list[list[Any]], header: int, column: int) -> str:
    """The heading of a column as the file writes it (from the second heading row, else the first)."""
    for r in (header, header - 1):
        heading = text(cell(rows[r], column)) if r >= 0 else ""
        if heading:
            return heading
    return ""


def _count(n: int, what: str) -> str:
    return f"{n:,} {what}{'' if n == 1 else 's'}"
