"""extract_orders: read a Next Contract Confirmation Report and build the JSON-ready report.

The report is one sheet, named after the supplier ("D05273 NSL Bangladesh"). It lists items one below the other. An item
starts with an 'Item Number' row and an 'Item Description' row (label in one cell, the value to its right); then come
its deliveries. A delivery is a block of rows:

    Item / Option  355-889-101  355-889-129 ...      the option code of each size
    Type  Destination  Transport Mode  Contract No  Delivery  Ex-Factory Date  Total  Size      26 S   28 S  ...
    Online  NEXT UK    Sea             KG8545774    1         02-Mar           1575   Quantity  39.9  121.8  ...
    Item / Option  355-889-231 ...                   the sizes that do not fit in the row (10 a row)
    Size           36 R  30 L ...
    Quantity       89.25  81.9 ...

An order line is one delivery and size: po (Contract No), type (Type), delivery_no (Delivery), style (Item Number and
Item Description: "355889-PULL ON BROWN BG"), colour (from the Item Description, see colour.py), size (Size),
item_option (the Item / Option code of the size), delivery_date (Ex-Factory Date) and quantity (Quantity).

Nothing is read from fixed cells: the rows are found by their labels, the columns by the heading row of each delivery.
A later page of the same item repeats the notes but not the Item Number: its deliveries belong to the item above.
Since the rows are found by their labels, a lost label or a deleted row could make a delivery vanish: what the layout
then lacks is an error (UNREAD_ROW, MISSING_QUANTITY_ROW, MISSING_HEADING, MISSING_DELIVERY), never silence.

Next writes the quantities with decimals (39.9 is 38 x 1.05) and Excel shows them rounded. They are rounded to whole
pieces per delivery, so that its sizes add up to its Total (see round_to_total).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from decimal import ROUND_FLOOR, ROUND_HALF_UP, Decimal, localcontext
from typing import Any

from ._version import __version__
from .colour import PASSED, colour_from_description, read_colour
from .errors import InputFileError, UnreadableFile
from .excel import (MAX_NUMBER, NumberTooBig, SheetNotRead, SheetUnreadable, Source, Workbook, cell, column_letter,
                    date_order, header_key,
                    is_blank, looks_like_number, number_text, open_workbook, parse_date, parse_number, reads_two_ways,
                    text)

SCHEMA_VERSION = "1"
PASS, CHECK_FAILED = "PASS", "CHECK FAILED"
ITEM_SEARCH_ROWS = 80                # is_order_file: the 'Item Number' label is in the first rows of the report
MAX_LISTED = 20                      # parts in a row list, then "and N more"
MAX_OFF_ROWS = 10                    # deliveries, cells or lines named one by one in a message, then "and N more"
MAX_SHEETS_SHOWN = 10
MAX_TEXT = 60                        # characters of a cell's text shown in a message, then "…"
MAX_HEADING = 40                     # a longer text is no heading
TOLERANCE = Decimal("0.01")          # the sizes of a delivery fit its Total when they add up to it this closely
# the headings of a delivery (header_key form) -> the field they give
HEADINGS = {"type": "type", "destination": "destination", "transportmode": "transport_mode", "contractno": "po",
            "delivery": "delivery_no", "exfactorydate": "delivery_date", "total": "total", "size": "size"}
REQUIRED = ("type", "po", "delivery_date", "size")             # a row with these headings is a heading row
BLOCK_VALUES = ("type", "po", "delivery_no", "delivery_date", "total")   # a Quantity row with one of them starts a delivery
ROW_LABELS = {"itemoption": "item_option", "size": "size", "quantity": "quantity"}
LABELS = {"type": "Type", "destination": "Destination", "transport_mode": "Transport Mode", "po": "Contract No",
          "delivery_no": "Delivery", "delivery_date": "Ex-Factory Date", "total": "Total", "size": "Size",
          "quantity": "Quantity", "item_option": "Item / Option", "item_number": "Item Number",
          "item_description": "Item Description", "supplier": "Supplier", "booking_ref": "Booking Ref"}
STYLE_HEADER = "Item Number + Item Description"
_OPTION_CODE = re.compile(r"[0-9]+(?:-[0-9]+)+")              # 355-889-101: the item number, then the option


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
    type: str | None
    delivery_no: str | None
    style: str | None
    colour: str | None
    size: str
    item_option: str | None
    delivery_date: date | None
    quantity: int = 0

    def key(self) -> tuple:
        """Every field but the quantity."""
        return (self.po, self.type, self.delivery_no, self.style, self.colour, self.size, self.item_option,
                self.delivery_date)

    def to_dict(self) -> dict[str, Any]:
        return {"po": self.po, "type": self.type, "delivery_no": self.delivery_no, "style": self.style,
                "colour": self.colour, "size": self.size, "item_option": self.item_option,
                "delivery_date": self.delivery_date.isoformat() if self.delivery_date else None,
                "quantity": self.quantity}


@dataclass
class Item:
    """An item: from its 'Item Number' row down to the next item."""

    number: str | None                  # the text of the Item Number; None: blank, an Excel error, or no such row
    row: int                            # the row of its label (Item Number; Item Description when that is all)
    cell: str | None = None             # the cell of the number
    number_error: bool = False          # the number shows an Excel error (an INVALID_VALUE already)
    has_number_row: bool = True
    description: str | None = None
    description_row: int | None = None
    description_cell: str | None = None
    description_error: bool = False
    options: dict[str, dict[str, Size]] = field(default_factory=dict)    # option code -> {size: the first such size}
    colour: str | None = None
    how: str = "none"                   # how the colour was found: see colour_from_description

    @property
    def style(self) -> str | None:
        return f"{self.number}-{self.description}" if self.number and self.description else None


@dataclass
class Size:
    """A size of a Size row (or of a heading row), with the Item / Option code above it."""

    row: int
    cell: str
    text: str | None                    # None: the cell shows an Excel error
    option: str | None = None
    option_error: bool = False


@dataclass
class Quantity:
    """A cell of a Quantity row."""

    row: int
    cell: str
    size: Size | None                   # the size in its column; None: there is none
    value: Decimal | None               # None: no number (INVALID_NUMBER, or an Excel error)
    shown: str = ""
    error: bool = False                 # the cell shows an Excel error (an INVALID_VALUE already)
    too_big: bool = False               # a number above MAX_NUMBER (INVALID_NUMBER)
    rounded: int = 0
    on_its_own: int = 0                 # the cell rounded half up on its own


@dataclass(frozen=True)
class DateCell:
    """An Ex-Factory Date as its cell gives it."""

    row: int
    cell: str | None
    day: date | None                    # None: the cell is no date
    shown: str
    month_first: bool                   # a text that was read month first
    two_ways: bool                      # a text with two readings, in a file that has both


@dataclass
class Delivery:
    """A delivery block: its first Quantity row (Type, Contract No ... Total) and the Quantity rows below it."""

    row: int
    item: Item | None
    cells_of: dict[str, str]            # field -> its cell in the first Quantity row ({"po": "F19"})
    po: str | None = None
    type: str | None = None
    delivery_no: str | None = None
    raw_date: Any = None
    total: Decimal | None = None
    total_shown: str = ""
    total_too_big: bool = False         # the Total is a number above MAX_NUMBER (INVALID_NUMBER)
    errors: set[str] = field(default_factory=set)       # the fields whose cell shows an Excel error
    quantities: list[Quantity] = field(default_factory=list)
    rows: list[int] = field(default_factory=list)       # its Quantity rows
    date: DateCell | None = None
    target: int | None = None           # what its sizes are rounded to add up to
    off: bool = False                   # DELIVERY_TOTAL: its sizes do not add up to its Total
    lines: list[Line] = field(default_factory=list)

    @property
    def used(self) -> bool:
        """It has an item with a number, so it can have order lines."""
        return self.item is not None and self.item.number is not None

    @property
    def units(self) -> int:
        """Its quantities, rounded, added up (the ones that are no number left out)."""
        return sum(q.rounded for q in self.quantities if q.value is not None)

    def name(self) -> str:
        """'row 19 (contract KG8545774, delivery 1)'; 'row 19 (no Contract No)'."""
        parts = [f"contract {_shown(self.po)}" if self.po else "no Contract No"]
        if self.delivery_no:
            parts.append(f"delivery {_shown(self.delivery_no)}")
        return f"row {self.row} ({', '.join(parts)})"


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


def half_up(value: Decimal) -> int:
    """A number rounded to a whole number, .5 up (as Excel shows it: 136.5 -> 137). Python's round() would give 136."""
    with localcontext() as context:              # (enough digits for any sum of quantities; see excel.MAX_NUMBER)
        context.prec = 60
        return int(value.quantize(Decimal(1), rounding=ROUND_HALF_UP))


def round_to_total(values: list[Decimal], total: int) -> list[int]:
    """Whole numbers for ``values`` that add up to ``total`` (the largest remainder method): every value is rounded
    down, then the ones with the largest decimals get one more, until they add up. Of two with the same decimals the
    earlier one gets it first; a value without decimals never gets one more. ``total`` must be within reach (the values
    add up to it within 0.01)."""
    floors = [int(value.to_integral_value(rounding=ROUND_FLOOR)) for value in values]
    rest = sorted((i for i, value in enumerate(values) if value != floors[i]), key=lambda i: (floors[i] - values[i], i))
    result = list(floors)
    for i in rest[:max(total - sum(floors), 0)]:
        result[i] += 1
    return result


def _shown(value: Any) -> str:
    """The text of a cell for a message: at most MAX_TEXT characters."""
    shown = text(value)
    return shown if len(shown) <= MAX_TEXT else shown[:MAX_TEXT] + "…"


def _number_shown(value: Any) -> str:
    """A number of a cell for a message, with thousands commas (2000 -> '2,000'); other values as _shown."""
    try:
        return number_text(parse_number(value))
    except ValueError:
        return _shown(value)


def _sentence(part: str) -> str:
    """A part of a message at the start of a sentence: its first letter in capitals, the rest as it is ("row 19 (contract
    KG8545774)" -> "Row 19 (contract KG8545774)"; str.capitalize would write "kg8545774")."""
    return part[:1].upper() + part[1:]


def _count(n: int, what: str, plural: str | None = None) -> str:
    return f"{n:,} {what if n == 1 else plural or what + 's'}"


def _more(shown: list[str], separator: str = "; ") -> str:
    """The first MAX_OFF_ROWS parts, then '; and N more'."""
    more = f"{separator}and {len(shown) - MAX_OFF_ROWS} more" if len(shown) > MAX_OFF_ROWS else ""
    return separator.join(shown[:MAX_OFF_ROWS]) + more


def _units_lost(values: list[Any]) -> str:
    """' Its 18 units are not used.' for the quantities of a row that is not read ('' when they are none)."""
    units = 0
    for value in values:
        try:
            units += half_up(parse_number(value))
        except ValueError:
            pass
    return f" Its {_count(units, 'unit')} {'is' if units == 1 else 'are'} not used." if units else ""


def _size_list(sizes: dict[int, Size] | None) -> str:
    """'26 S, 28 S, 30 S … 34 R' (the first three and the last)."""
    shown = [_shown(size.text) if size.text is not None else size.cell for size in (sizes or {}).values()]
    return ", ".join(shown[:3]) + (f" … {shown[-1]}" if len(shown) > 3 else "")


def _code_list(options: dict[int, tuple[str | None, str, int]]) -> str:
    """' (355-889-101, 355-889-129 … 355-889-222)', or '' when every code shows an Excel error."""
    codes = [_shown(code) for code, _, _ in options.values() if code]
    return f" ({', '.join(codes[:2])}{f' … {codes[-1]}' if len(codes) > 2 else ''})" if codes else ""


def _row_keys(row: list[Any]) -> dict[str, int]:
    """The fields of the headings of a row, each with its first column: {"type": 2, "po": 5, ...}."""
    found: dict[str, int] = {}
    for c, value in enumerate(row):
        if isinstance(value, str) and len(value) <= MAX_HEADING:
            name = HEADINGS.get(header_key(value))
            if name is not None:
                found.setdefault(name, c)
    return found


def _heading_row(row: list[Any]) -> dict[str, int] | None:
    """The columns of a heading row (Type, Contract No, Ex-Factory Date and Size in one row), else None."""
    found = _row_keys(row)
    return found if all(name in found for name in REQUIRED) else None


# --- finding the sheet -----------------------------------------------------------------------------

def _locate(book: Workbook) -> tuple[str, list[list[Any]], list[str], list[tuple[str, str]]]:
    """(the report sheet, its rows, the other sheets that are a report too, the sheets that are not read: (sheet, why)).
    The first sheet with a heading row is read (a hidden sheet only when no visible one has one). A sheet that must not
    be read (SheetTooBig, SheetUnreadable) or that cannot be read is passed over (the report says so: SHEET_NOT_READ;
    the error names it when no sheet is a report)."""
    found: tuple[str, list[list[Any]]] | None = None
    more: list[str] = []
    closest: tuple[str, list[str]] | None = None          # a sheet, the headings it lacks
    not_read: list[tuple[str, str]] = []                  # (sheet, why: "is not read, as ...")
    save = False                                          # a sheet cannot be read at all: saving the file again may help
    for sheet in book.sheet_names:
        try:
            rows = book.read(sheet)
        except SheetNotRead as exc:
            not_read.append((sheet, exc.not_read))
            save = save or isinstance(exc, SheetUnreadable)
            continue
        except InputFileError as exc:                     # (a damaged sheet: calamine cannot read it)
            not_read.append((sheet, f"cannot be read: {_shown(str(exc).split(': ', 1)[-1]).rstrip('.')}."))
            save = True
            continue
        best: set[str] = set()
        for row in rows:
            have = set(_row_keys(row)) & set(REQUIRED)
            if len(have) > len(best):
                best = have
                if len(best) == len(REQUIRED):
                    break
        if len(best) == len(REQUIRED):
            if found is None:
                found = (sheet, rows)
            else:
                more.append(sheet)
        elif len(best) >= 2 and (closest is None or len(REQUIRED) - len(best) < len(closest[1])):
            closest = (sheet, [name for name in REQUIRED if name not in best])
    if found is not None:
        return *found, more, not_read
    names = ", ".join(f"'{n}'" for n in book.sheet_names[:MAX_SHEETS_SHOWN])
    if len(book.sheet_names) > MAX_SHEETS_SHOWN:
        names += f" and {len(book.sheet_names) - MAX_SHEETS_SHOWN} more"
    near = f" The closest is sheet '{closest[0]}': it lacks {', '.join(LABELS[n] for n in closest[1])}." if closest else ""
    headings = ", ".join(LABELS[n] for n in REQUIRED)
    if not not_read:
        raise InputFileError(f"No sheet of '{book.name}' is a Next Contract Confirmation Report: none has a heading row "
                             f"with {headings}. Sheets: {names or 'none'}.{near}")
    others = (f" None of the other sheets has a heading row with {headings}. Sheets: {names}.{near}"
              if len(not_read) < len(book.sheet_names) else "")
    advice = " Open the file in Excel, save it again (as .xlsx) and use the saved file." if save else ""
    raise UnreadableFile(f"No sheet of '{book.name}' is a Next Contract Confirmation Report that can be read. "
                         f"{' '.join(f'Sheet {chr(39)}{name}{chr(39)} {why}' for name, why in not_read)}{advice}"
                         f"{others}")


def is_order_file(source: Source) -> bool:
    """True when a sheet has the heading row of a Next Contract Confirmation Report (Type, Contract No, Ex-Factory Date,
    Size) and an 'Item Number' label in its first ITEM_SEARCH_ROWS rows. False for any other file; it never raises.

    Only .xlsx and .xls files are looked at (an .xlsb or .ods sheet cannot be measured before it is read), a sheet whose
    cells reach too far is passed over (see excel.MAX_CELLS), and a sheet is only read whole when its first rows have
    the 'Item Number' label: so any upload can be checked quickly and safely."""
    try:
        book = open_workbook(source)
    except Exception:
        return False
    try:
        if book.kind not in ("xlsx", "xls"):
            return False
        for sheet in book.sheet_names:
            try:
                head = book.read(sheet, nrows=ITEM_SEARCH_ROWS)
                if any(header_key(value) == "itemnumber" for row in head for value in row if isinstance(value, str)) \
                        and any(_heading_row(row) for row in book.read(sheet)):
                    return True
            except BaseException as exc:         # (a sheet too big, or one calamine cannot read: not a report)
                if not _is_error(exc):
                    raise
                continue
        return False
    except BaseException as exc:
        if not _is_error(exc):
            raise
        return False
    finally:
        book.close()


def _is_error(exc: BaseException) -> bool:
    """An ordinary exception, or a Rust panic inside python-calamine (pyo3's PanicException is a BaseException, e.g.
    for a date cell holding -inf). Anything else (Ctrl+C ...) is raised again."""
    return isinstance(exc, Exception) or type(exc).__name__ == "PanicException"


# --- reading the rows ------------------------------------------------------------------------------

class _Reader:
    """Reads the report sheet row by row, top down: the items, their deliveries and the quantities of the deliveries."""

    def __init__(self, book: Workbook, sheet: str, rows: list[list[Any]]):
        self.sheet, self.rows = sheet, rows
        self.bad_cells = book.error_cells(sheet)     # {"F19": "#N/A"}: calamine reads an Excel error as an empty cell
        self.invalid: list[Issue] = []               # INVALID_VALUE, in file order
        self._reported: set[str] = set()
        self.supplier: str | None = None
        self.booking_ref: str | None = None
        self.items: list[Item] = []
        self.item: Item | None = None
        self.item_column: int | None = None          # the column of the first Item Number's value
        self.deliveries: list[Delivery] = []
        self.delivery: Delivery | None = None
        self.heading: dict[str, int] | None = None   # the columns of the last heading row
        self.first_heading: tuple[int, dict[str, int]] | None = None     # (its row, its columns)
        self.sizes: dict[int, Size] | None = None    # the sizes for the next Quantity row, by column
        self.sizes_row = 0                           # the row they are in
        self.sizes_used = False                      # a Quantity row has taken them already
        self.sizes_from_heading = False
        self.options: dict[int, tuple[str | None, str, int]] | None = None     # column -> (code, Excel error, row)
        self.quantity_rows: list[int] = []
        self.labels: dict[str, str] = {}             # "quantity", "item_option": the label as the file writes it
        # what the layout lacks: UNREAD_ROW, MISSING_QUANTITY_ROW, MISSING_HEADING (see the methods that find them)
        self.problems: list[Issue] = []
        self.unread_rows: list[int] = []             # the rows of UNREAD_ROW (and of a label showing an Excel error)
        self.lost_row: int | None = None             # the first row of a delivery that is not read (its rows below too)
        self.stray: list[Issue] = []                 # STRAY_NUMBERS (warnings), in file order

    # -- cells --
    def value(self, number: int, column: int) -> tuple[Any, str | None]:
        """(the value of a cell, the Excel error it shows or None)."""
        if self.bad_cells:
            error = self.bad_cells.get(f"{column_letter(column)}{number}")
            if error:
                return None, error
        return cell(self.rows[number - 1], column), None

    def excel_error(self, number: int, column: int, what: str, error: str, then: str) -> None:
        where = f"{column_letter(column)}{number}"
        if where not in self._reported:
            self._reported.add(where)
            self.invalid.append(Issue("INVALID_VALUE", f"Row {number}: the {what} cell {where} shows the Excel error "
                                      f"{error}; {then}.", self.sheet, number, where))

    def right_of(self, number: int, row: list[Any], column: int) -> tuple[int | None, Any, str | None]:
        """(column, value, Excel error) of the first cell right of ``column`` that is not blank; (None, None, None)."""
        for c in range(column + 1, len(row)):
            value, error = self.value(number, c)
            if error or not is_blank(value):
                return c, value, error
        return None, None, None

    # -- rows --
    def read(self) -> None:
        for r, row in enumerate(self.rows):
            number = r + 1
            columns = _heading_row(row)
            if columns is not None:
                self.heading_row(number, row, columns)
                continue
            first = next(((c, value) for c, value in enumerate(row) if not is_blank(value)), None)
            label = self.row_label(row, first)
            if label is not None:
                kind, at = label
                getattr(self, f"{kind}_row")(number, row, at)
                continue
            key = header_key(first[1]) if first is not None and isinstance(first[1], str) else ""
            if key == "itemnumber":
                self.item_number(number, row, first[0])
            elif key == "itemdescription":
                self.item_description(number, row, first[0])
            elif key in ("supplier", "bookingref") and not self.items:      # the head of the report
                c, value, error = self.right_of(number, row, first[0])
                name = "supplier" if key == "supplier" else "booking_ref"
                if error:
                    self.excel_error(number, c, LABELS[name], error, f"the report has no {LABELS[name].lower()}")
                elif getattr(self, name) is None and not is_blank(value):
                    setattr(self, name, text(value))
            elif first is not None:
                self.unread_row(number, row)
        self.drop_sizes()
        self.drop_options()

    def row_label(self, row: list[Any], first: tuple[int, Any] | None) -> tuple[str, int] | None:
        """(the kind of a row: "item_option", "size" or "quantity", the column of its label), or None. The label is in
        the column of 'Size' of the heading row; before the first heading row (and in a delivery whose columns moved) it
        is the first cell of the row that is not blank (the Item / Option row above a heading row)."""
        at = self.heading["size"] if self.heading else None
        if at is not None and isinstance(cell(row, at), str) and header_key(row[at]) in ROW_LABELS:
            return ROW_LABELS[header_key(row[at])], at
        if first is not None and isinstance(first[1], str) and header_key(first[1]) in ROW_LABELS:
            return ROW_LABELS[header_key(first[1])], first[0]
        return None

    def item_number(self, number: int, row: list[Any], label: int) -> None:
        c, value, error = self.right_of(number, row, label)
        where = f"{column_letter(c)}{number}" if c is not None else f"{column_letter(label + 1)}{number}"
        self.drop_sizes()
        self.drop_options()
        self.item = Item(None if error or is_blank(value) else text(value), number, where, number_error=bool(error))
        if error:
            self.excel_error(number, c, LABELS["item_number"], error, "the deliveries of the item are not used")
        if self.item_column is None and c is not None:
            self.item_column = c
        self.items.append(self.item)
        self.delivery = self.lost_row = None

    def item_description(self, number: int, row: list[Any], label: int) -> None:
        c, value, error = self.right_of(number, row, label)
        where = f"{column_letter(c)}{number}" if c is not None else f"{column_letter(label + 1)}{number}"
        shown = None if error or is_blank(value) else text(value)
        item = self.item
        if item is not None and item.description_row is None:
            item.description, item.description_row, item.description_cell = shown, number, where
            item.description_error = bool(error)
        elif item is None or shown != item.description:
            # an Item Description without an Item Number of its own: the item above has one already
            self.drop_sizes()
            self.drop_options()
            self.item = Item(None, number, None, has_number_row=False, description=shown, description_row=number,
                             description_cell=where, description_error=bool(error))
            self.items.append(self.item)
            self.delivery = self.lost_row = None
        if error:
            self.excel_error(number, c, LABELS["item_description"], error, "the lines of the item have no style and no colour")

    def heading_row(self, number: int, row: list[Any], columns: dict[str, int]) -> None:
        self.heading = columns
        if self.first_heading is None:
            self.first_heading = (number, columns)
        self.take_sizes(number, row, columns["size"])
        self.sizes_from_heading = True
        self.delivery = self.lost_row = None     # the next Quantity row starts a delivery

    def item_option_row(self, number: int, row: list[Any], label: int) -> None:
        self.labels.setdefault("item_option", text(row[label]))
        self.drop_options()
        self.options = {}
        for c in range(label + 1, len(row)):
            value, error = self.value(number, c)
            if error or not is_blank(value):
                self.options[c] = (None if error else text(value), error or "", number)

    def size_row(self, number: int, row: list[Any], label: int) -> None:
        self.take_sizes(number, row, label)
        self.sizes_from_heading = False

    def take_sizes(self, number: int, row: list[Any], label: int) -> None:
        """The sizes right of ``label``, by column, each with the Item / Option code above it."""
        self.drop_sizes()
        options, self.options = self.options or {}, None
        self.sizes, self.sizes_used, self.sizes_row = {}, False, number
        for c in range(label + 1, len(row)):
            value, error = self.value(number, c)
            if not error and is_blank(value):
                continue
            where = f"{column_letter(c)}{number}"
            size = self.sizes[c] = Size(number, where, None if error else text(value))
            if error:
                self.excel_error(number, c, LABELS["size"], error, "its quantities are not used")
            code, code_error, code_row = options.get(c, (None, "", 0))
            if code_error:
                self.excel_error(code_row, c, LABELS["item_option"], code_error, "the lines of the size have no item option")
                size.option_error = True
            elif code:
                size.option = code
                if self.item is not None and size.text is not None:
                    self.item.options.setdefault(code, {}).setdefault(size.text, size)

    def quantity_row(self, number: int, row: list[Any], label: int) -> None:
        values: dict[str, tuple[int, Any, str | None]] = {}
        for name in BLOCK_VALUES:
            c = self.heading.get(name) if self.heading else None
            if c is not None and c != label:
                value, error = self.value(number, c)
                if error or not is_blank(value):
                    values[name] = (c, value, error)
        if not values and self.delivery is None and self.lost_row is not None:
            self.orphan_row(number, row, label)
            return
        self.labels.setdefault("quantity", text(row[label]))
        previous = self.quantity_rows[-1] if self.quantity_rows else None
        self.quantity_rows.append(number)
        below_heading = self.sizes_from_heading and not self.sizes_used
        new = bool(values) or self.delivery is None or below_heading
        # Item / Option codes right above a Quantity row have no sizes: a heading row or Size row between is missing
        pending, self.options = self.options, None
        if new:
            self.delivery = self.new_delivery(number, values)
        # a new delivery takes the sizes above it; the next Quantity row of a delivery needs a Size row of its own
        sizes = (self.sizes or {}) if new or not self.sizes_used else {}
        # a delivery without a heading row of its own may share the heading row of the delivery right above it (only
        # blank rows between their Quantity rows); after anything else (a Fabric Contract No row, notes) its heading row
        # is missing, and the sizes above it are another delivery's
        if new and values and sizes and not below_heading and (pending or not self.sizes_from_heading
                                                              or not self.right_below(previous, number)):
            self.missing_heading(number, label, pending, previous)
        for c in range(label + 1, len(row)):
            value, error = self.value(number, c)
            if not error and is_blank(value):
                continue
            where = f"{column_letter(c)}{number}"
            quantity = Quantity(number, where, sizes.get(c), None, _shown(value), error=bool(error))
            if error:
                self.excel_error(number, c, LABELS["quantity"], error, "the size is not used")
            else:
                try:
                    quantity.value = parse_number(value)
                except NumberTooBig:
                    quantity.too_big = True
                except ValueError:
                    pass
            self.delivery.quantities.append(quantity)
        self.delivery.rows.append(number)
        self.sizes_used = True

    def right_below(self, previous: int | None, number: int) -> bool:
        """True when the Quantity row ``previous`` is right above row ``number`` (only blank rows between them)."""
        return previous is not None and all(all(is_blank(value) for value in self.rows[r - 1])
                                            for r in range(previous + 1, number))

    # -- what the layout lacks --
    def unread_row(self, number: int, row: list[Any]) -> None:
        """A row that is none of the rows above (its label is blank or another word, such as 'Qty' or 'Total'). It is an
        error (UNREAD_ROW) when it may be the Quantity row of a delivery whose label is lost, so that no delivery is lost
        unseen:
        - where a Quantity row is due (the sizes of the heading row or Size row above it are not taken yet): a row with
          numbers right of the label column, or a Contract No, Delivery, Ex-Factory Date or Total in the columns of the
          heading row; before the first heading row, a row with a 'Quantity' cell and numbers right of it;
        - anywhere else (a page number, a totals row, notes and dates below a delivery): only a row that holds
          quantities and two of the Total, the Ex-Factory Date and the Type with the Contract No of a delivery (see
          like_delivery). Other numbers right of the label column give the warning STRAY_NUMBERS; other text does not
          matter."""
        at = self.heading["size"] if self.heading else next(
            (c for c, value in enumerate(row) if isinstance(value, str) and header_key(value) == "quantity"), None)
        if at is None:
            return
        found = [c for c in range(at + 1, len(row)) if looks_like_number(row[c])]
        numbers = [row[c] for c in found]
        held = [f"{LABELS[name]} {_shown(row[c])}" for name in ("po", "delivery_no", "delivery_date", "total")
                if self.heading and (c := self.heading.get(name)) is not None and c != at and not is_blank(cell(row, c))]
        if not numbers and not held:
            return
        due = self.heading is None or (self.sizes is not None and not self.sizes_used)
        if not due and not (numbers and self.like_delivery(row, at)):
            if numbers:
                self.stray_numbers(number, row, at, found)
            return
        self.unread_rows.append(number)
        if self.delivery is None or not due:     # the first row of a delivery: the rows below it are lost with it
            self.delivery, self.lost_row = None, number
        where = f"{column_letter(at)}{number}"
        label, error = self.value(number, at)
        if error:
            self.excel_error(number, at, "label", error, "the row is not read, so its delivery is lost")
            return
        if numbers:
            held.append(_count(len(numbers), "quantity", "quantities"))
        shown = ", ".join(held[:-1]) + f" and {held[-1]}" if len(held) > 1 else held[0]
        if self.heading:
            why = (f"its cell {where} (the column of '{LABELS['quantity']}') is "
                   f"{'blank' if is_blank(label) else repr(_shown(label))}, not '{LABELS['quantity']}'.")
        else:
            why = f"no heading row ({', '.join(LABELS[n] for n in REQUIRED)}) is above it."
        ask = "" if self.heading else " Was the heading row deleted?"
        self.problems.append(Issue("UNREAD_ROW", f"Row {number} is not read, although it holds {shown}: {why}"
                                   f"{_units_lost(numbers)}{ask}", self.sheet, number, where))

    def like_delivery(self, row: list[Any], at: int) -> bool:
        """True when a row holds two of what the first Quantity row of a delivery holds besides its quantities: a Total
        that is a number, an Ex-Factory Date that is a date, a Type and a Contract No. (One alone is a totals row, with
        the sizes added up and the Total, or a footer with a print date and a page number.)"""
        columns = self.heading or {}
        place = {name: c for name in ("type", "po", "delivery_date", "total")
                 if (c := columns.get(name)) is not None and c != at}
        total, day = cell(row, place.get("total")), cell(row, place.get("delivery_date"))
        signs = 0
        if not is_blank(total):
            try:
                parse_number(total)
                signs += 1
            except ValueError:
                pass
        if not is_blank(day) and parse_date(day)[0] is not None:
            signs += 1
        if not is_blank(cell(row, place.get("type"))) and not is_blank(cell(row, place.get("po"))):
            signs += 1
        return signs >= 2

    def stray_numbers(self, number: int, row: list[Any], at: int, found: list[int]) -> None:
        """Numbers right of the label column in a row that is not read, where no Quantity row is due (STRAY_NUMBERS: a
        warning; a lost Quantity row of a delivery with a Total also gives DELIVERY_TOTAL)."""
        label = cell(row, at)
        shown = _more([f"{column_letter(c)}{number}: {_number_shown(row[c])}" for c in found], ", ")
        one = len(found) == 1
        self.stray.append(Issue(
            "STRAY_NUMBERS", f"Row {number} is not read: it holds {_count(len(found), 'number')} right of the label column "
            f"{column_letter(at)} ({shown}), but its cell {column_letter(at)}{number} is "
            f"{'blank' if is_blank(label) else repr(_shown(label))}, not '{LABELS['quantity']}', and no Size row above it "
            f"waits for quantities. Check that {'it is not a quantity' if one else 'they are not quantities'}.",
            self.sheet, number, f"{column_letter(found[0])}{number}"))

    def orphan_row(self, number: int, row: list[Any], label: int) -> None:
        """A Quantity row that goes on with a delivery whose first row is not read (UNREAD_ROW): it is not read either,
        rather than made a delivery without a Contract No, Type and Ex-Factory Date."""
        self.unread_rows.append(number)
        self.sizes_used, self.options = True, None
        numbers = [row[c] for c in range(label + 1, len(row)) if looks_like_number(row[c])]
        self.problems.append(Issue("UNREAD_ROW", f"Row {number} is not read either: it goes on with the delivery of row "
                                   f"{self.lost_row}, which is not read.{_units_lost(numbers)}", self.sheet, number,
                                   f"{column_letter(label)}{number}"))

    def explained(self, since: int) -> bool:
        """True when a row below ``since`` was not read (UNREAD_ROW): what it lacks is said there."""
        return any(row > since for row in self.unread_rows)

    def drop_sizes(self) -> None:
        """The sizes of the last heading row or Size row are replaced (or the item or the sheet ends): an error when no
        Quantity row took them."""
        sizes, self.sizes = self.sizes, None
        if not sizes or self.sizes_used or self.explained(self.sizes_row):
            return
        kind, lost = ("heading row", "its delivery is") if self.sizes_from_heading else (f"{LABELS['size']} row", "they are")
        first = next(iter(sizes.values()))
        self.problems.append(Issue(
            "MISSING_QUANTITY_ROW", f"Row {self.sizes_row}: no {LABELS['quantity']} row below this {kind} takes its "
            f"{_count(len(sizes), 'size')} ({_size_list(sizes)}), so {lost} not read. Was the {LABELS['quantity']} row "
            "deleted?", self.sheet, self.sizes_row, first.cell))

    def drop_options(self) -> None:
        """The pending Item / Option codes are dropped (another Item / Option row, a new item, the end of the sheet): an
        error when no heading row or Size row took them."""
        options, self.options = self.options, None
        if not options:
            return
        row = next(iter(options.values()))[2]
        if self.explained(row):
            return
        self.problems.append(Issue(
            "MISSING_HEADING", f"Row {row}: the {LABELS['item_option']} codes{_code_list(options)} have no heading row "
            f"or {LABELS['size']} row below them, so they are not used. Was a row deleted?", self.sheet, row,
            f"{column_letter(next(iter(options)))}{row}"))

    def missing_heading(self, number: int, label: int, pending: dict[int, tuple[str | None, str, int]] | None,
                        previous: int | None = None) -> None:
        """A Quantity row that starts a delivery has no heading row of its own, and the sizes above it are not those of
        a heading row (or Item / Option codes above it have no sizes), or those of the heading row of a delivery that is
        not right above it: its quantities may be read against the wrong sizes."""
        if pending:
            row = next(iter(pending.values()))[2]
            why = (f"the {LABELS['item_option']} codes of row {row} above it{_code_list(pending)} have no heading row or "
                   f"{LABELS['size']} row below them")
        elif not self.sizes_from_heading:
            why = f"the sizes above it are those of the {LABELS['size']} row of the delivery above"
        else:
            why = (f"the sizes above it are those of the delivery of row {previous} (its heading row {self.sizes_row}), "
                   "and rows that are not blank lie between that delivery and this one")
        self.problems.append(Issue(
            "MISSING_HEADING", f"{_sentence(self.delivery.name())}: this delivery has no heading row of its own, and "
            f"{why}. Its quantities are read against the sizes of row {self.sizes_row} ({_size_list(self.sizes)}), "
            "which may not be its sizes. Was its heading row deleted?", self.sheet, number,
            f"{column_letter(label)}{number}"))

    def new_delivery(self, number: int, values: dict[str, tuple[int, Any, str | None]]) -> Delivery:
        columns = self.heading or {}
        delivery = Delivery(number, self.item, {name: f"{column_letter(c)}{number}" for name, c in columns.items()
                                                if name in BLOCK_VALUES})
        then = {"type": "the lines of the delivery have no type", "po": "the lines of the delivery have no PO",
                "delivery_no": "the lines of the delivery have no delivery number",
                "delivery_date": "the lines of the delivery have no delivery date",
                "total": "the delivery is not checked against it"}
        for name, (c, value, error) in values.items():
            if error:
                delivery.errors.add(name)
                self.excel_error(number, c, LABELS[name], error, then[name])
            elif name == "delivery_date":
                delivery.raw_date = value
            elif name == "total":
                delivery.total_shown = _shown(value)
                try:
                    delivery.total = parse_number(value)
                except NumberTooBig:
                    delivery.total_too_big = True
                except ValueError:
                    pass
            else:
                setattr(delivery, name, text(value))
        self.deliveries.append(delivery)
        return delivery


# --- the report ------------------------------------------------------------------------------------

def extract_orders(source: Source, *, name: str | None = None) -> dict[str, Any]:
    """Read a Next Contract Confirmation Report (a path, bytes or a binary file) and return the report.

    ``name``: the file name shown in the report (for uploaded bytes). Raises InputFileError when the file cannot be
    read or is not a Next report; every other problem is reported inside the result ("CHECK FAILED").
    """
    book = open_workbook(source, name=name)
    try:
        return _build(book, *_locate(book))
    finally:
        book.close()


def _build(book: Workbook, sheet: str, rows: list[list[Any]], more_sheets: list[str],
           not_read: list[tuple[str, str]] | None = None) -> dict[str, Any]:
    """The report of the sheet ``sheet`` (see the package README)."""
    reader = _Reader(book, sheet, rows)
    reader.read()
    # the cells that show an Excel error, then the rows that are not read or have no partner (in file order)
    errors: list[Issue] = [*reader.invalid, *sorted(reader.problems, key=lambda found: found.row or 0)]
    warnings: list[Issue] = []
    failures: list[Issue] = []

    def issue(kind: list[Issue], code: str, message: str, row: int | None = None, where: str | None = None) -> None:
        kind.append(Issue(code, message, sheet, row, where))

    deliveries = reader.deliveries
    used = [d for d in deliveries if d.used]
    for item in reader.items:
        if item.description:
            item.colour, item.how = colour_from_description(item.description)

    # the dates: date cells, or texts with the day first unless the column says otherwise
    order = date_order(d.raw_date for d in deliveries)
    for d in deliveries:
        if not is_blank(d.raw_date):
            day, how = parse_date(d.raw_date, date_1904=book.date_1904, month_first=order == "month")
            d.date = DateCell(d.row, d.cells_of.get("delivery_date"), day, _shown(d.raw_date), how == "month/day/year",
                              order == "both" and reads_two_ways(d.raw_date))

    # the quantities, rounded to whole pieces per delivery
    for d in deliveries:
        numbers = [q for q in d.quantities if q.value is not None]
        values = [q.value for q in numbers]
        exact = sum(values, Decimal(0))
        for q in numbers:
            q.on_its_own = half_up(q.value)
        if d.total is None:
            d.target = half_up(exact)
        else:       # the sizes must fit the Total as written; they are rounded to add up to the Total rounded half up
            d.target = half_up(d.total)
            d.off = abs(exact - d.total) > TOLERANCE
        for q, units in zip(numbers, [q.on_its_own for q in numbers] if d.off else round_to_total(values, d.target)):
            q.rounded = units

    # the order lines
    lines: list[Line] = []
    not_used = 0                                 # rounded units that are in no order line
    no_size: list[Quantity] = []
    no_option: dict[str, Size] = {}              # the sizes of order lines without an Item / Option code, by cell
    for d in deliveries:
        if not d.used:
            not_used += d.units
            continue
        item = d.item
        day = d.date.day if d.date else None
        for q in d.quantities:
            if q.value is None:
                continue
            if q.size is None or q.size.text is None:
                not_used += q.rounded
                if q.size is None and q.value > 0:
                    no_size.append(q)
                continue
            if q.rounded <= 0:
                continue
            if q.size.option is None and not q.size.option_error:
                no_option.setdefault(q.size.cell, q.size)
            line = Line(d.po, d.type, d.delivery_no, item.style, item.colour, q.size.text, q.size.option, day, q.rounded)
            d.lines.append(line)
            lines.append(line)

    # errors: what the deliveries lack
    no_item = [d for d in deliveries if not d.used and not (d.item is not None and d.item.number_error)]
    if no_item:
        units = sum(d.units for d in no_item)
        shown = []
        for d in no_item:
            above = ""
            if d.item is not None and not d.item.has_number_row and d.item.description:
                above = f": only the Item Description '{_shown(d.item.description)}' (row {d.item.description_row})"
            elif d.item is not None and not d.item.has_number_row:
                above = f": only an Item Description row (row {d.item.description_row}), without a value"
            elif d.item is not None:
                above = f": the Item Number of row {d.item.row} is blank"
            shown.append(d.name() + above)
        one = len(no_item) == 1
        issue(errors, "MISSING_ITEM", f"No Item Number above {_count(len(no_item), 'delivery', 'deliveries')}, so "
              f"{'it has' if one else 'they have'} no style: {_more(shown)}. {'Its' if one else 'Their'} "
              f"{_count(units, 'unit')} {'is' if units == 1 else 'are'} not used.", no_item[0].row)
    # an Item Number without any delivery below it (unless an error already points into its rows)
    pointed = {*reader.unread_rows, *(found.row for found in [*reader.invalid, *reader.problems] if found.row)}
    starts = [item.row for item in reader.items] + [len(rows) + 1]
    for k, item in enumerate(reader.items):
        if (item.has_number_row and not any(d.item is item for d in deliveries)
                and not any(item.row <= row < starts[k + 1] for row in pointed)):
            issue(errors, "MISSING_DELIVERY", f"Item {_shown(item.number) if item.number else '(blank)'} (row {item.row}) "
                  f"has no delivery: no {LABELS['quantity']} row below it is read, so it has no order lines. Were its rows "
                  "deleted?", item.row, item.cell)
    with_lines = [d for d in used if d.lines]
    ordered_items = {id(d.item) for d in with_lines}
    items_with_lines = [item for item in reader.items if id(item) in ordered_items]
    for item in items_with_lines:
        if item.description is None and not item.description_error:
            issue(errors, "MISSING_DESCRIPTION", f"Item {_shown(item.number)} (row {item.row}) has no "
                  f"{LABELS['item_description']}, so its lines have no style and no colour.", item.description_row or
                  item.row, item.description_cell)
    for d in used:
        codes = [q.size.option for q in d.quantities if q.size is not None and q.size.option]
        wrong = next((code for code in codes if not _option_fits(code, d.item.number)), None)
        if wrong is not None:
            of = "".join(wrong.replace(" ", "").split("-")[:-1])
            issue(errors, "ITEM_MISMATCH", f"{_sentence(d.name())}: the {LABELS['item_option']} codes are of item "
                  f"{_shown(of)} ({_shown(wrong)}), but the Item Number above the delivery is {_shown(d.item.number)} (row "
                  f"{d.item.row}). Were Item Number rows deleted? The lines are made with item {_shown(d.item.number)}.",
                  d.row)
    for item in items_with_lines:
        clashes = [(code, sizes) for code, sizes in item.options.items() if len(sizes) > 1]
        if clashes:
            shown = [f"{_shown(code)} is size " + " and size ".join(f"{_shown(size)} ({at.cell})" for size, at in
                                                                   sizes.items()) for code, sizes in clashes]
            second = list(clashes[0][1].values())[1]
            issue(errors, "OPTION_CONFLICT", f"Item {_shown(item.number)}: the same {LABELS['item_option']} code has two "
                  f"sizes: {_more(shown)}.", second.row, second.cell)
    for name, code, then in (("po", "MISSING_PO", "PO"), ("type", "MISSING_TYPE", "type")):
        missing = [d for d in with_lines if getattr(d, name) is None and name not in d.errors]
        if missing:
            issue(errors, code, f"{row_list([d.row for d in missing]).capitalize()}: no {LABELS[name]}, so the lines of "
                  f"{'this delivery' if len(missing) == 1 else 'these deliveries'} have no {then}.", missing[0].row,
                  missing[0].cells_of.get(name))
    undated = [d for d in with_lines if d.date is None and "delivery_date" not in d.errors]
    if undated:
        issue(errors, "MISSING_DELIVERY_DATE", f"{row_list([d.row for d in undated]).capitalize()}: no "
              f"{LABELS['delivery_date']}, so the lines of {'this delivery' if len(undated) == 1 else 'these deliveries'} "
              "have no delivery date.", undated[0].row, undated[0].cells_of.get("delivery_date"))
    dates = [d.date for d in with_lines if d.date is not None]
    wrong_dates: dict[str, list[DateCell]] = {}
    for given in dates:
        if given.day is None:
            wrong_dates.setdefault(given.shown, []).append(given)
    for shown, found in wrong_dates.items():
        issue(errors, "INVALID_DATE", f"{row_list([g.row for g in found]).capitalize()}: the {LABELS['delivery_date']} "
              f"{shown!r} is not a date, so the lines have no delivery date.", found[0].row, found[0].cell)
    if unclear := [given for given in dates if given.two_ways]:
        issue(errors, "DATE_ORDER", f"The {LABELS['delivery_date']} of {row_list([g.row for g in unclear])} can be read in two "
              "ways (day or month first), and the other dates of the file are written in both. Write them as real Excel "
              "dates.", unclear[0].row, unclear[0].cell)
    in_range = f"from 0 to {MAX_NUMBER:,}"
    for d in used:
        if d.total is None and d.total_shown and "total" not in d.errors:
            issue(errors, "INVALID_NUMBER", f"{_sentence(d.name())}: the {LABELS['total']} {d.total_shown!r} is not a "
                  f"number {in_range if d.total_too_big else 'of 0 or more'}, so it cannot be checked that the sizes add up "
                  "to it.", d.row, d.cells_of.get("total"))
    not_numbers = [q for d in used for q in d.quantities if q.value is None and not q.error]
    if not_numbers:
        issue(errors, "INVALID_NUMBER", f"{_count(len(not_numbers), 'quantity', 'quantities')} "
              f"{'is not a number' if len(not_numbers) == 1 else 'are not numbers'} "
              f"{in_range if any(q.too_big for q in not_numbers) else 'of 0 or more'}: "
              f"{_more([f'{q.cell} {q.shown!r}' for q in not_numbers], ', ')}; "
              f"{'this size is' if len(not_numbers) == 1 else 'these sizes are'} not used.", not_numbers[0].row,
              not_numbers[0].cell)
    if no_size:
        units = sum(q.rounded for q in no_size)
        issue(errors, "MISSING_SIZE", f"{_count(len(no_size), 'quantity', 'quantities')} "
              f"{'has' if len(no_size) == 1 else 'have'} no size in {'its' if len(no_size) == 1 else 'their'} column: "
              f"{_more([f'{q.cell} ({number_text(q.value)})' for q in no_size], ', ')}. A Quantity row takes the sizes of the "
              f"Size row (or the heading row) right above it. {'Its' if len(no_size) == 1 else 'Their'} "
              f"{_count(units, 'unit')} {'is' if units == 1 else 'are'} not used.", no_size[0].row, no_size[0].cell)
    for d in used:
        seen: dict[str, list[str]] = {}
        for q in d.quantities:
            if q.size is not None and q.size.text is not None and q.value is not None and q.value > 0:
                seen.setdefault(q.size.text, []).append(q.cell)
        twice = [(size, cells) for size, cells in seen.items() if len(cells) > 1]
        if twice:
            shown = [f"size {_shown(size)} ({', '.join(cells)})" for size, cells in twice]
            issue(errors, "SIZE_TWICE", f"{_sentence(d.name())}: the same size is in the delivery more than once: "
                  f"{_more(shown)}. Each is made a line of its own.", d.row, twice[0][1][1])
    where_lines: dict[tuple, list[Delivery]] = {}
    for d in with_lines:
        for line in d.lines:
            at = where_lines.setdefault(line.key(), [])
            if d not in at:
                at.append(d)
    copies = [(key, at) for key, at in where_lines.items() if len(at) > 1]
    if copies:
        shown = [f"{_shown(key[3]) if key[3] else 'no style'} size {_shown(key[5])} (contract {_shown(key[0]) or '-'}"
                 f"{', delivery ' + _shown(key[2]) if key[2] else ''}): {row_list([d.row for d in at])}" for key, at in copies]
        issue(errors, "LINE_TWICE", f"The same order line is in the file more than once (a delivery copied?): "
              f"{_more(shown)}.", copies[0][1][1].row)

    # check failures: the sizes against the Totals
    off = [d for d in deliveries if d.off]
    if off:
        shown = [f"{d.name()}: sizes {number_text(sum((q.value for q in d.quantities if q.value is not None), Decimal(0)))}"
                 f", {LABELS['total']} {number_text(d.total)}" for d in off]
        issue(failures, "DELIVERY_TOTAL", f"The sizes of {_count(len(off), 'delivery', 'deliveries')} do not add up to "
              f"the {LABELS['total']}: {_more(shown)}. Each of their quantities is rounded on its own.", off[0].row,
              off[0].cells_of.get("total"))
    order_quantity = sum(line.quantity for line in lines)
    file_quantity = sum(d.target for d in deliveries if d.total is not None)
    unchecked = sum(d.units for d in deliveries if d.total is None)
    differences = sum(d.units - d.target for d in off)
    if order_quantity + not_used - unchecked - differences != file_quantity:
        issue(failures, "FILE_TOTAL", f"The order lines hold {_count(order_quantity, 'unit')} and the quantities that "
              f"could not be used {not_used:,}, but the {LABELS['total']}s of the deliveries add up to {file_quantity:,} "
              "(apart from the differences in DELIVERY_TOTAL and the deliveries without a Total).")

    # warnings
    decimals = {id(d): [q for q in d.quantities if q.value is not None and q.value != q.value.to_integral_value()]
                for d in deliveries}
    with_decimals = [q for d in deliveries for q in decimals[id(d)]]
    if with_decimals:
        moved = [q for d in deliveries if not d.off for q in d.quantities if q.value is not None and q.rounded != q.on_its_own]
        shown = [f"{q.cell}{f' ({_shown(q.size.text)})' if q.size and q.size.text else ''}: {number_text(q.value)} -> "
                 f"{q.rounded} (on its own {q.on_its_own})" for q in moved]
        tail = (f" {len(moved)} {'differs' if len(moved) == 1 else 'differ'} from rounding the cell on its own: "
                f"{_more(shown)}." if moved else " Each is the cell rounded on its own.")
        first = moved[0] if moved else with_decimals[0]
        # the deliveries that are not rounded to their Total: DELIVERY_TOTAL (each cell on its own), no Total
        alone = [d for d in deliveries if d.off and decimals[id(d)]]
        no_total = [d for d in deliveries if d.total is None and decimals[id(d)]]
        but = [f"{_count(len(alone), 'delivery', 'deliveries')} whose sizes do not add up to the {LABELS['total']} (each "
               "cell is rounded on its own, see DELIVERY_TOTAL)"] if alone else []
        if no_total:
            but.append(f"{_count(len(no_total), 'delivery', 'deliveries')} without a {LABELS['total']} (the sizes are "
                       "rounded so that they add up to their sum, rounded)")
        issue(warnings, "QUANTITY_ROUNDED", f"{_count(len(with_decimals), 'quantity', 'quantities')} of the file "
              f"{'has' if len(with_decimals) == 1 else 'have'} decimals (Excel shows them rounded). They were rounded to whole "
              f"pieces so that the sizes of each delivery add up to its {LABELS['total']}"
              f"{', except ' + ' and '.join(but) if but else ''}.{tail}", first.row, first.cell)
    for item in items_with_lines:
        if item.how == "guessed":
            issue(warnings, "COLOUR_GUESSED", f"Item {_shown(item.number)}: no colour word in the description "
                  f"'{_shown(item.description)}', so its last word, {item.colour}, is taken as the colour. Check it.",
                  item.description_row, item.description_cell)
        elif item.how == "unclear":
            reading = read_colour(item.description)
            plain = item.colour[len("Oxford "):] if item.colour and item.colour.startswith("Oxford ") else None
            if plain and reading.named == [item.colour, plain]:          # (the shade, or a cloth of that colour?)
                why = (f"names {item.colour}: the shade {item.colour}, or {plain} in Oxford cloth? {item.colour} is taken "
                       "as the colour of the garment")
            elif len(reading.named) > 1:
                why = (f"names more than one colour ({', '.join(reading.named)}); {item.colour} is taken as the colour of "
                       "the garment")
            else:                                # (one colour, right before a trimming: NAVY PIPING PYJAMA)
                trim = reading.trim or "trim"
                of = ("the tipping or of a contrast part" if trim.upper() in PASSED else f"the {trim.lower()}")
                why = (f"names the colour {item.colour} right before '{trim}', so it may be the colour of {of} rather than "
                       "of the garment; it is taken as the colour of the garment")
            issue(warnings, "COLOUR_UNCLEAR", f"Item {_shown(item.number)}: the description '{_shown(item.description)}' "
                  f"{why}. Check it.", item.description_row, item.description_cell)
        elif item.how == "none" and item.description:
            issue(warnings, "COLOUR_GUESSED", f"Item {_shown(item.number)}: the description '{_shown(item.description)}' "
                  "has no word to take a colour from, so its lines have no colour.", item.description_row,
                  item.description_cell)
    if no_option:
        sizes = list(no_option.values())
        one = len(sizes) == 1
        issue(warnings, "MISSING_OPTION", f"{_count(len(sizes), 'size')} ({row_list([s.row for s in sizes])}) "
              f"{'has' if one else 'have'} no {LABELS['item_option']} code above {'it' if one else 'them'}, so "
              f"{'its' if one else 'their'} lines have no item option.", sizes[0].row, sizes[0].cell)
    unchecked_deliveries = [d for d in with_lines if d.total is None and not d.total_shown and "total" not in d.errors]
    if unchecked_deliveries:
        issue(warnings, "NOT_CHECKED", f"{row_list([d.row for d in unchecked_deliveries]).capitalize()}: the delivery has no "
              f"{LABELS['total']}, so it could not be checked that its sizes add up to it (quantities with decimals are "
              "rounded so that they add up to their sum, rounded).", unchecked_deliveries[0].row,
              unchecked_deliveries[0].cells_of.get("total"))
    # a delivery without a Delivery number, when other deliveries of its contract have one (a cleared cell or heading?)
    numbered: dict[str, list[Delivery]] = {}
    for d in with_lines:
        if d.po and d.delivery_no:
            numbered.setdefault(d.po, []).append(d)
    unnumbered = [d for d in with_lines if d.po in numbered and not d.delivery_no and "delivery_no" not in d.errors]
    if unnumbered:
        others = sorted({f"{_shown(d.po)}: {row_list([n.row for n in numbered[d.po]])}" for d in unnumbered})
        one = len(unnumbered) == 1
        issue(warnings, "MISSING_DELIVERY_NO", f"{row_list([d.row for d in unnumbered]).capitalize()}: "
              f"{'the delivery has' if one else 'the deliveries have'} no {LABELS['delivery_no']} number, although other "
              f"deliveries of {'its contract' if one else 'their contracts'} have one (contract {'; contract '.join(others)}), so "
              f"{'its' if one else 'their'} lines have no delivery number. Check {'it' if one else 'them'}.",
              unnumbered[0].row, unnumbered[0].cells_of.get("delivery_no"))
    warnings.extend(reader.stray)
    if swapped := [given for given in dates if given.month_first]:
        issue(warnings, "DATE_READ_MONTH_FIRST", f"The {LABELS['delivery_date']} of {row_list([g.row for g in swapped])} is "
              "a text that was read month first (month/day/year).", swapped[0].row, swapped[0].cell)
    # a sheet that is not read (a stray value far out, a damaged sheet): an error when it comes before the sheet read (it
    # may be the report: an older copy may be read instead), else a warning
    for name, why in not_read or []:
        before = book.sheet_names.index(name) < book.sheet_names.index(sheet)
        said = (f"Sheet '{name}' {why} Sheet '{sheet}', which comes after it, is read instead: check that it is the "
                "report, or mend that sheet and upload the file again." if before else
                f"Sheet '{name}' {why} (Sheet '{sheet}' is read.)")
        (errors if before else warnings).append(Issue("SHEET_NOT_READ", said, name, None, None))
    if more_sheets:
        issue(warnings, "OTHER_SHEETS", f"Only sheet '{sheet}' is read, but {', '.join(map(repr, more_sheets))} "
              f"{'is' if len(more_sheets) == 1 else 'are'} a Contract Confirmation Report too.")
    if book.is_xls:
        issue(warnings, "XLS_FILE", "In an old .xls file it cannot be told whether a filter hides rows; every row is read.")
    hidden = book.hidden_rows(sheet)
    hidden_found = None if hidden is None else [n for n in reader.quantity_rows if n in hidden]
    if hidden_found:
        warnings.insert(0, Issue("HIDDEN_ROWS", f"{len(hidden_found)} of the {len(reader.quantity_rows)} Quantity rows are "
                                 f"hidden in sheet '{sheet}' ({row_list(hidden_found)}: a filter, or hidden rows). They are "
                                 "read like the other rows.", sheet, hidden_found[0]))
    if not lines and not errors and not failures:
        issue(errors, "NO_ORDER_LINES", f"Sheet '{sheet}' has no delivery with a quantity.")

    # the report
    days = sorted({line.delivery_date for line in lines if line.delivery_date})
    totals = {
        "lines": len(lines), "quantity": order_quantity, "styles": len({line.style for line in lines if line.style}),
        "pos": len({line.po for line in lines if line.po}), "deliveries": len(with_lines),
        "colours": len({line.colour for line in lines if line.colour}), "delivery_dates": len(days),
        "undated_quantity": sum(line.quantity for line in lines if line.delivery_date is None),
        "file_quantity": file_quantity,
    }
    problems = len(errors) + len(failures)
    who = f"Booking {reader.booking_ref}" if reader.booking_ref else "Next contract confirmation"
    if lines:
        when = (f"delivery date {days[0]}" if len(days) == 1 else
                f"{len(days)} delivery dates, {days[0]} to {days[-1]}" if days else "no delivery date")
        # the Totals only when the lines of the deliveries that have one do not add up to them (a delivery without a
        # Total is not compared: NOT_CHECKED says so)
        with_total = sum(line.quantity for d in with_lines if d.total is not None for line in d.lines)
        checked = f" (Totals: {file_quantity:,})" if file_quantity and with_total != file_quantity else ""
        head = (f"{who}: {_count(len(lines), 'order line')}, {_count(order_quantity, 'unit')}{checked}, "
                f"{_count(totals['styles'], 'style')}, {_count(totals['pos'], 'PO')}, "
                f"{_count(totals['deliveries'], 'delivery', 'deliveries')}; {when}. ")
    else:
        head = f"{who}: no order lines, the file has no usable delivery. "
    tail = f"{problems} error(s), see errors." if problems else f"No errors ({len(warnings)} warning(s))."
    header_row, columns = reader.first_heading
    heading_cells = rows[header_row - 1]

    def column(name: str) -> dict[str, str | None]:
        c = columns.get(name)
        return {"header": text(heading_cells[c]) if c is not None else LABELS[name],
                "column": column_letter(c) if c is not None else None}

    label = column_letter(columns["size"])
    return {
        "status": CHECK_FAILED if problems else PASS,
        "message": head + tail,
        "file": book.name,
        "supplier": reader.supplier,
        "booking_ref": reader.booking_ref,
        "orders": [line.to_dict() for line in lines],
        "totals": totals,
        "validation": {
            "note": "The sizes of a delivery must add up to its Total (quantities with decimals are rounded so that they do), "
                    "and the units of the order lines plus those that could not be used to the Totals added up (apart "
                    "from the differences in DELIVERY_TOTAL and the deliveries without a Total).",
            "file_quantity": file_quantity, "order_quantity": order_quantity, "not_used_quantity": not_used,
            "failures": [f.to_dict() for f in failures],
        },
        "errors": [e.to_dict() for e in errors],
        "warnings": [w.to_dict() for w in warnings],
        "source": {
            "sheet": sheet, "header_row": header_row, "rows": len(reader.quantity_rows), "deliveries": len(deliveries),
            "hidden_rows": None if hidden_found is None else len(hidden_found),
            "columns": {
                "po": column("po"), "type": column("type"), "delivery_no": column("delivery_no"),
                "style": {"header": STYLE_HEADER,
                          "column": column_letter(reader.item_column) if reader.item_column is not None else None},
                "size": column("size"),
                "quantity": {"header": reader.labels.get("quantity", LABELS["quantity"]), "column": label},
                "delivery_date": column("delivery_date"),
                "item_option": {"header": reader.labels.get("item_option", LABELS["item_option"]), "column": label},
            },
            "checked_with": {**column("total"), "quantity": file_quantity},
        },
        "schema_version": SCHEMA_VERSION,
        "tool": f"next-so {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }


def _option_fits(code: str, number: str | None) -> bool:
    """True when an Item / Option code is of the item (355-909-102 is of item 355909), or does not tell (it is not digit
    groups joined by '-', or the item number has no digits). Leading zeros do not count. The digits are compared as text
    (int() refuses a text of more than 4,300 digits)."""
    code = code.replace(" ", "")
    digits = re.sub(r"\D", "", number or "")
    if not _OPTION_CODE.fullmatch(code) or not digits:
        return True
    return "".join(code.split("-")[:-1]).lstrip("0") == digits.lstrip("0")
