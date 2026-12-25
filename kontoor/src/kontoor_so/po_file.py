"""Step 2: a PO file ("PODetail_...xls"), one PO per tab, with the quantity of every size.

Everything is found by its label, never by its row: the rows differ from tab to tab. Tabs without a "PO : " line
("Summary", a pivot) are added by hand and are not read."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from typing import Any

from .errors import InputFileError
from .excel import Source, Workbook, cell, header_key, is_blank, open_workbook, parse_date, parse_quantity, text
from .order import PO, SizeLine
from .rules import read_size, shown, some, style_key

# the line "PO : 450224500600100   Factory : ...". Not the line of the export's own filter, which starts the same way:
# "PO:450224500600100, 450224500700100;Destination:9099;..."
_PO = re.compile(r"PO\s*:\s*([A-Za-z0-9][A-Za-z0-9/_-]*)(?:\s+Factory\b.*)?", re.IGNORECASE)
_PO_LIST = re.compile(r"PO\s*:\s*([A-Za-z0-9][A-Za-z0-9/_, -]*);", re.IGNORECASE)
_STYLE = re.compile(r"Style\s*:\s*(\S.*)", re.IGNORECASE)
_COLOUR = re.compile(r"Colou?r\s*:\s*(.*)", re.IGNORECASE)
_COLOUR_TOTAL = re.compile(r"Total\s+for\s+Colou?r\b.*", re.IGNORECASE)
_PO_TOTAL = re.compile(r"Total\s+for\s+PO\b.*", re.IGNORECASE)
# field: the heading of its column in the size table. Never "Original Quantity"
COLUMNS = {"size": "Size", "dimension": "Dimension", "quantity": "Current Quantity"}
DATE_COLUMN = "Del. Date Exception"
MAX_CHECKED_SHEETS = 60              # is_po_file: the sheets looked at for a "PO : " line


@dataclass
class POTab:
    """A PO as its tab has it. ``problem``: (code, message) when it cannot be used."""

    number: str
    sheet: str
    row: int
    crd: date | None = None
    styles: list[str] = field(default_factory=list)
    lines: list[SizeLine] = field(default_factory=list)
    total: int | None = None
    problem: tuple[str, str] | None = None

    @property
    def quantity(self) -> int:
        return sum(line.quantity for line in self.lines)

    def fail(self, code: str, message: str) -> None:
        """Keep the first problem: it is the one to look at."""
        if self.problem is None:
            self.problem = (code, message)

    def content(self) -> list[tuple]:
        return sorted((style_key(line.style), line.size_group or "", line.size, line.delivery_date, line.quantity)
                      for line in self.lines)


@dataclass
class POFile:
    """The POs of a PO file, in the order of its tabs."""

    name: str
    tabs: list[POTab]
    skipped: list[str]                       # the sheets without a "PO : " line
    listed: list[str]                        # the POs the export says it has (its filter line)

    def usable(self) -> list[PO]:
        return [PO(tab.number, self.name, tab.lines) for tab in self.tabs if tab.problem is None]

    def missing(self) -> list[str]:
        """The POs of the export's own list that have no tab."""
        have = {tab.number for tab in self.tabs}
        return [number for number in self.listed if number not in have]


def _texts(row: list[Any]) -> list[tuple[int, str]]:
    return [(c, " ".join(value.split())) for c, value in enumerate(row) if isinstance(value, str) and value.strip()]


def _date_after(rows: list[list[Any]], r: int, column: int) -> date | None:
    """The date beside a label ("CRD Date" | " : 03/11/2027"): to its right in the same row, else in the next row."""
    for row in rows[r:r + 2]:
        for value in row[column + 1:]:
            day = parse_date(value.strip().lstrip(":").strip() if isinstance(value, str) else value)
            if day is not None:
                return day
    return None


def is_po_file(book: Workbook) -> bool:
    """True when a sheet has a "PO : <number>" line and a size table (Size, Dimension, Current Quantity)."""
    for sheet in book.sheet_names[:MAX_CHECKED_SHEETS]:
        has_po = has_table = False
        for row in book.read(sheet):
            texts = _texts(row)
            has_po = has_po or any(_PO.fullmatch(value) for _, value in texts)
            has_table = has_table or (len(texts) >= len(COLUMNS) and _table(row) is not None)
            if has_po and has_table:
                return True
    return False


def _table(row: list[Any]) -> dict[str, int] | None:
    """field -> column index when this row is the heading of the size table."""
    keys = [header_key(value) if isinstance(value, str) else "" for value in row]
    if any(header_key(heading) not in keys for heading in COLUMNS.values()):
        return None
    columns = {name: keys.index(header_key(heading)) for name, heading in COLUMNS.items()}
    if header_key(DATE_COLUMN) in keys:
        columns["date"] = keys.index(header_key(DATE_COLUMN))
    return columns


def read_po_file(source: Source | Workbook, *, name: str | None = None) -> POFile:
    """Read every PO tab of a PO file. Raises InputFileError when no sheet has a "PO : " line."""
    book = open_workbook(source, name=name)
    tabs: list[POTab] = []
    skipped: list[str] = []
    listed: dict[str, None] = {}
    for sheet in book.sheet_names:
        found = _read_sheet(sheet, book.read(sheet), listed)
        tabs += found
        if not found:
            skipped.append(sheet)
    if not tabs:
        sheets = some(f"'{sheet}'" for sheet in book.sheet_names) or "none"
        raise InputFileError(f"'{book.name}' has no tab with a 'PO : ' line. Sheets: {sheets}.")
    _check(tabs)
    return POFile(book.name, tabs, skipped, list(listed))


def _read_sheet(sheet: str, rows: list[list[Any]], listed: dict[str, None]) -> list[POTab]:
    """The POs of a sheet (one, in an export). The POs named in the export's filter line are added to ``listed``."""
    found: list[POTab] = []
    po: POTab | None = None
    style = code = ""
    columns: dict[str, int] | None = None
    inside = False                                               # between "Color : " and "Total for Color"
    for r, row in enumerate(rows):
        texts = _texts(row)
        if not texts and not inside:
            continue
        for column, value in texts:
            if ":" not in value and value.lower() != "crd date":
                continue
            match = _PO.fullmatch(value)
            if match:
                po = POTab(match[1], sheet, r + 1)
                found.append(po)
                style, code, columns, inside = "", "", None, False
                continue
            match = _PO_LIST.match(value)
            if match and po is None:
                listed.update(dict.fromkeys(number for number in re.split(r"[,\s]+", match[1]) if number))
                continue
            if po is None:
                continue
            if po.crd is None and value.lower().rstrip(" :") == "crd date":
                po.crd = _date_after(rows, r, column)
                continue
            match = _STYLE.fullmatch(value)
            if match:
                style = match[1].strip()
                if style not in po.styles:
                    po.styles.append(style)
        if po is None:
            continue
        table = _table(row) if len(texts) >= len(COLUMNS) else None
        if table is not None:
            columns = table
            continue
        first = texts[0][1] if texts else ""
        if _PO_TOTAL.fullmatch(first):
            inside = False
            try:
                po.total = parse_quantity(cell(row, columns["quantity"]) if columns else None)
            except ValueError:
                po.fail("NO_TOTAL", "its 'Total for PO' line has no quantity")
            continue
        if _COLOUR_TOTAL.fullmatch(first):
            inside = False
            continue
        match = _COLOUR.fullmatch(first)
        if match:
            code, inside = match[1].strip(), True
            if columns is None:
                po.fail("NO_SIZE_TABLE", "it has no size table with the headings " + ", ".join(COLUMNS.values()))
            continue
        if inside and columns is not None:
            _read_line(po, row, r + 1, columns, style, code)
    return found


def _read_line(po: POTab, row: list[Any], number: int, columns: dict[str, int], style: str, code: str) -> None:
    """A row of the size table: added to the lines of the PO, or its problem."""
    raw_size, raw_dimension, raw = (cell(row, columns[name]) for name in COLUMNS)
    if is_blank(raw_size) and is_blank(raw_dimension) and is_blank(raw):
        return                                                   # an empty row
    try:
        quantity = parse_quantity(raw)
    except ValueError:
        po.fail("NO_QUANTITY", f"row {number}: the {COLUMNS['quantity']} {shown(raw)!r} is not a whole number")
        return
    if quantity == 0:
        return                                                   # not ordered
    size = read_size(raw_size, raw_dimension)
    if size is None:
        po.fail("SIZE_UNKNOWN", f"row {number}: size '{shown(raw_size)}' with dimension '{shown(raw_dimension)}' is not a "
                "combination that is known")
        return
    if not style:
        po.fail("NO_STYLE", "it has no 'Style : ' line")
        return
    raw_date = cell(row, columns.get("date"))
    day = po.crd if is_blank(raw_date) else parse_date(raw_date)
    if day is None:
        po.fail("NO_CRD", f"row {number}: " + (f"it has no {DATE_COLUMN} and the PO no CRD Date" if is_blank(raw_date) else
                                               f"the {DATE_COLUMN} {shown(raw_date)!r} is not a date (MM/DD/YYYY)"))
        return
    po.lines.append(SizeLine(style, code, size[0], size[1], day.isoformat(), quantity))


def _check(tabs: list[POTab]) -> None:
    """The checks of each PO: it has sizes, they add up to its "Total for PO", and it is in the file once."""
    for po in tabs:
        if po.total is None:
            po.fail("NO_TOTAL", "it has no 'Total for PO' line, so its sizes cannot be checked")
        elif po.problem is None and po.quantity != po.total:
            po.fail("TOTAL_DIFFERS", f"its sizes add up to {po.quantity:,} pcs, but 'Total for PO' says {po.total:,}")
        if not po.lines:
            po.fail("NO_SIZES", "it has no size with a quantity")
    by_number: dict[str, list[POTab]] = {}
    for po in tabs:
        by_number.setdefault(po.number, []).append(po)
    for same in by_number.values():
        if len(same) < 2:
            continue
        where = some(f"'{po.sheet}'" for po in same)
        alike = all(po.content() == same[0].content() for po in same)
        for po in same[1:] if alike and same[0].problem is None else same:
            po.problem = (("PO_COPY", f"tabs {where} hold the same PO: it is used once") if alike and same[0].problem is None
                          else ("PO_TWICE", f"tabs {where} hold this PO with other quantities"))
