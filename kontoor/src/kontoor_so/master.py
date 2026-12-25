"""Step 1: the master file ("Carryover master file"), one tab per buying month ("Sep Buy", "Oct Buy"). It has the style,
the quantity and the CRD of every style, but no sizes: they come 30 to 60 days later, in the PO files."""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any, Iterable

from .errors import InputFileError, TabError
from .excel import Source, Workbook, cell, column_letter, header_key, is_blank, open_workbook, parse_date, parse_quantity, text
from .order import SalesOrder, StyleRow
from .rules import DEFAULT_EXCEPTIONS, EXCEPTION_PROGRAMS, Issue, clean_style, count, row_list, shown, some, style_key

HEADER_SEARCH_ROWS = 15
# field: the heading of its column (row 2 of the file; "Buy Request Qty " has a space at the end there)
COLUMNS = {"style": "Style", "quantity": "Buy Request Qty", "delivery_date": "Target CRD"}
PROGRAM = "Program"
_TOTAL_WORD = re.compile(r"(?:grand\s+)?totals?\s*:?", re.IGNORECASE)


@dataclass
class Tab:
    """A month tab as it was read."""

    name: str
    title: str
    header_row: int
    columns: dict[str, int]
    headings: dict[str, str]
    rows: list[StyleRow] = field(default_factory=list)
    data_rows: list[int] = field(default_factory=list)
    total: tuple[int, int] | None = None           # (its row, its quantity): the grand total under the styles
    errors: list[Issue] = field(default_factory=list)
    warnings: list[Issue] = field(default_factory=list)

    @property
    def quantity(self) -> int:
        return sum(row.master_quantity for row in self.rows)

    def choice(self) -> dict[str, Any]:
        """The tab as it can be chosen: {"name", "title", "styles", "quantity"}."""
        return {"name": self.name, "title": self.title, "styles": len(self.rows), "quantity": self.quantity}


def _find_header(rows: list[list[Any]]) -> tuple[int, dict[str, int]] | None:
    """(header row index, field -> column index): the first row with every heading of COLUMNS; None without one."""
    for r, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        keys = [header_key(value) for value in row]
        if all(header_key(heading) in keys for heading in COLUMNS.values()):
            columns = {name: keys.index(header_key(heading)) for name, heading in COLUMNS.items()}
            if header_key(PROGRAM) in keys:
                columns["program"] = keys.index(header_key(PROGRAM))
            return r, columns
    return None


def tab_names(book: Workbook) -> list[str]:
    """The sheets with the headings of the master file, in the order of the workbook."""
    return [sheet for sheet in book.sheet_names if _find_header(book.read(sheet)) is not None]


def read_tab(book: Workbook, sheet: str) -> Tab:
    """Read a month tab. Rows without a style are left out (the grand total is one)."""
    rows = book.read(sheet)
    found = _find_header(rows)
    if found is None:
        raise InputFileError(f"Tab '{sheet}' of '{book.name}' has no row with the headings {', '.join(COLUMNS.values())}.")
    header, columns = found
    title = next((text(value) for row in rows[:header] for value in row if not is_blank(value)), "")
    tab = Tab(sheet, title, header + 1, columns, {name: text(rows[header][c]) for name, c in columns.items()})

    def issue(kind: list[Issue], code: str, message: str, row: int, name: str) -> None:
        kind.append(Issue(code, message, sheet, row, f"{column_letter(columns[name])}{row}"))

    by_key: dict[tuple[str, str], StyleRow] = {}
    first_row: dict[tuple[str, str], int] = {}
    twice: list[int] = []
    nothing: list[tuple[int, str]] = []
    no_style: list[tuple[int, int]] = []
    for r in range(header + 1, len(rows)):
        row, number = rows[r], r + 1
        raw_style, raw_quantity = cell(row, columns["style"]), cell(row, columns["quantity"])
        try:
            quantity = parse_quantity(raw_quantity)
        except ValueError:
            quantity = None
        if is_blank(raw_style) or _TOTAL_WORD.fullmatch(text(raw_style)):
            if quantity:
                no_style.append((number, quantity))
            continue
        style, master_style = clean_style(raw_style)
        tab.data_rows.append(number)
        if quantity is None and not is_blank(raw_quantity):
            issue(tab.errors, "INVALID_NUMBER", f"Row {number}: the quantity {shown(raw_quantity)!r} of style "
                  f"{shown(style)} is not a whole number of 0 or more.", number, "quantity")
            continue
        if not quantity:
            nothing.append((number, style))
            continue
        raw_date = cell(row, columns["delivery_date"])
        day = parse_date(raw_date)
        if day is None:
            what = "has no" if is_blank(raw_date) else f"has {shown(raw_date)!r} as"
            issue(tab.errors, "MISSING_DELIVERY_DATE" if is_blank(raw_date) else "INVALID_DATE",
                  f"Row {number}: style {shown(style)} {what} {COLUMNS['delivery_date']}"
                  f"{'' if is_blank(raw_date) else ', which is not a date'}. A PO is matched on style and CRD.", number,
                  "delivery_date")
            continue
        entry = StyleRow(style, master_style, day.isoformat(), quantity, text(cell(row, columns.get("program"))) or None)
        same = by_key.get(entry.key)
        if same is not None:
            same.master_quantity += quantity
            twice += [first_row[entry.key], number]
            continue
        by_key[entry.key], first_row[entry.key] = entry, number
        tab.rows.append(entry)

    # the grand total: the last row without a style; any other such row is told
    expected = tab.quantity
    if no_style and (no_style[-1][1] == expected or no_style[-1][0] > max(tab.data_rows, default=0)):
        tab.total = no_style.pop()
    for number, quantity in no_style:
        issue(tab.warnings, "NO_STYLE", f"Row {number} has {quantity:,} pcs but no style; it is not used.", number, "style")
    if tab.total and tab.total[1] != expected and not tab.errors:
        issue(tab.warnings, "TOTAL_DIFFERS", f"The styles add up to {expected:,} pcs, but the total in row {tab.total[0]} "
              f"says {tab.total[1]:,}.", tab.total[0], "quantity")
    if twice:
        issue(tab.warnings, "STYLE_TWICE", f"{row_list(twice).capitalize()} have a style and CRD that another row has too. "
              "Their quantities are added up: a PO is matched on style and CRD.", twice[0], "style")
    if nothing:
        issue(tab.warnings, "NO_QUANTITY", f"{count(len(nothing), 'style')} without a quantity "
              f"({some(style for _, style in nothing)}): not in the order.", nothing[0][0], "quantity")
    hidden = book.hidden_rows(sheet)
    covered = sum(1 for number in tab.data_rows if hidden and number in hidden)
    if covered:
        tab.warnings.append(Issue("HIDDEN_ROWS", f"{covered} of the {len(tab.data_rows)} rows of '{sheet}' are hidden (a "
                                  "filter, or hidden rows). They are read all the same.", sheet))
    if not tab.rows and not tab.errors:
        tab.errors.append(Issue("NO_ORDER_LINES", f"Tab '{sheet}' has no style with a quantity.", sheet))
    return tab


def month_tabs(source: Source | Workbook, *, name: str | None = None) -> list[dict[str, Any]]:
    """The month tabs of a master file: [{"name": "Oct Buy", "title": "Carryover Buy - Oct (Season: Sum 27)",
    "styles": 36, "quantity": 209400}, ...]; [] when the workbook is no master file."""
    book = open_workbook(source, name=name)
    return [read_tab(book, sheet).choice() for sheet in tab_names(book)]


def choose_tab(book: Workbook, wanted: str | None) -> str:
    """The name of the month tab to read. TabError when the file has several and none was named, or has no such tab."""
    names = tab_names(book)
    if not names:
        sheets = some(f"'{sheet}'" for sheet in book.sheet_names) or "none"
        raise InputFileError(f"'{book.name}' has no month tab: no sheet with the headings {', '.join(COLUMNS.values())} in "
                             f"its first {HEADER_SEARCH_ROWS} rows. Sheets: {sheets}.")
    if wanted is not None and wanted.strip():
        found = next((sheet for sheet in names if sheet == wanted), None) or next(
            (sheet for sheet in names if header_key(sheet) == header_key(wanted)), None)
        if found is None:
            raise TabError(f"'{book.name}' has no month tab '{shown(wanted)}'. Its month tabs: {some(names)}.",
                           [read_tab(book, sheet).choice() for sheet in names])
        return found
    if len(names) > 1:
        raise TabError(f"'{book.name}' has {len(names)} month tabs ({some(names)}): choose one.",
                       [read_tab(book, sheet).choice() for sheet in names])
    return names[0]


def read_master(source: Source | Workbook, *, name: str | None = None, tab: str | None = None,
                exceptions: Iterable[str] = DEFAULT_EXCEPTIONS) -> tuple[Tab, SalesOrder]:
    """The month tab ``tab`` of a master file, and its sales order (no sizes yet). TabError when the tab must be chosen."""
    book = open_workbook(source, name=name)
    found = read_tab(book, choose_tab(book, tab))
    known = {style_key(style) for style in exceptions}
    missing = {program: [row.style for row in found.rows if style_key(row.program) == style_key(program)
                         and style_key(row.style) not in known] for program in EXCEPTION_PROGRAMS}
    for program, styles in missing.items():
        if styles:
            found.warnings.append(Issue("EXCEPTION_STYLE", f"{count(len(styles), 'style')} of program {program} "
                                        f"{'is' if len(styles) == 1 else 'are'} not in the list of exception styles: "
                                        f"{some(dict.fromkeys(styles))}. Their colour is the style number; if it must be "
                                        "typed by hand, add them to the list.", found.name))
    return found, SalesOrder(found.rows)
