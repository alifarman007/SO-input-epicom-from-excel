"""Read a Kontoor workbook (python-calamine: .xlsx and old .xls) and turn cells into text, quantities and dates.
Also reads what calamine does not give (.xlsx only): how far the cells of a sheet reach (before calamine reads it) and
the rows that are hidden in a sheet."""

from __future__ import annotations

import io
import math
import os
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any, BinaryIO, Union
from xml.sax.saxutils import unescape

from python_calamine import CalamineWorkbook

from .errors import InputFileError

Source = Union[str, "os.PathLike[str]", bytes, bytearray, BinaryIO]

# calamine reads a sheet as one block from its first to its last cell with a value, and the whole process dies (no Python
# exception) when that block does not fit in memory: a stray value in XFD1048576 makes it 550 GB. So a sheet whose cells
# reach farther than this many cells from A1 is not read (a PO tab is some 600 rows x 71 columns).
MAX_CELLS = 5_000_000
_EXCEL_EPOCH = datetime(1899, 12, 30)
_SERIAL_MIN, _SERIAL_MAX = 25569, 73050          # Excel serial numbers read as dates: 1970 .. 2099
_THOUSANDS = re.compile(r"[+-]?[1-9]\d{0,2}(?:,\d{3})+(?:\.\d*)?")          # 1,152 and 12,345,678
_ISO = re.compile(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?")
_NUMERIC = re.compile(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4}|\d{2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AaPp][Mm])?)?")
MONTHS = {name: n for n, names in enumerate((
    ("jan", "january"), ("feb", "february"), ("mar", "march"), ("apr", "april"), ("may",), ("jun", "june"),
    ("jul", "july"), ("aug", "august"), ("sep", "sept", "september"), ("oct", "october"), ("nov", "november"),
    ("dec", "december")), start=1) for name in names}
_DAY_MONTH = re.compile(r"(\d{1,2})(?:st|nd|rd|th)?[\s\-/.]+([A-Za-z]{3,9})\.?[\s\-/.,]+(\d{4}|\d{2})")
_MONTH_DAY = re.compile(r"([A-Za-z]{3,9})\.?[\s\-/.]+(\d{1,2})(?:st|nd|rd|th)?[\s,\-/.]+(\d{4}|\d{2})")


@dataclass
class Workbook:
    """An open workbook: its display name and sheet names; sheets are read on demand (each one once)."""

    name: str
    sheet_names: list[str]
    _book: Any
    data: bytes | None = None          # the bytes of the file (for the reach and the hidden rows of a sheet)
    _rows: dict[str, list[list[Any]]] = field(default_factory=dict, repr=False)
    _marks: dict[str, tuple[tuple[int, int], set[int] | None] | None] = field(default_factory=dict, repr=False)

    def find_sheet(self, wanted: str) -> str | None:
        """The real name of sheet ``wanted`` (exact, else ignoring case, spaces and punctuation)."""
        if wanted in self.sheet_names:
            return wanted
        key = header_key(wanted)
        return next((name for name in self.sheet_names if key and header_key(name) == key), None)

    def read(self, sheet: str) -> list[list[Any]]:
        """All rows of a sheet; rows[0] is Excel row 1 and rows[r][0] is column A. Raises InputFileError for a
        sheet that cannot be read, and for one whose cells reach too far (see MAX_CELLS): it is not read."""
        if sheet not in self._rows:
            marks = self._sheet_marks(sheet)
            if marks is not None and marks[0][0] * marks[0][1] > MAX_CELLS:
                rows, columns = marks[0]
                raise InputFileError(f"Sheet '{sheet}' of '{self.name}' is too big to read: its cells reach column "
                                     f"{column_letter(columns - 1)} and row {rows:,}. If that is a stray value, delete it "
                                     "(in Excel, Ctrl+End goes to the last cell), save the file and use it again.")
            try:
                self._rows[sheet] = self._book.get_sheet_by_name(sheet).to_python(skip_empty_area=False)
            except Exception as exc:
                raise InputFileError(f"Cannot read sheet '{sheet}' of '{self.name}': {exc}") from exc
        return self._rows[sheet]

    def hidden_rows(self, sheet: str) -> set[int] | None:
        """The Excel row numbers that are hidden in ``sheet`` (.xlsx / .xlsm). None when this cannot be told
        (an .xls file, a missing part, an odd workbook): it never raises."""
        marks = self._sheet_marks(sheet)
        return None if marks is None else marks[1]

    def _sheet_marks(self, sheet: str) -> tuple[tuple[int, int], set[int] | None] | None:
        """(the last row and column with a value, the hidden rows), scanned once; None when they cannot be told."""
        if sheet not in self._marks:
            try:
                xml = _sheet_xml(self.data, sheet) if self.data else None
                self._marks[sheet] = None if xml is None else (_reach(xml), _hidden_rows(xml))
            except Exception:
                self._marks[sheet] = None
        return self._marks[sheet]

    def close(self) -> None:
        try:
            self._book.close()
        except Exception:
            pass


def open_workbook(source: Source | Workbook, *, name: str | None = None) -> Workbook:
    """Open an Excel file given as a path, bytes or a binary file (a Workbook is given back as it is)."""
    if isinstance(source, Workbook):
        return source
    display = name
    try:
        if isinstance(source, (bytes, bytearray)):
            data = bytes(source)
        elif isinstance(source, (str, os.PathLike)):
            path = Path(source)
            display = display or path.name
            if not path.is_file():
                raise InputFileError(f"File not found: {path}")
            data = path.read_bytes()
        else:
            data = source.read()
            if not isinstance(data, (bytes, bytearray)):
                raise TypeError("the file must be opened in binary mode")
            data = bytes(data)
        # read from bytes: calamine then sniffs the content, so an .xlsx saved with an .xls name (or the other way
        # round) is still read; from_path would go by the extension
        book = CalamineWorkbook.from_filelike(io.BytesIO(data))
    except InputFileError:
        raise
    except Exception as exc:  # calamine raises several types for "not an Excel file"
        raise InputFileError(f"Cannot read '{display or 'the file'}' as an Excel workbook (.xlsx or .xls): "
                             f"{exc}") from exc
    try:
        names = list(book.sheet_names)
    except Exception as exc:
        book.close()
        raise InputFileError(f"Cannot read the sheet names of '{display or 'the file'}': {exc}") from exc
    return Workbook(display or "upload.xlsx", names, book, data)


# --- what calamine does not give: the reach of a sheet, its hidden rows ----------------------------

_MAX_PART = 300 * 1024 * 1024                     # a sheet part above this size (uncompressed) is not scanned
_SHEET_TAG = re.compile(r"<(?:\w+:)?sheet\b[^>]*>")
# the sheet part is scanned as bytes (no copy as text): tag and attribute names are plain ASCII; a tag may have a
# prefix (<x:row>)
_ROW_TAG = re.compile(rb"<(?:\w+:)?row\b([^>]*)>")
_ROW_NUMBER = re.compile(rb"(?<![\w:-])r\s*=\s*[\"'](\d+)[\"']")
_ROW_HIDDEN = re.compile(rb"(?<![\w:-])hidden\s*=\s*[\"'](?:1|true)[\"']", re.IGNORECASE)
# a cell with something in it: not <c r="B7" s="3"/>, an empty cell that only has a format (calamine leaves it out)
_FILLED_CELL = re.compile(rb"<(?:\w+:)?c\s[^>]*?(?<![\w:-])r\s*=\s*[\"']([A-Za-z]+)(\d+)[\"'][^>]*(?<!/)>"
                          rb"(?!</(?:\w+:)?c>)")


def _attribute(tag: str, name: str) -> str | None:
    match = re.search(rf"(?<![\w:-]){re.escape(name)}\s*=\s*(?:\"([^\"]*)\"|'([^']*)')", tag)
    return None if match is None else (match[1] if match[1] is not None else match[2])


def _sheet_xml(data: bytes, sheet: str) -> bytes | None:
    """The XML part of ``sheet`` in the ZIP of an .xlsx; None when it is not found or is too big."""
    if not data.startswith(b"PK"):
        return None
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        workbook_xml = archive.read("xl/workbook.xml").decode("utf-8", "replace")
        rid = next((_attribute(tag, "r:id") for tag in _SHEET_TAG.findall(workbook_xml)
                    if unescape(_attribute(tag, "name") or "", {"&quot;": '"', "&apos;": "'"}) == sheet), None)
        if rid is None:
            return None
        rels = archive.read("xl/_rels/workbook.xml.rels").decode("utf-8", "replace")
        target = next((_attribute(tag, "Target") for tag in re.findall(r"<Relationship\b[^>]*>", rels)
                       if _attribute(tag, "Id") == rid), None)
        if not target:
            return None
        part = target.lstrip("/") if target.startswith("/") else "xl/" + target
        if archive.getinfo(part).file_size > _MAX_PART:
            return None
        return archive.read(part)


def _reach(xml: bytes) -> tuple[int, int]:
    """(the last row, the last column) that has a cell with something in it, counted from 1; (0, 0) when none has."""
    last_row = 0
    columns: set[bytes] = set()
    for match in _FILLED_CELL.finditer(xml):
        last_row = max(last_row, int(match[2]))
        columns.add(match[1])
    return last_row, max((_column_number(letters.decode("ascii")) for letters in columns), default=0)


def _hidden_rows(xml: bytes) -> set[int] | None:
    """The numbers of the rows with hidden="1". None when a row has no number (r="...")."""
    hidden: set[int] = set()
    for match in _ROW_TAG.finditer(xml):
        number = _ROW_NUMBER.search(match[1])
        if number is None:
            return None
        if _ROW_HIDDEN.search(match[1]):
            hidden.add(int(number[1]))
    return hidden


# --- cells ----------------------------------------------------------------------------------------

def header_key(value: Any) -> str:
    """Header text for matching: lower case, letters and digits only ('Buy Request Qty ' -> 'buyrequestqty')."""
    return re.sub(r"[^a-z0-9]", "", str(value).lower()) if value is not None else ""


def column_letter(index: int) -> str:
    """0 -> 'A', 26 -> 'AA'."""
    letters = ""
    index += 1
    while index:
        index, rest = divmod(index - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def _column_number(letters: str) -> int:
    """'A' -> 1, 'AA' -> 27."""
    number = 0
    for letter in letters.upper():
        number = number * 26 + ord(letter) - 64
    return number


def cell(row: list[Any], column: int | None) -> Any:
    if column is None or column >= len(row):
        return None
    return row[column]


def is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def text(value: Any) -> str:
    """Cell value as trimmed text with single spaces; whole numbers without '.0' (112324431.0 -> '112324431')."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if math.isfinite(value) and value.is_integer():
            return str(int(value))
        return repr(value)
    if isinstance(value, datetime):
        return value.isoformat(sep=" ")
    if isinstance(value, date):
        return value.isoformat()
    return " ".join(str(value).split())


def parse_quantity(value: Any) -> int:
    """A whole, non-negative number ('1,600' and 1600.0 are read as 1600). A comma is read only as a thousands
    separator: '1,5' (1.5 in many countries) is no number. Raises ValueError otherwise."""
    if isinstance(value, (bool, date, time, timedelta)) or is_blank(value):
        raise ValueError(value)
    try:
        if isinstance(value, (int, float)):
            number = float(value)
        else:
            raw = str(value).strip()
            if "," in raw and not _THOUSANDS.fullmatch(raw):
                raise ValueError(value)
            number = float(raw.replace(",", ""))
    except (OverflowError, ValueError) as exc:
        raise ValueError(value) from exc
    if not math.isfinite(number) or round(number) < 0 or abs(number - round(number)) > 1e-6:
        raise ValueError(value)
    return int(round(number))


def parse_date(value: Any) -> date | None:
    """The date of a date cell, an Excel serial number or a text date; None when it is no date.

    Texts: ISO (2027-03-11), month names (11 Mar 2027, Mar 11, 2027, 11-Mar-27) and numbers with the month first, as
    Kontoor writes them (MM/DD/YYYY): 03/11/2027 is 11 March 2027. A text without a month-first reading (13/03/2027) is
    no date: it is never turned around in silence. A year of two digits is 20xx."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if math.isfinite(value) and _SERIAL_MIN <= int(value) <= _SERIAL_MAX:
            return (_EXCEL_EPOCH + timedelta(days=int(value))).date()
        return None
    if not isinstance(value, str):
        return None
    raw = " ".join(value.split())
    match = _ISO.fullmatch(raw)
    if match:
        return _date(match[1], int(match[2]), int(match[3]))
    match = _NUMERIC.fullmatch(raw)
    if match:
        return _date(match[3], int(match[1]), int(match[2]))
    for pattern, day_at, month_at in ((_DAY_MONTH, 1, 2), (_MONTH_DAY, 2, 1)):
        match = pattern.fullmatch(raw)
        named = MONTHS.get(match[month_at].lower()) if match else None
        if match and named:
            return _date(match[3], named, int(match[day_at]))
    return None


def _date(year: str, month: int, day: int) -> date | None:
    """The date; a year of two digits is 20xx. None when there is no such day."""
    try:
        return date(int(year) + (2000 if len(year) == 2 else 0), month, day)
    except ValueError:
        return None
