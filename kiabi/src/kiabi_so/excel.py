"""Read the Kiabi order workbook (python-calamine: .xlsx and old .xls) and turn cells into text,
quantities and dates. Also reads what calamine does not give (.xlsx only): the rows that are hidden in a
sheet, its Excel error cells (#N/A, #DIV/0!) and the date system of the workbook."""

from __future__ import annotations

import io
import math
import os
import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any, BinaryIO, Iterable, Union
from xml.sax.saxutils import unescape

from python_calamine import CalamineWorkbook, SheetVisibleEnum

from .errors import InputFileError

Source = Union[str, "os.PathLike[str]", bytes, bytearray, BinaryIO]

_EXCEL_EPOCH = datetime(1899, 12, 30)
_DAYS_1904 = 1462                                # a workbook with the 1904 date system counts its days from 1904
_SERIAL_MIN, _SERIAL_MAX = 25569, 73050          # Excel serial numbers read as dates: 1970 .. 2099
# a number with thousands commas: 1,152 and 12,345,678, or as South Asia writes it, 1,22,764 (the last group has three
# digits, the others two)
_THOUSANDS = re.compile(r"[+-]?(?:[1-9]\d{0,2}(?:,\d{3})+|[1-9]\d?(?:,\d{2})+,\d{3})(?:\.\d*)?")
_ISO = re.compile(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?")
_NUMERIC = re.compile(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4}|\d{2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AaPp][Mm])?)?")
MONTHS = {name: n for n, names in enumerate((
    ("jan", "january"), ("feb", "february"), ("mar", "march"), ("apr", "april"), ("may",), ("jun", "june"),
    ("jul", "july"), ("aug", "august"), ("sep", "sept", "september"), ("oct", "october"), ("nov", "november"),
    ("dec", "december")), start=1) for name in names}
_DAY_MONTH = re.compile(r"(\d{1,2})(?:st|nd|rd|th)?[\s\-/.]+([A-Za-z]{3,9})\.?[\s\-/.,]+(\d{4}|\d{2})")
_MONTH_DAY = re.compile(r"([A-Za-z]{3,9})\.?[\s\-/.]+(\d{1,2})(?:st|nd|rd|th)?[\s,\-/.]+(\d{4}|\d{2})")


@dataclass
class SheetMarks:
    """What the XML of a sheet says and calamine does not give."""

    hidden_rows: set[int] | None       # the Excel row numbers that are hidden; None when they cannot be told
    error_cells: dict[str, str]        # cell -> the Excel error it shows: {"L4": "#DIV/0!"}


@dataclass
class Workbook:
    """An open workbook: its display name and sheet names (the hidden sheets last); sheets are read on demand."""

    name: str
    sheet_names: list[str]
    _book: Any
    data: bytes | None = None          # the bytes of the file (for the hidden rows, error cells, date system)
    _marks: dict[str, SheetMarks | None] = field(default_factory=dict, repr=False)
    _date_1904: bool | None = field(default=None, repr=False)

    @property
    def is_xls(self) -> bool:
        """True for an old .xls file: its hidden rows and error cells cannot be told."""
        return bool(self.data) and not self.data.startswith(b"PK")

    def read(self, sheet: str) -> list[list[Any]]:
        """All rows of a sheet; rows[0] is Excel row 1 and rows[r][0] is column A."""
        try:
            return self._book.get_sheet_by_name(sheet).to_python(skip_empty_area=False)
        except Exception as exc:
            raise InputFileError(f"Cannot read sheet '{sheet}' of '{self.name}': {exc}") from exc

    def merged_blocks(self, sheet: str, columns: Iterable[int]) -> list[tuple[int, int]]:
        """(first row, last row) of every merged block of two or more rows in one of ``columns``, as indexes (0: Excel
        row 1, column A)."""
        try:
            ranges = self._book.get_sheet_by_name(sheet).merged_cell_ranges or []
        except Exception:
            return []
        wanted = set(columns)
        return [(top, bottom) for (top, left), (bottom, right) in ranges
                if bottom > top and wanted & set(range(left, right + 1))]

    def hidden_rows(self, sheet: str) -> set[int] | None:
        """The Excel row numbers that are hidden in ``sheet`` (.xlsx / .xlsm). None when this cannot be told
        (an .xls file, a missing part, an odd workbook): it never raises."""
        marks = self._sheet_marks(sheet)
        return None if marks is None else marks.hidden_rows

    def error_cells(self, sheet: str) -> dict[str, str]:
        """The cells of ``sheet`` that show an Excel error, {"L4": "#DIV/0!"} (.xlsx / .xlsm); calamine reads
        such a cell as an empty one. {} when there is none, or when it cannot be told: it never raises."""
        marks = self._sheet_marks(sheet)
        return {} if marks is None else marks.error_cells

    @property
    def date_1904(self) -> bool:
        """True when the workbook counts its dates from 1904 (old Excel for Mac): a date kept as
        a plain number is then 1,462 days later than in a normal workbook. Date cells need no care."""
        if self._date_1904 is None:
            try:
                self._date_1904 = bool(self.data) and _uses_1904(self.data)
            except Exception:
                self._date_1904 = False
        return self._date_1904

    def _sheet_marks(self, sheet: str) -> SheetMarks | None:
        """The marks of ``sheet``, scanned once; None for an .xls file, a missing part, an odd workbook."""
        if sheet not in self._marks:
            try:
                self._marks[sheet] = _scan_sheet(self.data, sheet) if self.data else None
            except Exception:
                self._marks[sheet] = None
        return self._marks[sheet]

    def close(self) -> None:
        try:
            self._book.close()
        except Exception:
            pass


def open_workbook(source: Source, *, name: str | None = None) -> Workbook:
    """Open an Excel file given as a path, bytes or a binary file."""
    display = name
    try:
        if isinstance(source, (bytes, bytearray)):
            data = bytes(source)
            book = CalamineWorkbook.from_filelike(io.BytesIO(data))
        elif isinstance(source, (str, os.PathLike)):
            path = Path(source)
            display = display or path.name
            if not path.is_file():
                raise InputFileError(f"File not found: {path}")
            # read from bytes: calamine then sniffs the content, so an .xlsx saved with an .xls name
            # (or the other way round) is still read; from_path would go by the extension
            data = path.read_bytes()
            book = CalamineWorkbook.from_filelike(io.BytesIO(data))
        else:
            data = source.read()
            if not isinstance(data, (bytes, bytearray)):
                raise TypeError("the file must be opened in binary mode")
            data = bytes(data)
            book = CalamineWorkbook.from_filelike(io.BytesIO(data))
    except InputFileError:
        raise
    except Exception as exc:  # calamine raises several types for "not an Excel file"
        raise InputFileError(f"Cannot read '{display or 'the file'}' as an Excel workbook (.xlsx or .xls): "
                             f"{exc}") from exc
    try:
        hidden = {sheet.name for sheet in book.sheets_metadata if sheet.visible != SheetVisibleEnum.Visible}
        names = sorted(book.sheet_names, key=lambda sheet: sheet in hidden)
    except Exception as exc:
        book.close()
        raise InputFileError(f"Cannot read the sheet names of '{display or 'the file'}': {exc}") from exc
    return Workbook(display or "upload.xlsx", names, book, data)


# --- what calamine does not give: hidden rows, error cells, the date system ---------------------

_MAX_PART = 300 * 1024 * 1024                     # a sheet part above this size (uncompressed) is not scanned
_SHEET_TAG = re.compile(r"<(?:\w+:)?sheet\b[^>]*>")
_WORKBOOK_PR = re.compile(r"<(?:\w+:)?workbookPr\b[^>]*>")
# the date system of an .xls file: its record 0x0022 (1: from 1904), which Excel writes right before its record 0x000E
_XLS_DATE_SYSTEM = re.compile(rb"\x22\x00\x02\x00([\x00\x01])\x00\x0e\x00\x02\x00")
# the sheet part is scanned as bytes (no copy as text): tag and attribute names are plain ASCII; a tag may have a
# prefix (<x:row>)
_FIRST_ROW = re.compile(rb"<((?:\w+:)?)row\b")
_ROW_NUMBER = re.compile(rb"(?<![\w:-])r\s*=\s*[\"'](\d+)[\"']")
_ROW_HIDDEN = re.compile(rb"(?<![\w:-])hidden\s*=\s*[\"'](?:1|true)[\"']", re.IGNORECASE)
_ERROR_TYPE = re.compile(rb"(?<![\w:-])t\s*=\s*[\"']e[\"']")          # t="e": the cell shows an Excel error
_CELL_TAG = re.compile(rb"<(?:\w+:)?c\b")
_CELL_REF = re.compile(rb"(?<![\w:-])r\s*=\s*[\"']([A-Za-z]+\d+)[\"']")
_CELL_VALUE = re.compile(rb"<(?:\w+:)?v\b[^>]*>([^<]*)<")
_CELL_END = re.compile(rb"</(?:\w+:)?c>")


def _attribute(tag: str, name: str) -> str | None:
    match = re.search(rf"(?<![\w:-]){re.escape(name)}\s*=\s*(?:\"([^\"]*)\"|'([^']*)')", tag)
    return None if match is None else (match[1] if match[1] is not None else match[2])


def _sheet_xml(data: bytes, sheet: str) -> bytes | None:
    """The XML part of ``sheet`` in the ZIP of an .xlsx; None when it is not found or is too big."""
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


def _scan_sheet(data: bytes, sheet: str) -> SheetMarks | None:
    """The hidden rows and the error cells of ``sheet``: its XML is scanned with regular expressions (no XML
    tree). None when the sheet's part cannot be read."""
    xml = _sheet_xml(data, sheet)
    return None if xml is None else SheetMarks(_hidden_rows(xml), _error_cells(xml))


def _hidden_rows(xml: bytes) -> set[int] | None:
    """The numbers of the rows with hidden="1". None when the rows cannot be told: no row tag is found, or a
    row has no number (r="...")."""
    first = _FIRST_ROW.search(xml)
    if first is None:
        return None
    # the tag as the file writes it ("<row" or "<x:row"): a fixed start is searched much faster than a pattern
    row_tag = re.compile(rb"<" + re.escape(first[1]) + rb"row\b([^>]*)>")
    hidden: set[int] = set()
    for match in row_tag.finditer(xml, first.start()):
        number = _ROW_NUMBER.search(match[1])
        if number is None:
            return None
        if b"hidden" in match[1] and _ROW_HIDDEN.search(match[1]):
            hidden.add(int(number[1]))
    return hidden


def _error_cells(xml: bytes) -> dict[str, str]:
    """The cells of the type "e" (an Excel error) and the error each shows: {"L4": "#DIV/0!"}."""
    cells: dict[str, str] = {}
    for quoted in (b'"e"', b"'e'"):                  # a plain search first: nearly every file has no such cell
        at = xml.find(quoted)
        while at >= 0:
            start, close = xml.rfind(b"<", 0, at), xml.find(b">", at)
            if start >= 0 and close >= 0 and xml.find(b">", start, at) < 0:      # inside a tag
                tag = xml[start:close + 1]
                ref = _CELL_REF.search(tag) if _CELL_TAG.match(tag) and _ERROR_TYPE.search(tag) else None
                if ref is not None:
                    value = None
                    if not tag.endswith(b"/>"):
                        end = _CELL_END.search(xml, close)
                        value = _CELL_VALUE.search(xml, close, end.start() if end else len(xml))
                    shown = unescape(value[1].decode("utf-8", "replace")).strip() if value else ""
                    cells[ref[1].decode("ascii").upper()] = shown or "#ERROR"
            at = xml.find(quoted, at + 1)
    return cells


def _uses_1904(data: bytes) -> bool:
    """True when xl/workbook.xml says date1904="1" (.xlsx), or the date system record of an .xls file says 1."""
    if not data.startswith(b"PK"):
        record = _XLS_DATE_SYSTEM.search(data)
        return record is not None and record[1] == b"\x01"
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        workbook_xml = archive.read("xl/workbook.xml").decode("utf-8", "replace")
    tag = _WORKBOOK_PR.search(workbook_xml)
    return tag is not None and (_attribute(tag[0], "date1904") or "").lower() in ("1", "true")


# --- cells ----------------------------------------------------------------------------------------

def header_key(value: Any) -> str:
    """Header text for matching: lower case, letters and digits only ('Product Color' -> 'productcolor')."""
    return re.sub(r"[^a-z0-9]", "", str(value).lower()) if value is not None else ""


def column_letter(index: int) -> str:
    """0 -> 'A', 26 -> 'AA'."""
    letters = ""
    index += 1
    while index:
        index, rest = divmod(index - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


def cell(row: list[Any], column: int | None) -> Any:
    if column is None or column >= len(row):
        return None
    return row[column]


def is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def text(value: Any) -> str:
    """Cell value as trimmed text with single spaces; whole numbers without '.0' (54.0 -> '54')."""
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


def is_date_value(value: Any) -> bool:
    return isinstance(value, (date, time, timedelta))


def parse_quantity(value: Any) -> int:
    """A whole, non-negative number ('1,152' and 1152.0 are read as 1152). A comma is read only as a thousands
    separator ('1,152', '1,22,764'): '1,5' (1.5 in many countries) is no number. Raises ValueError otherwise."""
    if isinstance(value, bool) or is_date_value(value) or is_blank(value):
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


def date_order(values: Iterable[Any]) -> str:
    """How the dates kept as text with numbers only are written in a column: "day" first (15/02/2027; also when
    nothing tells), "month" first (02/15/2027), or "both" when there are some of each."""
    found: set[str] = set()
    for value in values:
        match = _NUMERIC.fullmatch(" ".join(value.split())) if isinstance(value, str) else None
        if match and int(match[1]) > 12 >= int(match[2]):
            found.add("day")
        elif match and int(match[2]) > 12 >= int(match[1]):
            found.add("month")
    return "both" if len(found) > 1 else found.pop() if found else "day"


def reads_two_ways(value: Any) -> bool:
    """True for a text date that is another day when the month comes first: 03/04/2027."""
    match = _NUMERIC.fullmatch(" ".join(value.split())) if isinstance(value, str) else None
    return match is not None and int(match[1]) <= 12 and int(match[2]) <= 12 and int(match[1]) != int(match[2])


def parse_date(value: Any, *, date_1904: bool = False, month_first: bool = False) -> tuple[date | None, str]:
    """(the date, how it was read) of a date cell, an Excel serial number or a text date.

    Texts: ISO (2026-12-01), numbers with the day first (1/12/2026 is 1 December 2026, as Bangladesh writes
    it; ``month_first``: 12 January, see date_order; when that reading is no date the other one is used) and month
    names (1 Dec 2026, Dec 1, 2026, 30-Sep-26). A year of two digits is 20xx. ``date_1904``: the workbook counts
    its dates from 1904 (see Workbook.date_1904), for a date kept as a plain number. (None, "") when it is no
    date.
    """
    if isinstance(value, datetime):
        return value.date(), "date cell"
    if isinstance(value, date):
        return value, "date cell"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if not math.isfinite(value):
            return None, ""
        days = int(value) + (_DAYS_1904 if date_1904 else 0)
        if _SERIAL_MIN <= days <= _SERIAL_MAX:
            return (_EXCEL_EPOCH + timedelta(days=days)).date(), "Excel date number"
        return None, ""
    if not isinstance(value, str):
        return None, ""
    raw = " ".join(value.split())
    match = _ISO.fullmatch(raw)
    if match:
        found = _date(int(match[1]), int(match[2]), int(match[3]))
        return (found, "year-month-day") if found else (None, "")
    match = _NUMERIC.fullmatch(raw)
    if match:
        first, second, year = int(match[1]), int(match[2]), int(match[3])
        year += 2000 if year < 100 else 0
        readings = [(_date(year, second, first), "day/month/year"), (_date(year, first, second), "month/day/year")]
        return next((reading for reading in (reversed(readings) if month_first else readings) if reading[0]), (None, ""))
    for pattern, day_at, month_at in ((_DAY_MONTH, 1, 2), (_MONTH_DAY, 2, 1)):
        match = pattern.fullmatch(raw)
        month = MONTHS.get(match[month_at].lower()) if match else None
        if match and month:
            year = int(match[3])
            found = _date(year + (2000 if year < 100 else 0), month, int(match[day_at]))
            return (found, "month name") if found else (None, "")
    return None, ""


def _date(year: int, month: int, day: int) -> date | None:
    try:
        return date(year, month, day)
    except ValueError:
        return None
