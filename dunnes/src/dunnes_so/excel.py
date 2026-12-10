"""Load a Dunnes workbook as plain values, and read numbers, text, sizes and dates from cells."""

from __future__ import annotations

import io
import math
import re
import warnings
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime, time
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Any, BinaryIO, Union

import openpyxl
from openpyxl.utils import get_column_letter

from .errors import InputFileError

Source = Union[str, Path, bytes, bytearray, BinaryIO]
"""A file path, the file's bytes (e.g. an upload), or a binary file object."""

UNSUPPORTED_SUFFIXES = (".xls", ".xlsb", ".ods", ".csv")


@dataclass
class Sheet:
    """One worksheet as plain values. Only non-empty cells are kept, keyed by (row, column)."""

    name: str
    hidden: bool
    cells: dict[tuple[int, int], Any]
    merged: list[tuple[int, int, int, int]] = field(default_factory=list)
    """Merged ranges as (first row, first column, last row, last column)."""
    unsaved_formulas: set[tuple[int, int]] = field(default_factory=set)
    """Formula cells with no saved result: they read as empty."""
    max_row: int = 0
    max_col: int = 0
    rows: dict[int, dict[int, Any]] = field(default_factory=dict, repr=False)
    """The same cells by row: {row: {column: value}}, rows and columns in order."""

    def __post_init__(self) -> None:
        self.max_row = max((row for row, _ in self.cells), default=0)
        self.max_col = max((col for _, col in self.cells), default=0)
        self.rows = {}
        for (row, col), value in sorted(self.cells.items()):
            self.rows.setdefault(row, {})[col] = value

    def value(self, row: int, col: int) -> Any:
        return self.cells.get((row, col))

    def row(self, row: int) -> dict[int, Any]:
        """The non-empty cells of one row, {column: value}, left to right."""
        return self.rows.get(row, {})

    def merged_end(self, row: int, col: int) -> tuple[int, int]:
        """Last row and column of the merged range holding (row, col); (row, col) if not merged."""
        for first_row, first_col, last_row, last_col in self.merged:
            if first_row <= row <= last_row and first_col <= col <= last_col:
                return last_row, last_col
        return row, col

    def formula_note(self, row: int, col: int) -> str:
        """Explains an empty cell that is really a formula without a saved result."""
        if (row, col) in self.unsaved_formulas:
            return (" (the cell holds a formula whose result is empty or was never saved: check the formula, "
                    "or open the file in Excel, save it and run again)")
        return ""


@dataclass
class Workbook:
    name: str
    sheets: list[Sheet]


def cell_name(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def _read_bytes(source: Source, name: str | None) -> tuple[bytes, str]:
    name = str(name) if name else None
    if isinstance(source, (bytes, bytearray, memoryview)):
        return bytes(source), name or "upload.xlsx"
    if isinstance(source, (str, Path)):
        path = Path(source)
        if not path.is_file():
            raise InputFileError(f"File not found: {path}")
        try:
            return path.read_bytes(), name or path.name
        except PermissionError as exc:
            raise InputFileError(f"Could not read {path}: {exc}. Is it open in Excel?") from exc
        except OSError as exc:
            raise InputFileError(f"Could not read {path}: {exc}") from exc
    if hasattr(source, "read"):
        data = source.read()
        if not isinstance(data, (bytes, bytearray)):
            raise InputFileError("The file object must be opened in binary mode ('rb').")
        fallback = Path(str(getattr(source, "name", "") or "upload.xlsx")).name
        return bytes(data), name or fallback
    raise TypeError(f"Unsupported source type: {type(source).__name__}")


def load_workbook(source: Source, *, name: str | None = None) -> Workbook:
    """Read every worksheet: saved cell values, merged ranges, hidden state, unsaved formulas."""
    data, display = _read_bytes(source, name)
    suffix = Path(display).suffix.lower()
    if suffix in UNSUPPORTED_SUFFIXES:
        raise InputFileError(f"{display}: {suffix} files are not supported. Open it in Excel and save it as .xlsx.")
    if not zipfile.is_zipfile(io.BytesIO(data)):
        raise InputFileError(f"{display} is not an .xlsx workbook (it may be an old .xls file, or damaged). "
                             "Open it in Excel and save it as .xlsx.")
    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")  # openpyxl warns about unsupported extensions it skips
            values_wb = openpyxl.load_workbook(io.BytesIO(data), data_only=True)
            formulas_wb = openpyxl.load_workbook(io.BytesIO(data), data_only=False)
    except Exception as exc:  # openpyxl raises many exception types for damaged files
        raise InputFileError(f"Could not read {display} as an Excel workbook: {exc}") from exc

    sheets: list[Sheet] = []
    for ws in values_wb.worksheets:
        # Only the cells stored in the file: iter_rows() would create every cell of the used range,
        # which takes minutes and gigabytes when one stray cell sits far away (e.g. row 1,048,576).
        cells: dict[tuple[int, int], Any] = {}
        for (row, col), cell in ws._cells.items():
            value = cell.value
            if value is None or (isinstance(value, str) and not value.strip()):
                continue
            cells[(row, col)] = value
        unsaved: set[tuple[int, int]] = set()
        if ws.title in formulas_wb.sheetnames:
            for (row, col), cell in formulas_wb[ws.title]._cells.items():
                if cell.data_type == "f" and (row, col) not in cells:
                    unsaved.add((row, col))
        merged = [(r.min_row, r.min_col, r.max_row, r.max_col) for r in ws.merged_cells.ranges]
        sheets.append(Sheet(name=ws.title, hidden=ws.sheet_state != "visible", cells=cells,
                            merged=merged, unsaved_formulas=unsaved))
    values_wb.close()
    formulas_wb.close()
    return Workbook(name=display, sheets=sheets)


# --- cell values ----------------------------------------------------------------------------

def clean_text(value: Any) -> str | None:
    """Trimmed text with single spaces (8.0 -> '8'); None for an empty cell."""
    if value is None:
        return None
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = " ".join(str(value).replace(" ", " ").split())
    return text or None


def label_key(value: Any) -> str:
    """Header / label text as lower-case letters and digits only: 'No. in Pack ' -> 'noinpack'."""
    if not isinstance(value, str):
        return ""
    return re.sub(r"[^0-9a-z]+", "", value.lower())


_THOUSANDS = re.compile(r"[+-]?\d{1,3}(?:,\d{3})+(?:\.0+)?")


def parse_whole_number(value: Any) -> tuple[int | None, str | None]:
    """(number, None) for a whole number, also when stored as text; (None, None) for an empty
    cell; (None, problem) for anything else. Nothing is rounded."""
    if value is None:
        return None, None
    if isinstance(value, bool):
        return None, f"{value!r} is not a number"
    if isinstance(value, int):
        return value, None
    if isinstance(value, float):
        if math.isfinite(value) and value.is_integer():
            return int(value), None
        return None, f"{value!r} is not a whole number"
    if isinstance(value, (datetime, date, time)):
        return None, f"{jsonable(value)} is a date/time, not a number"
    text = str(value).replace(" ", " ").strip()
    if not text:
        return None, None
    if _THOUSANDS.fullmatch(text):
        text = text.replace(",", "")
    try:
        number = Decimal(text)
    except InvalidOperation:
        return None, f"{str(value).strip()!r} is not a number"
    if not number.is_finite() or number != number.to_integral_value():
        return None, f"{str(value).strip()!r} is not a whole number"
    return int(number), None


def parse_size(value: Any) -> tuple[str | None, str | None]:
    """Size as text ('8', '10R', 'XL'), kept as written; (None, problem) if unusable."""
    if value is None:
        return None, None
    if isinstance(value, (datetime, date, time)):
        return None, (f"size {jsonable(value)} is a date (Excel may have turned a size such as 6-7 "
                      "into a date)")
    if isinstance(value, bool):
        return None, f"size {value!r} is not a size"
    return clean_text(value), None


def parse_colour(value: Any) -> str | None:
    """Colour name trimmed and upper case."""
    text = clean_text(value)
    return text.upper() if text else None


def jsonable(value: Any) -> Any:
    """A cell value that json.dumps can write (dates as ISO text)."""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return str(value)
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


# --- dates ------------------------------------------------------------------------------------

_MONTHS = {"jan": 1, "january": 1, "feb": 2, "february": 2, "mar": 3, "march": 3, "apr": 4, "april": 4,
           "may": 5, "jun": 6, "june": 6, "jul": 7, "july": 7, "aug": 8, "august": 8, "sep": 9, "sept": 9,
           "september": 9, "oct": 10, "october": 10, "nov": 11, "november": 11, "dec": 12, "december": 12}
_TIME = r"(?:[ t]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?"
_ISO_DATE = re.compile(rf"(\d{{4}})[-/.](\d{{1,2}})[-/.](\d{{1,2}}){_TIME}")
_NUMERIC_DMY = re.compile(rf"(\d{{1,2}})[-/.](\d{{1,2}})[-/.](\d{{4}}|\d{{2}}){_TIME}")
_DAY_MONTH_YEAR = re.compile(r"(\d{1,2})(?:st|nd|rd|th)?[ \-/.]*([a-z]+)\.?[ \-/.,]*(\d{4}|\d{2})")
_MONTH_DAY_YEAR = re.compile(r"([a-z]+)\.?[ \-/.]*(\d{1,2})(?:st|nd|rd|th)?[ ,\-/.]*(\d{4})")


def _year(text: str) -> int:
    return 2000 + int(text) if len(text) == 2 else int(text)


def _date(year: int, month: int | None, day: int) -> date | None:
    if month is None:
        return None
    try:
        return date(year, month, day)
    except ValueError:
        return None


def parse_date(value: Any) -> tuple[date | None, str | None]:
    """A cell value as a date: (date, note); (None, None) if it is not a date.

    Excel dates are exact. Text dates: ISO (2027-10-01), day-first numbers (01/10/2027, the
    Irish/UK order) and month names (1 Oct 2027). ``note`` says when a numeric text date was
    read day-first although day and month could be swapped.
    """
    if isinstance(value, datetime):
        return value.date(), None
    if isinstance(value, date):
        return value, None
    if not isinstance(value, str):
        return None, None
    text = " ".join(value.strip().lower().split())
    if m := _ISO_DATE.fullmatch(text):
        return _date(int(m[1]), int(m[2]), int(m[3])), None
    if m := _NUMERIC_DMY.fullmatch(text):
        day, month, year = int(m[1]), int(m[2]), _year(m[3])
        result = _date(year, month, day)
        note = None
        if result is not None and day <= 12 and month <= 12 and day != month:
            note = f"'{value.strip()}' was read day-first as {result.isoformat()}"
        return result, note
    if m := _DAY_MONTH_YEAR.fullmatch(text):
        return _date(_year(m[3]), _MONTHS.get(m[2]), int(m[1])), None
    if m := _MONTH_DAY_YEAR.fullmatch(text):
        return _date(int(m[3]), _MONTHS.get(m[1]), int(m[2])), None
    return None, None
