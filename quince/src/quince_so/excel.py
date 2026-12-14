"""Read the Quince forecast workbook (python-calamine: .xlsx and old .xls) and turn cells into text,
quantities and dates."""

from __future__ import annotations

import io
import math
import os
import re
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any, BinaryIO, Union

from python_calamine import CalamineWorkbook

from .errors import InputFileError

Source = Union[str, "os.PathLike[str]", bytes, bytearray, BinaryIO]

_EXCEL_EPOCH = datetime(1899, 12, 30)
_SERIAL_MIN, _SERIAL_MAX = 25569, 73050          # Excel serial numbers read as dates: 1970 .. 2099
_ISO = re.compile(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?")
_NUMERIC = re.compile(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4}|\d{2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AaPp][Mm])?)?")
MONTHS = {name: n for n, names in enumerate((
    ("jan", "january"), ("feb", "february"), ("mar", "march"), ("apr", "april"), ("may",), ("jun", "june"),
    ("jul", "july"), ("aug", "august"), ("sep", "sept", "september"), ("oct", "october"), ("nov", "november"),
    ("dec", "december")), start=1) for name in names}
_DAY_MONTH = re.compile(r"(\d{1,2})(?:st|nd|rd|th)?[\s\-/.]+([A-Za-z]{3,9})\.?[\s\-/.,]+(\d{4})")
_MONTH_DAY = re.compile(r"([A-Za-z]{3,9})\.?[\s\-/.]+(\d{1,2})(?:st|nd|rd|th)?[\s,\-/.]+(\d{4})")


@dataclass
class Workbook:
    """An open workbook: its display name and sheet names; sheets are read on demand."""

    name: str
    sheet_names: list[str]
    _book: Any

    def find_sheet(self, wanted: str) -> str | None:
        """The real name of sheet ``wanted`` (exact, else ignoring case, spaces and punctuation)."""
        if wanted in self.sheet_names:
            return wanted
        key = header_key(wanted)
        return next((name for name in self.sheet_names if header_key(name) == key), None)

    def read(self, sheet: str) -> list[list[Any]]:
        """All rows of a sheet; rows[0] is Excel row 1 and rows[r][0] is column A."""
        try:
            return self._book.get_sheet_by_name(sheet).to_python(skip_empty_area=False)
        except Exception as exc:
            raise InputFileError(f"Cannot read sheet '{sheet}' of '{self.name}': {exc}") from exc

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
            book = CalamineWorkbook.from_filelike(io.BytesIO(bytes(source)))
        elif isinstance(source, (str, os.PathLike)):
            path = Path(source)
            display = display or path.name
            if not path.is_file():
                raise InputFileError(f"File not found: {path}")
            # read from bytes: calamine then sniffs the content, so an .xlsx saved with an .xls name
            # (or the other way round) is still read; from_path would go by the extension
            book = CalamineWorkbook.from_filelike(io.BytesIO(path.read_bytes()))
        else:
            book = CalamineWorkbook.from_filelike(source)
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
    return Workbook(display or "upload.xlsx", names, book)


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
    """A whole, non-negative number ('1,152' and 1152.0 are read as 1152). Raises ValueError otherwise."""
    if isinstance(value, bool) or is_date_value(value) or is_blank(value):
        raise ValueError(value)
    try:
        number = float(value) if isinstance(value, (int, float)) else float(str(value).strip().replace(",", ""))
    except (OverflowError, ValueError) as exc:
        raise ValueError(value) from exc
    if not math.isfinite(number) or round(number) < 0 or abs(number - round(number)) > 1e-6:
        raise ValueError(value)
    return int(round(number))


def parse_date(value: Any) -> tuple[date | None, str]:
    """(the date, how it was read) of a date cell, an Excel serial number or a text date.

    Texts: ISO (2026-12-01), numbers with the day first (1/12/2026 is 1 December 2026, as the file name
    "...1202" and Bangladesh write it; when the day-first reading is no date, as in 12/15/2026, the
    month-first one is used) and month names (1 Dec 2026, Dec 1, 2026). (None, "") when it is no date.
    """
    if isinstance(value, datetime):
        return value.date(), "date cell"
    if isinstance(value, date):
        return value, "date cell"
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if math.isfinite(value) and _SERIAL_MIN <= value <= _SERIAL_MAX:
            return (_EXCEL_EPOCH + timedelta(days=int(value))).date(), "Excel date number"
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
        day_first = _date(year, second, first)
        if day_first is not None:
            return day_first, "day/month/year"
        month_first = _date(year, first, second)
        return (month_first, "month/day/year") if month_first else (None, "")
    for pattern, day_at, month_at in ((_DAY_MONTH, 1, 2), (_MONTH_DAY, 2, 1)):
        match = pattern.fullmatch(raw)
        month = MONTHS.get(match[month_at].lower()) if match else None
        if match and month:
            found = _date(int(match[3]), month, int(match[day_at]))
            return (found, "month name") if found else (None, "")
    return None, ""


def _date(year: int, month: int, day: int) -> date | None:
    try:
        return date(year, month, day)
    except ValueError:
        return None
