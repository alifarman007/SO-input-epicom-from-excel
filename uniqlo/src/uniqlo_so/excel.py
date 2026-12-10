"""Read the Uniqlo (GU) export workbooks (python-calamine: .xlsx and old .xls) and turn cells into
text, quantities and dates."""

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

HEADER_SEARCH_ROWS = 10
_EXCEL_EPOCH = datetime(1899, 12, 30)
_SERIAL_MIN, _SERIAL_MAX = 25569, 73050          # Excel serial numbers read as dates: 1970 .. 2099
_ISO_DATE = re.compile(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?")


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


# --- header ---------------------------------------------------------------------------------------

def header_key(value: Any) -> str:
    """Header text for matching: lower case, letters and digits only ('Order Qty(pcs)' -> 'orderqtypcs')."""
    return re.sub(r"[^a-z0-9]", "", str(value).lower()) if value is not None else ""


def find_header(rows: list[list[Any]], fields: dict[str, tuple[str, ...]],
                required: tuple[str, ...]) -> tuple[int | None, dict[str, list[int]], int]:
    """Find the header row among the first rows of a sheet.

    ``fields`` maps a field to its header aliases (in :func:`header_key` form, preferred first).
    Returns (row index or None, {field: every column index with that header}, best row looked at).
    When no row has every required field, the columns of the row with the most of them are
    returned, so the caller can say what is missing.
    """
    best: tuple[int, dict[str, list[int]], int] = (-1, {}, 0)
    for r, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        keys = [header_key(v) for v in row]
        columns: dict[str, list[int]] = {}
        for field, aliases in fields.items():
            for alias in aliases:
                found = [c for c, key in enumerate(keys) if key == alias]
                if found:
                    columns[field] = found
                    break
        hits = sum(f in columns for f in required)
        if hits == len(required):
            return r, columns, r
        if hits > best[0]:
            best = (hits, columns, r)
    return None, best[1], best[2]


def column_letter(index: int) -> str:
    """0 -> 'A', 26 -> 'AA'."""
    letters = ""
    index += 1
    while index:
        index, rest = divmod(index - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


# --- cell values ----------------------------------------------------------------------------------

def cell(row: list[Any], column: int | None) -> Any:
    if column is None or column >= len(row):
        return None
    return row[column]


def is_blank(value: Any) -> bool:
    return value is None or (isinstance(value, str) and not value.strip())


def text(value: Any) -> str:
    """Cell value as trimmed text; whole numbers without '.0' (103184788.0 -> '103184788')."""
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


def parse_date(value: Any) -> date | None:
    """A date from a date cell, an ISO-like text (2027-04-19, 2027/04/19) or an Excel serial number."""
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if math.isfinite(value) and _SERIAL_MIN <= value <= _SERIAL_MAX:
            return (_EXCEL_EPOCH + timedelta(days=int(value))).date()
        return None
    if isinstance(value, str):
        match = _ISO_DATE.fullmatch(value.strip())
        if match:
            try:
                return date(int(match[1]), int(match[2]), int(match[3]))
            except ValueError:
                return None
    return None
