"""Read Excel sheets (python-calamine) and turn cell values into text, quantities and dates."""

from __future__ import annotations

import io
import math
import os
import re
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Any, BinaryIO, Union

from python_calamine import CalamineWorkbook, SheetTypeEnum, SheetVisibleEnum

from .errors import InputFileError

Source = Union[str, "os.PathLike[str]", bytes, bytearray, BinaryIO]

HEADER_SEARCH_ROWS = 30
_EXCEL_EPOCH = datetime(1899, 12, 30)
# Excel serial numbers accepted as dates: 1970-01-01 .. 2099-12-31
_SERIAL_MIN, _SERIAL_MAX = 25569, 73050
_ISO_DATE = re.compile(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?")


@dataclass
class Sheet:
    name: str
    visible: bool
    rows: list[list[Any]]  # rows[0] is Excel row 1, rows[r][0] is column A


def read_workbook(source: Source, *, name: str | None = None) -> tuple[str, list[Sheet]]:
    """All worksheets of an Excel file (path, bytes or binary file) with their cell values."""
    display = name
    try:
        if isinstance(source, (bytes, bytearray)):
            workbook = CalamineWorkbook.from_filelike(io.BytesIO(bytes(source)))
        elif isinstance(source, (str, os.PathLike)):
            path = Path(source)
            display = display or path.name
            if not path.is_file():
                raise InputFileError(f"File not found: {path}")
            workbook = CalamineWorkbook.from_path(str(path))
        else:
            workbook = CalamineWorkbook.from_filelike(source)
    except InputFileError:
        raise
    except Exception as exc:  # calamine raises several types for "not an Excel file"
        raise InputFileError(f"Cannot read '{display or 'the file'}' as an Excel workbook "
                             f"(.xlsx, .xlsm, .xlsb, .xls or .ods): {exc}") from exc
    display = display or "upload.xlsx"
    try:
        sheets = []
        for meta in workbook.sheets_metadata:
            if meta.typ != SheetTypeEnum.WorkSheet:
                continue
            rows = workbook.get_sheet_by_name(meta.name).to_python(skip_empty_area=False)
            sheets.append(Sheet(meta.name, meta.visible == SheetVisibleEnum.Visible, rows))
    except Exception as exc:
        raise InputFileError(f"Cannot read the sheets of '{display}': {exc}") from exc
    finally:
        workbook.close()
    return display, sheets


def header_key(value: Any) -> str:
    """Header text for matching: lower case, letters and digits only ('Ex-Factory Date ' -> 'exfactorydate')."""
    return re.sub(r"[^a-z0-9]", "", str(value).lower()) if value is not None else ""


def find_header(rows: list[list[Any]], fields: dict[str, tuple[str, ...]],
                required: tuple[str, ...]) -> tuple[int | None, dict[str, int], int]:
    """Find the header row in the first rows of a sheet.

    ``fields`` maps a field to its header aliases (already in :func:`header_key` form, most
    preferred first). Returns (row index or None, {field: column index}, index of the best row
    looked at). When no row has every required field, the columns of the row with the most of
    them are returned, so the caller can say what is missing.
    """
    best: tuple[int, dict[str, int], int] = (-1, {}, 0)
    for r, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        keys = [header_key(v) for v in row]
        columns: dict[str, int] = {}
        for field, aliases in fields.items():
            for alias in aliases:
                if alias in keys:
                    columns[field] = keys.index(alias)
                    break
        found = sum(f in columns for f in required)
        if found == len(required):
            return r, columns, r
        if found > best[0]:
            best = (found, columns, r)
    return None, best[1], best[2]


def cell(row: list[Any], column: int | None) -> Any:
    if column is None or column >= len(row):
        return None
    return row[column]


def text(value: Any) -> str:
    """Cell value as trimmed text; whole numbers without '.0' (size 30.0 -> '30')."""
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
    return str(value).strip()


def is_date_value(value: Any) -> bool:
    return isinstance(value, (date, time, timedelta))


def parse_quantity(value: Any) -> int:
    """A whole, non-negative number; empty = 0. Raises ValueError otherwise ('1,152' is read as 1152)."""
    if value is None or value == "":
        return 0
    if isinstance(value, bool) or is_date_value(value):
        raise ValueError(value)
    try:
        if isinstance(value, (int, float)):
            number = float(value)
        else:
            raw = str(value).strip().replace(",", "")
            if not raw:
                return 0
            number = float(raw)
    except (OverflowError, ValueError) as exc:
        raise ValueError(value) from exc
    if not math.isfinite(number) or round(number) < 0 or abs(number - round(number)) > 1e-6:
        raise ValueError(value)
    return int(round(number))


def parse_date(value: Any) -> date | None:
    """An Excel date, a date serial number or 'YYYY-MM-DD' text; empty = None. Raises ValueError otherwise.

    Text like '02/03/2027' is refused rather than guessed (day-first or month-first).
    """
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if isinstance(value, float) and not math.isfinite(value):
            raise ValueError(value)
        if _SERIAL_MIN <= value <= _SERIAL_MAX:
            return (_EXCEL_EPOCH + timedelta(days=int(value))).date()
        raise ValueError(value)
    raw = str(value).strip()
    if not raw:
        return None
    match = _ISO_DATE.fullmatch(raw)
    if match:
        return date(int(match[1]), int(match[2]), int(match[3]))
    raise ValueError(value)
