"""Read the Next workbook (python-calamine: .xlsx and old .xls) and turn cells into text, numbers and dates. Also
reads what calamine does not give (.xlsx only): how far the cells of a sheet reach (before calamine reads it), the rows
that are hidden in a sheet, its Excel error cells (#N/A, #DIV/0!) and the date system of the workbook."""

from __future__ import annotations

import io
import math
import os
import re
import string
import struct
import zipfile
import zlib
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from decimal import ROUND_HALF_UP, Decimal, localcontext
from pathlib import Path
from typing import Any, BinaryIO, Iterable, Iterator, Union
from xml.parsers import expat

from python_calamine import CalamineWorkbook, SheetVisibleEnum

from .errors import InputFileError, UnreadableFile

Source = Union[str, "os.PathLike[str]", bytes, bytearray, BinaryIO]

_EXCEL_EPOCH = datetime(1899, 12, 30)
_DAYS_1904 = 1462                                # a workbook with the 1904 date system counts its days from 1904
_SERIAL_MIN, _SERIAL_MAX = 25569, 73050          # Excel serial numbers read as dates: 1970 .. 2099
# a number with thousands commas: 1,152 and 12,345,678, or as South Asia writes it, 1,22,764 (the last group has three
# digits, the others two)
_THOUSANDS = re.compile(r"[+-]?(?:[1-9]\d{0,2}(?:,\d{3})+|[1-9]\d?(?:,\d{2})+,\d{3})(?:\.\d*)?")
_PLAIN_NUMBER = re.compile(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)")
_NOT_KEY = re.compile(r"[^a-z0-9]")
SIX_DECIMALS = Decimal("0.000001")               # a quantity is read to 6 decimals: Excel's 121.80000000000001 is 121.8
_ISO = re.compile(r"(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[ T]\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)?")
_NUMERIC = re.compile(r"(\d{1,2})[-/.](\d{1,2})[-/.](\d{4}|\d{2})(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AaPp][Mm])?)?")
MONTHS = {name: n for n, names in enumerate((
    ("jan", "january"), ("feb", "february"), ("mar", "march"), ("apr", "april"), ("may",), ("jun", "june"),
    ("jul", "july"), ("aug", "august"), ("sep", "sept", "september"), ("oct", "october"), ("nov", "november"),
    ("dec", "december")), start=1) for name in names}
_DAY_MONTH = re.compile(r"(\d{1,2})(?:st|nd|rd|th)?[\s\-/.]+([A-Za-z]{3,9})\.?[\s\-/.,]+(\d{4}|\d{2})")
_MONTH_DAY = re.compile(r"([A-Za-z]{3,9})\.?[\s\-/.]+(\d{1,2})(?:st|nd|rd|th)?[\s,\-/.]+(\d{4}|\d{2})")
# A sheet is read as a block from its first to its last cell with a value (rows x columns): calamine allocates that
# block in one piece, and the process dies (no Python exception) when that fails, e.g. for a value in A1 and one in
# XFD1048576 (550 GB). A sheet whose cells reach farther than this many cells from A1 is not read (a Next report is
# some 200 rows x 21 columns).
MAX_CELLS = 2_000_000
MAX_NUMBER = Decimal(1_000_000_000)              # a quantity or a Total above this is no number (INVALID_NUMBER)


class SheetNotRead(UnreadableFile):
    """A sheet that is not read: its cells reach too far (SheetTooBig), or how far they reach cannot be told
    (SheetUnreadable). ``not_read``: why, for a message that names the sheet ("Sheet 'Data' " + not_read)."""

    def __init__(self, book: str, sheet: str, why: str, not_read: str):
        self.sheet, self.not_read = sheet, not_read
        super().__init__(f"Sheet '{sheet}' of '{book}' {why}")


class SheetTooBig(SheetNotRead):
    """A sheet whose cells reach too far to be read (see MAX_CELLS); it is not read."""

    def __init__(self, book: str, sheet: str, extent: "Extent"):
        self.extent = extent
        super().__init__(book, sheet, f"is too big to read: {extent.describe()}",
                         f"is not read, as it is too big: {extent.describe()}")


class SheetUnreadable(SheetNotRead):
    """A sheet of an .xlsx whose reach cannot be measured before calamine reads it (a damaged or odd file, see
    _read_package and _SheetReader); it is not read."""

    def __init__(self, book: str, sheet: str, reason: str):
        self.reason = reason
        save = "Open the file in Excel, save it again (as .xlsx) and use the saved file."
        super().__init__(book, sheet, f"cannot be read safely: {reason}. {save}",
                         f"is not read, as it cannot be read safely: {reason}.")


@dataclass(frozen=True)
class Extent:
    """How far the cells of a sheet with a value reach, counted from A1."""

    rows: int                          # the last row with a value (1-based; 0: no value)
    columns: int                       # the last column with a value (1 is A)
    row_cell: str = ""                 # a cell in that row ("A1048576"); "" when not known (or not too far)
    column_cell: str = ""              # a cell in that column ("XFD1")
    part_size: int | None = None       # set when the sheet's XML is too big to look at (its size in bytes)

    @property
    def cells(self) -> int:
        return MAX_CELLS + 1 if self.part_size is not None else self.rows * self.columns

    def describe(self) -> str:
        """Why it is not read, for a message."""
        if self.part_size is not None:
            return f"its data is {self.part_size / 1024 / 1024:,.0f} MB, more than is read."
        cells = self.row_cell if self.row_cell == self.column_cell else " and ".join(c for c in (self.column_cell,
                                                                                             self.row_cell) if c)
        if self.rows >= _FAR or self.columns >= _FAR:            # (a built file: no Excel sheet reaches so far)
            return (f"its cells reach beyond any row or column of Excel{f' ({cells[:60]})' if cells else ''}. Delete "
                    "the stray value and save the file again.")
        return (f"its cells reach column {column_letter(self.columns - 1)} and row {self.rows:,}"
                f"{f' ({cells})' if cells else ''}, so it would be read as {self.rows * self.columns:,} cells (at most "
                f"{MAX_CELLS:,} are read). If that is a stray value, delete it (in Excel, Ctrl+End goes to the last "
                "cell) and save the file again.")


@dataclass
class SheetScan:
    """What the XML of an .xlsx sheet says, read before calamine reads the sheet (see _SheetReader)."""

    extent: Extent                     # how far its cells with a value reach
    hidden_rows: set[int] | None       # the Excel row numbers that are hidden; None when they cannot be told
    error_cells: dict[str, str]        # cell -> the Excel error it shows: {"L4": "#DIV/0!"}


@dataclass
class Workbook:
    """An open workbook: its display name and sheet names (the hidden sheets last); sheets are read on demand."""

    name: str
    sheet_names: list[str]
    _book: Any
    data: bytes | None = None          # the bytes of the file (for the reach, hidden rows, error cells, date system)
    order: list[str] | None = None     # the sheet names in the workbook's order (as calamine gives them)
    _scans: dict[str, SheetScan | tuple[type, tuple]] = field(default_factory=dict, repr=False)
    _package: Any = field(default=None, repr=False)                   # _Package, or the _Unreadable it raised
    _date_1904: bool | None = field(default=None, repr=False)
    _loaded: tuple[str, Any] | None = field(default=None, repr=False)     # the last sheet calamine read
    _budget: int = field(default=0, repr=False)                       # the bytes of sheet XML measured so far

    @property
    def container(self) -> str:
        """"zip" (an .xlsx, .xlsm ...: a ZIP archive from the first byte), "xls" (an old Excel 97-2003 file) or "other".
        calamine also opens a ZIP archive that has other data in front of it, or an .xls file with an archive in it,
        whatever their first bytes: such a file ("other") is never read, as its sheets cannot be measured."""
        return _container(self.data)

    @property
    def is_xls(self) -> bool:
        """True for an old .xls file: its hidden rows and error cells cannot be told."""
        return self.container == "xls"

    @property
    def kind(self) -> str:
        """"xlsx" (also .xlsm), "xls" (an old Excel 97-2003 file) or "other" (.xlsb, .ods, anything else)."""
        container = self.container
        if container != "zip":
            return container
        try:
            with zipfile.ZipFile(io.BytesIO(self.data or b"")) as archive:
                return "xlsx" if "xl/workbook.xml" in {_zip_key(name) for name in archive.namelist()} else "other"
        except Exception:
            return "other"

    def read(self, sheet: str, nrows: int | None = None) -> list[list[Any]]:
        """The rows of a sheet (only the first ``nrows`` when given); rows[0] is Excel row 1 and rows[r][0] is column A.
        Raises SheetTooBig or SheetUnreadable (InputFileErrors) for a sheet that must not be read: it is not read."""
        loaded = self._load(sheet)
        try:
            return loaded.to_python(skip_empty_area=False, nrows=nrows) if nrows else loaded.to_python(
                skip_empty_area=False)
        except Exception as exc:
            raise InputFileError(f"Cannot read sheet '{sheet}' of '{self.name}': {exc}") from exc

    def _load(self, sheet: str) -> Any:
        """The sheet as calamine reads it (kept for the next read of the same sheet). An .xlsx sheet is measured from
        its XML first: calamine never sees one that reaches too far (see MAX_CELLS) or that could not be measured."""
        if self._loaded is not None and self._loaded[0] == sheet:
            return self._loaded[1]
        container = self.container
        if container == "zip":
            self.scan(sheet, measured=True)
        elif container != "xls":
            raise SheetUnreadable(self.name, sheet, "the file is neither a plain .xlsx nor a plain .xls file (calamine "
                                                    "would read a ZIP archive in it that does not start at its first byte)")
        try:
            loaded = self._book.get_sheet_by_name(sheet)
        except Exception as exc:
            raise InputFileError(f"Cannot read sheet '{sheet}' of '{self.name}': {exc}") from exc
        end = loaded.end                         # (row, column) of the last cell, from 0; None: no cell
        if end is not None and (end[0] + 1) * (end[1] + 1) > MAX_CELLS:
            # (an .xls sheet: measured once read, before it becomes Python lists; for an .xlsx this backs up the measure
            # above)
            raise SheetTooBig(self.name, sheet, Extent(end[0] + 1, end[1] + 1))
        self._loaded = (sheet, loaded)
        return loaded

    def scan(self, sheet: str, *, measured: bool = False) -> SheetScan:
        """What the XML of ``sheet`` says (an .xlsx only), read once. Raises SheetUnreadable when it cannot be told, and
        with ``measured`` SheetTooBig when its cells reach too far (see MAX_CELLS)."""
        if sheet not in self._scans:
            try:
                self._scans[sheet] = self._scan(sheet)
            except _PartTooBig as exc:
                self._scans[sheet] = (SheetTooBig, (self.name, sheet, Extent(0, 0, part_size=exc.size)))
            except _Unreadable as exc:
                self._scans[sheet] = (SheetUnreadable, (self.name, sheet, str(exc)))
            except Exception as exc:             # (anything else: not read either, never given to calamine unmeasured)
                self._scans[sheet] = (SheetUnreadable, (self.name, sheet, f"{type(exc).__name__}: {exc}"))
        found = self._scans[sheet]
        if isinstance(found, tuple):
            raise found[0](*found[1])
        if measured and found.extent.cells > MAX_CELLS:
            raise SheetTooBig(self.name, sheet, found.extent)
        return found

    def _scan(self, sheet: str) -> SheetScan:
        package = self._parts()
        if sheet in package.unclear:
            raise _Unreadable(package.unclear[sheet])
        parts = package.parts.get(sheet)
        if not parts:
            raise _Unreadable("its part is not found")
        if max(part.file_size for part in parts) > _MAX_MEASURED:
            raise _PartTooBig(max(part.file_size for part in parts))
        size = sum(part.file_size for part in parts)             # (more is never inflated: see _inflate)
        if self._budget + size > _MAX_WORKBOOK:
            raise _Unreadable(f"the sheets of the file hold more than {_MAX_WORKBOOK // 1024 // 1024} MB of data, more "
                              "than is read")
        self._budget += size
        scans = [_scan_part(self.data, part) for part in parts]
        if len(scans) == 1:
            return scans[0]
        # the ZIP holds the part more than once (calamine reads one of them): the farthest reach counts
        return SheetScan(_farthest([scan.extent for scan in scans]), None, {})

    def _parts(self) -> _Package:
        """The parts of the sheets (read once); raises _Unreadable when they cannot be told."""
        if self._package is None:
            try:
                if self.container != "zip":
                    raise _Unreadable("the file is no .xlsx")
                self._package = _read_package(self.data, self.order if self.order is not None else self.sheet_names)
            except _Unreadable as exc:
                self._package = exc
            except Exception as exc:             # (a damaged ZIP archive ...)
                self._package = _Unreadable(f"its parts cannot be read ({type(exc).__name__}: {exc})")
        if isinstance(self._package, _Unreadable):
            raise self._package
        return self._package

    def extent(self, sheet: str) -> Extent | None:
        """How far the cells of ``sheet`` with a value reach, from its XML (.xlsx / .xlsm), without reading it with
        calamine. None when this cannot be told (an .xls file; an .xlsx sheet that cannot be read safely)."""
        try:
            return self.scan(sheet).extent
        except SheetTooBig as exc:               # (a part too big to look at)
            return exc.extent
        except InputFileError:
            return None

    def hidden_rows(self, sheet: str) -> set[int] | None:
        """The Excel row numbers that are hidden in ``sheet`` (.xlsx / .xlsm). None when this cannot be told
        (an .xls file, a missing part, an odd workbook): it never raises."""
        try:
            return self.scan(sheet).hidden_rows
        except InputFileError:
            return None

    def error_cells(self, sheet: str) -> dict[str, str]:
        """The cells of ``sheet`` that show an Excel error, {"L4": "#DIV/0!"} (.xlsx / .xlsm); calamine reads
        such a cell as an empty one. {} when there is none, or when it cannot be told: it never raises."""
        try:
            return self.scan(sheet).error_cells
        except InputFileError:
            return {}

    @property
    def date_1904(self) -> bool:
        """True when the workbook counts its dates from 1904 (old Excel for Mac): a date kept as
        a plain number is then 1,462 days later than in a normal workbook. Date cells need no care."""
        if self._date_1904 is None:
            try:
                if self.container == "xls":
                    record = _XLS_DATE_SYSTEM.search(self.data or b"")
                    self._date_1904 = record is not None and record[1] == b"\x01"
                else:
                    self._date_1904 = self._parts().date_1904
            except Exception:
                self._date_1904 = False
        return self._date_1904

    def close(self) -> None:
        self._loaded = None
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
        order = list(book.sheet_names)
        hidden = {sheet.name for sheet in book.sheets_metadata if sheet.visible != SheetVisibleEnum.Visible}
        names = sorted(order, key=lambda sheet: sheet in hidden)
    except Exception as exc:
        book.close()
        raise InputFileError(f"Cannot read the sheet names of '{display or 'the file'}': {exc}") from exc
    return Workbook(display or "upload.xlsx", names, book, data, order)


# --- what calamine does not give: how far a sheet reaches, hidden rows, error cells, the date system ---------------
#
# calamine (0.38, in python-calamine 0.10) reads a sheet as one block from its first to its last cell with a value and
# allocates that block in one piece: the process dies (no Python exception) when that fails, e.g. for a value in A1 and
# one in XFD1048576 (550 GB). So an .xlsx sheet is given to calamine only once its XML has been read here and measured:
#   - its part is found as calamine finds it: _rels/.rels names the workbook part, whose relationships name the part of
#     each sheet (the ids and targets as written, the names of the ZIP entries in any case);
#   - the part is inflated here, its bytes counted and checked against the ZIP's headers (size, CRC): the size a header
#     gives is not trusted;
#   - it is read with expat, a real XML parser (linear time; it accepts well-formed XML only), and its cells are placed
#     as calamine places them (see _SheetReader).
# What cannot be measured here makes the sheet unreadable (SheetUnreadable): it is not read. That covers the files of
# Excel and of other programs, and says what is wrong. It is no proof against a file built on purpose: a ZIP archive in
# which Python's zipfile and calamine's ZIP reader find different parts, or text that calamine copies into many cells.
# So the portal reads uploads in a process of its own (see isolated.py), where such a file only ends that process.

_MAX_MEASURED = 32 * 1024 * 1024        # a sheet part bigger than this (inflated) is too big to read
_MAX_WORKBOOK = 64 * 1024 * 1024        # the sheet parts measured in one workbook, all together (it takes some seconds)
_MAX_PACKAGE_PART = 8 * 1024 * 1024     # _rels/.rels, the workbook part and its relationships (some KB in a real file)
_CHUNK = 1024 * 1024
_FAR = 2 ** 32                          # calamine keeps a row or column number in 32 bits: from here on it would wrap
_MAX_DEPTH = 100                        # elements inside elements (some 10 in Excel's files): deeper is not read
_ZIP_START = b"PK\x03\x04"
_ZIP_END = b"PK\x05\x06"
_OLE2 = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_LOCAL_HEADER = struct.Struct("<4s2B4HL2L2H")   # a ZIP entry's local header (zipfile's structFileHeader)
_ASCII_LOWER = str.maketrans(string.ascii_uppercase, string.ascii_lowercase)
_REFERENCE = re.compile(r"([A-Za-z]*)([0-9]*)")  # a cell reference as calamine reads it (ASCII letters, then digits)
_ENTITY = re.compile(r"&(?:#([0-9]{1,8})|#x([0-9A-Fa-f]{1,8})|(lt|gt|amp|apos|quot));")
_NAMED = {"lt": "<", "gt": ">", "amp": "&", "apos": "'", "quot": '"'}
_SHEET_TYPES = frozenset({"worksheet", "chartsheet", "dialogsheet"})
_SHEET_RELATIONSHIP = re.compile(rb"/(?:worksheet|chartsheet|dialogsheet|macrosheet|xlMacrosheet)[\"']", re.I)
_SPACE = b" \t\r\n"
# the date system of an .xls file: its record 0x0022 (1: from 1904), which Excel writes right before its record 0x000E
_XLS_DATE_SYSTEM = re.compile(rb"\x22\x00\x02\x00([\x00\x01])\x00\x0e\x00\x02\x00")


class _Unreadable(Exception):
    """Why a sheet (or the whole workbook) cannot be measured: it is not read (SheetUnreadable)."""


class _PartTooBig(Exception):
    def __init__(self, size: int):
        super().__init__(size)
        self.size = size


class _SheetDataEnd(Exception):
    """calamine reads no further than the end of <sheetData>."""


def _container(data: bytes | None) -> str:
    """See Workbook.container. An .xls file with a workbook's ZIP archive in it is not read (calamine reads that archive
    when the .xls itself cannot be read); the theme that Excel 2007 and later keep in an .xls as a ZIP is no such one."""
    if not data:
        return "other"
    if data.startswith(_ZIP_START):
        return "zip"
    if data.startswith(_OLE2):
        return "other" if _ZIP_END in data and _workbook_inside(data) else "xls"
    return "other"


def _workbook_inside(data: bytes) -> bool:
    """True when the ZIP archive that Python finds in an .xls file holds a workbook: an .xlsx, .xlsb or .ods part, or
    any relationship to a sheet. False for Excel's theme (theme/theme/themeManager.xml and theme1.xml: no sheet in it)
    and for an archive that cannot be opened."""
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:
            names = {_zip_key(name): name for name in archive.namelist()}
            if names.keys() & {"xl/workbook.xml", "xl/workbook.bin", "mimetype", "content.xml"}:
                return True
            return any(_SHEET_RELATIONSHIP.search(archive.open(name).read(_MAX_PACKAGE_PART))
                       for key, name in names.items() if key.endswith(".rels"))
    except Exception:
        return False


def _zip_key(name: str) -> str:
    """A ZIP entry name as calamine looks it up: in any case (ASCII), '\\' as '/'."""
    return name.replace("\\", "/").translate(_ASCII_LOWER)


@dataclass
class _Package:
    """What calamine reads of an .xlsx: the ZIP entries of each sheet (calamine reads one of them; usually there is just
    one), the sheets whose part cannot be told (why), and the date system."""

    parts: dict[str, list[zipfile.ZipInfo]]
    unclear: dict[str, str]
    date_1904: bool


def _read_package(data: bytes, names: list[str]) -> _Package:
    """The parts of the sheets ``names`` (calamine's sheet names, in the workbook's order), found as calamine finds
    them. Raises _Unreadable when the workbook is not what calamine reads (see the comment above)."""
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        if _archive_offset(data) != 0:
            raise _Unreadable("the ZIP archive of the file does not start at its first byte")
        entries: dict[str, list[zipfile.ZipInfo]] = {}
        for info in archive.infolist():
            entries.setdefault(_zip_key(info.filename), []).append(info)
    if "xl/workbook.bin" in entries or "mimetype" in entries:       # calamine could read it as an .xlsb or .ods file
        raise _Unreadable("the file holds the parts of an .xlsb or .ods file too")

    def small(path: str) -> bytes:
        found = entries.get(_zip_key(path), [])
        if len(found) != 1:
            raise _Unreadable(f"its part {path} is {'missing' if not found else 'in the file more than once'}")
        try:
            return b"".join(_inflate(data, found[0], _MAX_PACKAGE_PART))
        except _PartTooBig as exc:
            raise _Unreadable(f"its part {path} is too big ({exc.size:,} bytes)") from None

    documents = [found for found in map(dict, _read_xml(small("_rels/.rels"), "Relationships", "Relationship")[0])
                 if found.get("Type", "").endswith("/relationships/officeDocument")]
    if not documents:
        raise _Unreadable("its _rels/.rels names no workbook part")
    target = _unescape(documents[-1].get("Target", ""))             # (the last one counts, entities replaced)
    cut = target.rfind("/")
    folder, file = (target[:cut + 1], target[cut + 1:]) if cut >= 0 else ("", target)
    folder = folder[1:] if folder.startswith("/") else folder
    if not file:
        raise _Unreadable("its _rels/.rels names no workbook part")
    sheets, settings = _read_xml(small(folder + file), "workbook", "sheet", "workbookPr")
    relationships: dict[str, tuple[str, str]] = {}
    for found in map(dict, _read_xml(small(f"{folder}_rels/{file}.rels"), "Relationships", "Relationship")[0]):
        if "Id" in found:                                          # (as written: entities are not replaced)
            relationships[found["Id"]] = (found.get("Target", ""), found.get("Type", ""))
    listed = [(_unescape(dict(attributes).get("name", "")), _relationship_id(attributes)) for attributes in sheets]
    if [name for name, _ in listed] != list(names):
        raise _Unreadable("its sheets are not those calamine reads")
    parts: dict[str, list[zipfile.ZipInfo]] = {}
    unclear: dict[str, str] = {}
    for name, rid in listed:
        if name in parts or name in unclear:                       # calamine reads the first sheet of a name
            continue
        relationship = relationships.get(rid) if rid is not None else None
        if relationship is None:
            unclear[name] = "its part is not named in the relationships of the workbook"
            continue
        target, kind = relationship
        path = target[1:] if target.startswith("/") else folder + target
        if kind.rsplit("/", 1)[-1] not in _SHEET_TYPES or not path.isascii():
            unclear[name] = f"its part {path!r} is not a sheet as calamine reads one"
            continue
        if not entries.get(_zip_key(path)):
            unclear[name] = f"its part {path} is missing"
            continue
        parts[name] = entries[_zip_key(path)]
    return _Package(parts, unclear, _date_1904(settings))


def _date_1904(settings: list[list[tuple[str, str]]]) -> bool:
    """The date system as calamine reads it: every <workbookPr> (any prefix) with an attribute date1904 sets it, to its
    value as written being "1" or "true". (Excel 2013 and later write an <x15:workbookPr> without it after the real
    one: it changes nothing.)"""
    date_1904 = False
    for attributes in settings:
        value = next((value for key, value in attributes if key == "date1904"), None)
        if value is not None:
            date_1904 = value in ("1", "true")
    return date_1904


def _archive_offset(data: bytes) -> int:
    """How far the ZIP archive starts after the first byte of the file, as Python's zipfile finds it ("concat"): 0 for
    any normal file. (Another ZIP reader may find its entries elsewhere when it is not 0.)"""
    end = zipfile._EndRecData(io.BytesIO(data))      # (private, but as old as zipfile; any failure: unreadable)
    offset = end[zipfile._ECD_LOCATION] - end[zipfile._ECD_SIZE] - end[zipfile._ECD_OFFSET]
    if end[zipfile._ECD_SIGNATURE] == zipfile.stringEndArchive64:
        offset -= zipfile.sizeEndCentDir64 + zipfile.sizeEndCentDir64Locator
    return offset


def _relationship_id(attributes: list[tuple[str, str]]) -> str | None:
    """The relationship id of a <sheet>, as calamine takes it: the last attribute named id with any prefix (r:id,
    x:id, id), as written."""
    found = None
    for key, value in attributes:
        if key == "id" or key.endswith(":id"):
            found = value
    return found


def _read_xml(xml: bytes, root: str, collect: str,
              also: str | None = None) -> tuple[list[list[tuple[str, str]]], list[list[tuple[str, str]]]]:
    """(the attributes as written of the elements named ``collect``, those of the elements named ``also``) of a small
    XML part, any prefix, in the order of the file. The part must be well-formed UTF-8 XML whose root element, and only
    that, is named ``root`` (calamine reads such elements up to the end of that element)."""
    if xml.startswith((b"\xfe\xff", b"\xff\xfe")) or b"\x00" in xml:
        raise _Unreadable("a part of it is not UTF-8")
    parser = expat.ParserCreate()
    found: list[list[tuple[str, str]]] = []
    extra: list[list[tuple[str, str]]] = []
    depth = 0

    def start(name: str, attributes: dict[str, str]) -> None:
        nonlocal depth
        local = name[name.find(":") + 1:]
        if (local == root) != (depth == 0):
            raise _Unreadable(f"a part of it is not the XML calamine reads (<{name}>)")
        depth += 1
        if depth > _MAX_DEPTH:
            raise _Unreadable("a part of it is nested too deeply")
        if local == collect:
            found.append(_raw_attributes(xml, parser.CurrentByteIndex, name))
        elif local == also:
            extra.append(_raw_attributes(xml, parser.CurrentByteIndex, name))

    def end(name: str) -> None:
        nonlocal depth
        depth -= 1

    def declaration(version: str, encoding: str | None, standalone: int) -> None:
        if encoding is not None and encoding.lower() not in ("utf-8", "utf8", "us-ascii", "ascii"):
            raise _Unreadable(f"a part of it is in the encoding {encoding}, not UTF-8")

    parser.StartElementHandler, parser.EndElementHandler = start, end
    parser.XmlDeclHandler = declaration
    parser.StartDoctypeDeclHandler = _no_doctype
    try:
        parser.Parse(xml, True)
    except expat.ExpatError as exc:
        raise _Unreadable(f"a part of it is no well-formed XML ({exc})") from None
    return found, extra


def _no_doctype(*_: Any) -> None:
    raise _Unreadable("a part of it has a DOCTYPE")             # (no entities of its own: Excel never writes one)


def _raw_attributes(xml: bytes, at: int, name: str) -> list[tuple[str, str]]:
    """The attributes of the start tag at ``at`` (its '<') as written, entities not replaced: calamine reads the ids and
    the targets of relationships so. The tag is well-formed: expat has read it."""
    tag = name.encode("utf-8")
    if xml[at:at + 1 + len(tag)] != b"<" + tag:
        raise _Unreadable("a part of it cannot be read here")
    found: list[tuple[str, str]] = []
    i = at + 1 + len(tag)
    while True:
        while xml[i] in _SPACE:
            i += 1
        if xml[i] in b"/>":
            return found
        j = i
        while xml[j] not in b"= \t\r\n":
            j += 1
        key = xml[i:j]
        i = j
        while xml[i] in _SPACE:
            i += 1
        i += 1                                           # the '='
        while xml[i] in _SPACE:
            i += 1
        close = xml.index(xml[i:i + 1], i + 1)           # the quote that ends the value
        found.append((key.decode("utf-8"), xml[i + 1:close].decode("utf-8")))
        i = close + 1


def _unescape(raw: str) -> str:
    """An attribute value with its entities replaced (&amp; &#233; ...), as calamine replaces them: nothing else is
    changed (expat would also make a tab or a line break a space)."""
    if "&" not in raw:
        return raw
    if raw.count("&") != len(_ENTITY.findall(raw)):
        raise _Unreadable("a name in it cannot be read")

    def one(match: re.Match[str]) -> str:
        if match[3]:
            return _NAMED[match[3]]
        return chr(int(match[1]) if match[1] else int(match[2], 16))

    try:
        return _ENTITY.sub(one, raw)
    except (ValueError, OverflowError):
        raise _Unreadable("a name in it cannot be read") from None


def _inflate(data: bytes, info: zipfile.ZipInfo, limit: int) -> Iterator[bytes]:
    """The bytes of a ZIP entry, in chunks, inflated here and checked against its headers: the size they give, and the
    CRC. _PartTooBig above ``limit``; _Unreadable for anything odd."""
    if info.flag_bits & 0x1:
        raise _Unreadable("a part of it is encrypted")
    if info.file_size > limit:
        raise _PartTooBig(info.file_size)
    try:
        (signature, _, _, flags, method, _, _, crc, compressed, size, name_length,
         extra_length) = _LOCAL_HEADER.unpack_from(data, info.header_offset)
    except struct.error:
        raise _Unreadable("its ZIP archive is damaged") from None
    if signature != _ZIP_START or method != info.compress_type or (
            not flags & 0x8 and 0xFFFFFFFF not in (compressed, size)
            and (crc, compressed, size) != (info.CRC, info.compress_size, info.file_size)):
        raise _Unreadable("the two headers of a part in its ZIP archive do not match")
    start = info.header_offset + _LOCAL_HEADER.size + name_length + extra_length
    body = memoryview(data)[start:start + info.compress_size]
    if len(body) != info.compress_size:
        raise _Unreadable("a part of it is cut short")
    total = check = 0
    if method == zipfile.ZIP_STORED:
        if info.compress_size != info.file_size:
            raise _Unreadable("a part of it is not the size its ZIP header gives")
        for i in range(0, len(body), _CHUNK):
            chunk = bytes(body[i:i + _CHUNK])
            total, check = total + len(chunk), zlib.crc32(chunk, check)
            yield chunk
    elif method == zipfile.ZIP_DEFLATED:
        inflater = zlib.decompressobj(-15)
        i = 0
        while not inflater.eof:
            if inflater.unconsumed_tail:
                piece = inflater.unconsumed_tail
            elif i < len(body):
                piece, i = body[i:i + _CHUNK], i + _CHUNK
            else:
                raise _Unreadable("a part of it is cut short")
            try:
                chunk = inflater.decompress(piece, _CHUNK)
            except zlib.error as exc:
                raise _Unreadable(f"a part of it is damaged ({exc})") from None
            if chunk:
                total += len(chunk)
                if total > info.file_size:
                    raise _Unreadable("a part of it is bigger than its ZIP header says")
                check = zlib.crc32(chunk, check)
                yield chunk
    else:
        raise _Unreadable(f"a part of it is compressed in a way that is not read here (method {method})")
    if total != info.file_size or check != info.CRC:
        raise _Unreadable("a part of it is damaged (its size or CRC does not match its ZIP header)")


def _sheet_parser() -> tuple[Any, _SheetReader]:
    """An expat parser that reads the XML of a sheet with a _SheetReader (UTF-8 only, no DOCTYPE)."""
    parser = expat.ParserCreate()
    reader = _SheetReader(parser)
    parser.buffer_text = True
    parser.StartElementHandler, parser.EndElementHandler = reader.start, reader.end
    parser.XmlDeclHandler = _utf8_only
    parser.StartDoctypeDeclHandler = _no_doctype
    return parser, reader


def _scan_part(data: bytes, info: zipfile.ZipInfo) -> SheetScan:
    """Read the XML of a sheet part with _SheetReader (it is read to its end, for the CRC check)."""
    parser, reader = _sheet_parser()
    reading, first = True, True
    for chunk in _inflate(data, info, _MAX_MEASURED):
        if first and chunk.startswith((b"\xfe\xff", b"\xff\xfe")):
            raise _Unreadable("its XML is not UTF-8")
        first = False
        if reading:
            reading = _feed(parser, chunk, False)
    if reading:
        _feed(parser, b"", True)
    return reader.result()


def _feed(parser: Any, chunk: bytes, last: bool) -> bool:
    """Parse the next chunk; False once </sheetData> is read (calamine reads no further)."""
    try:
        parser.Parse(chunk, last)
    except _SheetDataEnd:
        return False
    except expat.ExpatError as exc:
        raise _Unreadable(f"its XML is not well-formed ({exc})") from None
    return True


def _utf8_only(version: str, encoding: str | None, standalone: int) -> None:
    if encoding is not None and encoding.lower() not in ("utf-8", "utf8", "us-ascii", "ascii"):
        raise _Unreadable(f"its XML is in the encoding {encoding}, not UTF-8")


def _extent(xml: bytes) -> Extent:
    """How far the cells with a value reach in the XML of a sheet (see _SheetReader); for tests and checks."""
    if xml.startswith((b"\xfe\xff", b"\xff\xfe")):
        raise _Unreadable("its XML is not UTF-8")
    parser, reader = _sheet_parser()
    _feed(parser, xml, True)
    return reader.result().extent


class _SheetReader:
    """The XML of a sheet, read as calamine reads it, element by element (expat's handlers):

    - only what is inside the first <sheetData> (any prefix: <x:sheetData>) counts; calamine stops at its end;
    - a row (<row>, at any depth) with r="5" sets the row (r="A5" too: calamine reads the digits only), its end moves to
      the next row and the first column; a cell (<c>) with r="K19" is there (its column is the column from then on),
      a cell without r comes right after the cell before it (or in the first column of its row);
    - a cell has a value when it holds a <v> or an <is> (not inside its <f>: a formula alone is no value; nor is a
      cell without any element in it, <c r="B2" s="1"/>, only a format). calamine leaves out some of those too (an
      empty <v/> of a number): they are counted all the same, which can only make a sheet seem bigger;
    - what calamine refuses to read is refused here too (a <c> or <row> inside a cell, a reference such as r="5X");
      a row or column number beyond 32 bits, which calamine would wrap, is simply far.
    It also keeps the hidden rows (hidden="1") and the error cells (t="e") with the error their <v> shows. XML nested
    more than _MAX_DEPTH deep is refused (Excel's is some 10 deep)."""

    __slots__ = ("parser", "kinds", "columns", "phase", "row", "column", "depth", "formula", "valued", "at", "ref",
                 "far_row", "far_column", "rows_seen", "hidden", "error_ref", "error_text", "errors", "level")

    def __init__(self, parser: Any):
        self.parser = parser
        self.kinds: dict[str, int] = {}          # element name -> its kind (_CELL ...), for the names met so far
        self.columns: dict[str, int] = {}        # column letters -> the column (from 0), for the letters met so far
        self.phase = 0                           # 0: before <sheetData>, 1: in it, 2: after it
        self.row = self.column = 0               # calamine's row and column (from 0) for the next cell without r
        self.depth = 0                           # > 0: in a cell (its own element is 1)
        self.formula = 0                         # the depth of the <f> the reader is in (its content is no value)
        self.valued = False
        self.at = (0, 0)                         # (row, column) of the cell
        self.ref: str | None = None              # its r
        self.far_row: tuple[int, int, str | None] = (-1, -1, None)        # the cell with a value farthest down
        self.far_column: tuple[int, int, str | None] = (-1, -1, None)     # ... farthest right
        self.rows_seen = False
        self.hidden: set[int] | None = set()
        self.error_ref: str | None = None
        self.error_text: list[str] | None = None
        self.errors: dict[str, str] = {}
        self.level = 0                           # how deep the element is (the root is 1)

    def kind(self, name: str) -> int:
        """The kind of an element by its local name (any prefix: <x:c> is a cell)."""
        kind = _KINDS.get(name[name.find(":") + 1:], _OTHER)
        if len(self.kinds) < 64:
            self.kinds[name] = kind
        return kind

    def start(self, name: str, attributes: dict[str, str]) -> None:
        self.level += 1
        if self.level > _MAX_DEPTH:
            raise _Unreadable("its XML is nested too deeply")
        kind = self.kinds.get(name)
        if kind is None:
            kind = self.kind(name)
        if self.depth:                                   # in a cell
            self.depth += 1
            if kind in _STRUCTURE:
                raise _Unreadable(f"a <{name}> is inside a cell")
            if not self.formula:
                if kind == _FORMULA:
                    self.formula = self.depth
                else:                                    # <v>, <is> (anything else is an error for calamine)
                    self.valued = True
                    if kind == _VALUE and self.depth == 2 and self.error_ref is not None:
                        self.error_text = []
                        self.parser.CharacterDataHandler = self.error_text.append
            return
        if self.phase != 1:
            if self.phase == 0 and kind == _DATA:
                self.phase = 1
            return
        if kind == _CELL:
            r = attributes.get("r")
            if r is None:
                self.at, self.ref = (self.row, self.column), None
            else:
                match = _REFERENCE.fullmatch(r)
                if match is None:
                    raise _Unreadable(f'a cell reference r="{r[:20]}" cannot be read')
                letters, digits = match.groups()
                column = self.columns.get(letters)
                if column is None:
                    if not letters:
                        raise _Unreadable(f'a cell reference r="{r[:20]}" has no column')
                    column = _column_number(letters) - 1
                    if len(self.columns) < 4096:
                        self.columns[letters] = column
                row = int(digits) if 0 < len(digits) < 10 else _row_number(digits)
                if not row:
                    raise _Unreadable(f'a cell reference r="{r[:20]}" has no row')
                self.at, self.ref, self.column = (row - 1, column), r, column
            self.depth, self.formula, self.valued = 1, 0, False
            self.error_ref = r.upper() if r is not None and attributes.get("t") == "e" else None
        elif kind == _ROW:
            r = attributes.get("r")
            if r is not None:
                self.row = _row_position(r)
            self.rows_seen = True
            if self.hidden is not None:
                if r is None or not r.isdigit():
                    self.hidden = None                   # (the hidden rows cannot be told)
                elif (attributes.get("hidden") or "").strip().lower() in ("1", "true"):
                    self.hidden.add(self.row + 1)

    def end(self, name: str) -> None:
        self.level -= 1
        depth = self.depth
        if depth:
            if depth == self.formula:
                self.formula = 0
            elif depth == 2 and self.error_text is not None:             # the end of the <v> of an error cell
                self.parser.CharacterDataHandler = None
                self.errors[self.error_ref] = "".join(self.error_text).strip() or "#ERROR"
                self.error_text = None
            self.depth = depth - 1
            if depth == 1:                               # the end of the cell
                row, column = self.at
                self.column = column + 1
                if self.valued:
                    if row > self.far_row[0]:
                        self.far_row = (row, column, self.ref)
                    if column > self.far_column[1]:
                        self.far_column = (row, column, self.ref)
                if self.error_ref is not None:
                    self.errors.setdefault(self.error_ref, "#ERROR")
                    self.error_ref = None
            return
        if self.phase == 1:
            kind = self.kinds.get(name)
            if kind is None:
                kind = self.kind(name)
            if kind == _ROW:
                self.row += 1
                self.column = 0
            elif kind == _DATA:
                self.phase = 2
                raise _SheetDataEnd

    def result(self) -> SheetScan:
        extent = Extent(self.far_row[0] + 1, self.far_column[1] + 1)
        if extent.cells > MAX_CELLS:
            extent = Extent(extent.rows, extent.columns, _where(self.far_row), _where(self.far_column))
        return SheetScan(extent, self.hidden if self.rows_seen else None, self.errors)


_OTHER, _CELL, _ROW, _DATA, _FORMULA, _VALUE = range(6)
_KINDS = {"c": _CELL, "row": _ROW, "sheetData": _DATA, "f": _FORMULA, "v": _VALUE}
_STRUCTURE = frozenset({_CELL, _ROW, _DATA})


def _where(cell: tuple[int, int, str | None]) -> str:
    row, column, ref = cell
    return ref.upper() if ref else f"{column_letter(column)}{row + 1}"


def _row_position(r: str) -> int:
    """calamine's row (from 0) of a row's r: its digits ('5' -> 4; 'A5' too: calamine leaves the letters out). A row
    number calamine refuses is refused here too; one beyond 32 bits (calamine would wrap it) is simply far."""
    match = _REFERENCE.fullmatch(r)
    number = _row_number(match[2]) if match is not None else 0
    if not number:
        raise _Unreadable(f'a row number r="{r[:20]}" cannot be read')
    return number - 1


def _row_number(digits: str) -> int:
    """'19' -> 19 (leading zeros do not count); 0 when there is none; very long digits are simply far."""
    digits = digits.lstrip("0")
    if not digits:
        return 0
    return min(int(digits), _FAR) if len(digits) <= 10 else _FAR


def _column_number(letters: str) -> int:
    """'A' -> 1, 'XFD' -> 16384 (any case); very long letters are simply far."""
    if len(letters) > 7:
        return _FAR
    number = 0
    for letter in letters.upper():
        number = number * 26 + ord(letter) - 64
    return min(number, _FAR)


def _farthest(extents: list[Extent]) -> Extent:
    """The farthest of the reaches of the parts calamine may read for one sheet."""
    sizes = [e.part_size for e in extents if e.part_size is not None]
    if sizes:
        return Extent(0, 0, part_size=max(sizes))
    rows, columns = max(e.rows for e in extents), max(e.columns for e in extents)
    by_row, by_column = max(extents, key=lambda e: e.rows), max(extents, key=lambda e: e.columns)
    return Extent(rows, columns, by_row.row_cell, by_column.column_cell)


# --- cells ----------------------------------------------------------------------------------------

def header_key(value: Any) -> str:
    """Header text for matching: lower case, letters and digits only ('Ex-Factory Date' -> 'exfactorydate')."""
    return _NOT_KEY.sub("", str(value).lower()) if value is not None else ""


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
    """Cell value as trimmed text with single spaces; whole numbers without '.0' (355889.0 -> '355889')."""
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


class NumberTooBig(ValueError):
    """A number above MAX_NUMBER: no quantity (and no Total) is that big."""


def parse_number(value: Any) -> Decimal:
    """A number of 0 or more with its decimals, read to 6 decimals: Excel keeps 121.8 as 121.80000000000001, which is
    read as 121.8. Texts are read too ('1,152.5' and '1,22,764'): a comma only as a thousands separator, so '1,5' (1.5
    in many countries) is no number. Raises ValueError for anything else (a date, a negative number, a word), and
    NumberTooBig (a ValueError) for a number above MAX_NUMBER (the rounding counts on whole numbers of a sane size)."""
    if isinstance(value, bool) or is_date_value(value) or is_blank(value):
        raise ValueError(value)
    try:
        if isinstance(value, int):
            number = Decimal(value)
        elif isinstance(value, float):
            if not math.isfinite(value):
                raise ValueError(value)
            number = Decimal(repr(value))
        else:
            raw = str(value).strip()
            if "," in raw:
                if not _THOUSANDS.fullmatch(raw):
                    raise ValueError(value)
                raw = raw.replace(",", "")
            elif not _PLAIN_NUMBER.fullmatch(raw):
                raise ValueError(value)
            number = Decimal(raw)
        if number > MAX_NUMBER:
            raise NumberTooBig(value)
        with localcontext() as context:
            context.prec = 40
            number = number.quantize(SIX_DECIMALS, rounding=ROUND_HALF_UP)
            if number < 0:
                raise ValueError(value)
            return abs(number)                  # (-0 is 0)
    except ArithmeticError as exc:              # decimal.InvalidOperation
        raise ValueError(value) from exc


def looks_like_number(value: Any) -> bool:
    """True for a number cell, or a text that is written as a number (also a negative one): what a quantity looks like."""
    if isinstance(value, bool):
        return False
    if isinstance(value, (int, float)):
        return True
    if not isinstance(value, str):
        return False
    raw = value.strip()
    return bool(raw) and bool(_PLAIN_NUMBER.fullmatch(raw) or _THOUSANDS.fullmatch(raw))


def number_text(number: Decimal | int) -> str:
    """A number for a message: thousands commas, its decimals without trailing zeros (Decimal('1575.000000') ->
    '1,575'; Decimal('136.500000') -> '136.5')."""
    shown = f"{number:,f}" if isinstance(number, Decimal) else f"{number:,}"
    return shown.rstrip("0").rstrip(".") if "." in shown else shown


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
