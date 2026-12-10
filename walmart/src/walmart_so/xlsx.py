"""A small read-only .xlsx reader (standard library only): the cell values of every worksheet.

Dates are not converted (an Excel date comes back as its serial number); the caller does that.
"""

from __future__ import annotations

import re
from io import BytesIO
from typing import Any, Iterator
from xml.etree import ElementTree as ET
from zipfile import BadZipFile, ZipFile

from .errors import InputFileError

_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
_REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
_PKG_REL = "{http://schemas.openxmlformats.org/package/2006/relationships}Relationship"
_REF = re.compile(r"([A-Z]+)(\d+)")


def column_number(letters: str) -> int:
    number = 0
    for char in letters:
        number = number * 26 + ord(char) - 64
    return number


def column_letters(number: int) -> str:
    letters = ""
    while number:
        number, rest = divmod(number - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


class Sheet:
    """One worksheet: the non-empty cell values by (row, column), both counted from 1."""

    def __init__(self, title: str, cells: dict[tuple[int, int], Any]):
        self.title = title
        self._cells = cells
        self.max_row = max((row for row, _ in cells), default=0)
        self.max_column = max((col for _, col in cells), default=0)

    def cell(self, row: int, column: int) -> Any:
        return self._cells.get((row, column))

    def iter_rows(self, min_row: int = 1, max_row: int | None = None) -> Iterator[tuple[Any, ...]]:
        """Rows as tuples of the same length; index 0 is column A."""
        last = self.max_row if max_row is None else min(max_row, self.max_row)
        for row in range(min_row, last + 1):
            yield tuple(self._cells.get((row, col)) for col in range(1, self.max_column + 1))


class Workbook:
    """The worksheets of an .xlsx / .xlsm file given as bytes."""

    def __init__(self, content: bytes):
        self.sheets: dict[str, Sheet] = {}
        try:
            with ZipFile(BytesIO(content)) as archive:
                self._read(archive)
        except InputFileError:
            raise
        except (BadZipFile, KeyError, IndexError, ValueError, ET.ParseError) as exc:
            raise InputFileError(f"it is not an .xlsx workbook ({type(exc).__name__}: {exc})") from exc

    @property
    def sheetnames(self) -> list[str]:
        return list(self.sheets)

    def __getitem__(self, title: str) -> Sheet:
        return self.sheets[title]

    def _read(self, archive: ZipFile) -> None:
        names = set(archive.namelist())
        shared: list[str] = []
        if "xl/sharedStrings.xml" in names:
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            shared = [_string(item) for item in root.findall(f"{_NS}si")]
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        relations = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {rel.attrib["Id"]: rel.attrib["Target"] for rel in relations.findall(_PKG_REL)}
        sheets = workbook.find(f"{_NS}sheets")
        if sheets is None:
            raise InputFileError("the workbook has no worksheets")
        for node in sheets:
            target = targets.get(node.attrib.get(_REL_ID, ""), "")
            if target.startswith("/"):
                target = target.lstrip("/")
            elif not target.startswith("xl/"):
                target = "xl/" + target
            if target not in names:
                continue
            title = node.attrib["name"]
            self.sheets[title] = Sheet(title, _cells(ET.fromstring(archive.read(target)), shared))


def _string(node: ET.Element) -> str:
    """Text of a shared / inline string: plain or rich text runs (phonetic hints are left out)."""
    parts = []
    for child in node:
        if child.tag == f"{_NS}t":
            parts.append(child.text or "")
        elif child.tag == f"{_NS}r":
            run = child.find(f"{_NS}t")
            if run is not None:
                parts.append(run.text or "")
    return "".join(parts)


def _cells(root: ET.Element, shared: list[str]) -> dict[tuple[int, int], Any]:
    cells: dict[tuple[int, int], Any] = {}
    data = root.find(f"{_NS}sheetData")
    if data is None:
        return cells
    row_number = 0
    for row in data.findall(f"{_NS}row"):
        row_number = int(row.attrib.get("r", row_number + 1))
        col = 0
        for cell in row.findall(f"{_NS}c"):
            ref = _REF.fullmatch(cell.attrib.get("r", ""))
            col = column_number(ref.group(1)) if ref else col + 1
            value = _value(cell, shared)
            if value is not None and value != "":
                cells[(int(ref.group(2)) if ref else row_number, col)] = value
    return cells


def _value(cell: ET.Element, shared: list[str]) -> Any:
    kind = cell.attrib.get("t")
    if kind == "inlineStr":
        node = cell.find(f"{_NS}is")
        return _string(node) if node is not None else None
    node = cell.find(f"{_NS}v")
    if node is None or node.text is None:
        return None
    raw = node.text
    if kind == "s":
        return shared[int(raw)]
    if kind == "b":
        return raw.strip() == "1"
    if kind in ("str", "e", "d"):
        return raw
    try:
        number = float(raw)
    except ValueError:
        return raw
    return int(number) if number.is_integer() else number
