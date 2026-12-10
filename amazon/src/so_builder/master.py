"""The ASIN master data: C-ASIN -> style (Model number), colour (Color Name) and size."""

from __future__ import annotations

import os
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any, Iterable, Union

from .errors import InputFileError, MasterDataError
from .excel import cell, find_header, is_date_value, read_workbook, text

PROJECT_ROOT = Path(__file__).resolve().parents[2]
MASTER_EXTENSIONS = {".xlsx", ".xlsm", ".xlsb", ".xls", ".ods"}

# Header names of the master columns (case, spaces and punctuation ignored), most preferred first.
MASTER_FIELDS: dict[str, tuple[str, ...]] = {
    "c_asin": ("casin", "childasin", "asin"),
    "style": ("modelnumber", "model", "style"),
    "colour": ("colorname", "colourname", "color", "colour"),
    "size": ("size", "sizename"),
}
_REQUIRED = ("c_asin", "style", "colour", "size")
_TITLES = {"c_asin": "C-ASIN", "style": "Model number", "colour": "Color Name", "size": "Size"}

MasterInput = Union[str, "os.PathLike[str]", Iterable[Union[str, "os.PathLike[str]"]], None]


@dataclass(frozen=True)
class Item:
    style: str
    colour: str
    size: str


@dataclass(frozen=True)
class Record:
    item: Item
    file: str
    sheet: str
    row: int

    def where(self) -> str:
        return f"'{self.file}' sheet '{self.sheet}' row {self.row}"


@dataclass
class Master:
    """Loaded master data. Load it once and pass it to every build (e.g. in an API)."""

    records: dict[str, Record] = field(default_factory=dict)        # C-ASIN -> record used
    others: dict[str, list[Record]] = field(default_factory=dict)   # C-ASIN -> other records that disagree
    incomplete: dict[str, str] = field(default_factory=dict)        # C-ASIN only on rows with an empty field
    files: list[dict[str, Any]] = field(default_factory=list)
    warnings: list[dict[str, Any]] = field(default_factory=list)

    def get(self, c_asin: str) -> Item | None:
        record = self.records.get(c_asin)
        return record.item if record else None

    def __len__(self) -> int:
        return len(self.records)

    def summary(self) -> dict[str, Any]:
        return {"c_asins": len(self.records), "files": self.files}


def default_masters_dir() -> Path:
    """data/masters in the current folder if it exists, else the project's data/masters."""
    here = Path.cwd() / "data" / "masters"
    return here if here.is_dir() else PROJECT_ROOT / "data" / "masters"


def master_files(paths: MasterInput = None) -> list[Path]:
    """Master files to read, newest first. A folder gives every Excel file directly in it."""
    if paths is None:
        paths = [default_masters_dir()]
    elif isinstance(paths, (str, os.PathLike)):
        paths = [paths]
    files: list[Path] = []
    for entry in paths:
        path = Path(entry)
        if path.is_dir():
            found = [p for p in path.iterdir() if p.is_file() and p.suffix.lower() in MASTER_EXTENSIONS
                     and not p.name.startswith(("~$", "."))]
            if not found:
                raise MasterDataError(f"No master data file (.xlsx) in {path}. Put the ASIN master file there.")
            files.extend(found)
        elif path.is_file():
            files.append(path)
        else:
            raise MasterDataError(f"Master data not found: {path}")
    unique = list(dict.fromkeys(p.resolve() for p in files))
    return sorted(unique, key=lambda p: (-p.stat().st_mtime, p.name.lower()))


def load_master(paths: MasterInput = None) -> Master:
    """Read the master file(s): a file, a folder (every Excel file in it) or a list of them.

    Default folder: data/masters. If a C-ASIN is in several files, the newest file (last
    modified) is used; within a file, the last row. Records that disagree are kept in ``others``.
    """
    master = Master()
    for path in master_files(paths):
        _read_file(path, master)
    if not master.records and not master.incomplete:
        details = " ".join(w["message"] for w in master.warnings)
        raise MasterDataError(f"No master data could be read. {details}".strip())
    return master


def _read_file(path: Path, master: Master) -> None:
    try:
        name, sheets = read_workbook(path)
    except InputFileError as exc:
        raise MasterDataError(f"Master file cannot be used: {exc}") from exc
    used: list[str] = []
    rows_read = 0
    closest = ""
    records: dict[str, Record] = {}           # last complete row of each C-ASIN in this file
    earlier: dict[str, list[Record]] = {}     # earlier complete rows of the C-ASIN
    incomplete: dict[str, str] = {}
    for sheet in sheets:
        if not sheet.visible:
            continue
        header_row, columns, best_row = find_header(sheet.rows, MASTER_FIELDS, _REQUIRED)
        if header_row is None:
            if len(columns) > 1 and not closest:
                missing = ", ".join(_TITLES[f] for f in _REQUIRED if f not in columns)
                closest = f" Sheet '{sheet.name}' row {best_row + 1} has no {missing} column."
            continue
        used.append(sheet.name)
        for r in range(header_row + 1, len(sheet.rows)):
            row = sheet.rows[r]
            c_asin = text(cell(row, columns["c_asin"])).upper()
            if not c_asin:
                continue
            rows_read += 1
            values: dict[str, str] = {}
            problems: list[str] = []
            for f in ("style", "colour", "size"):
                value = cell(row, columns[f])
                if is_date_value(value):
                    problems.append(f"{_TITLES[f]} is a date (Excel changed it; enter it as text)")
                    continue
                values[f] = text(value)
                if not values[f]:
                    problems.append(f"{_TITLES[f]} is empty")
            if problems:
                incomplete[c_asin] = f"'{name}' sheet '{sheet.name}' row {r + 1}: {', '.join(problems)}"
                continue
            record = Record(Item(values["style"], values["colour"], values["size"]), name, sheet.name, r + 1)
            previous = records.get(c_asin)
            records[c_asin] = record
            if previous is not None:
                earlier.setdefault(c_asin, []).append(previous)

    if not used:
        master.warnings.append({"code": "MASTER_FILE_NOT_USED", "c_asin": None, "rows": [], "quantity": None,
                                "message": f"'{name}' has no visible sheet with C-ASIN, Model number, Color Name and "
                                           f"Size columns, so it is not used.{closest}"})
        return

    for c_asin, record in records.items():
        used_record = master.records.setdefault(c_asin, record)   # a newer file keeps its record
        master.incomplete.pop(c_asin, None)
        for other in ([record] if used_record is not record else []) + earlier.get(c_asin, []):
            if other.item == used_record.item:
                continue
            known = master.others.setdefault(c_asin, [])
            if all(o.item != other.item for o in known):
                known.append(other)
    for c_asin, problem in incomplete.items():
        if c_asin not in master.records:
            master.incomplete.setdefault(c_asin, problem)
    master.files.append({
        "file": name,
        "sheets": used,
        "rows": rows_read,
        "c_asins": len(records),
        "modified": datetime.fromtimestamp(path.stat().st_mtime).isoformat(timespec="seconds"),
    })


__all__ = ["Item", "Master", "MasterInput", "Record", "default_masters_dir", "load_master", "master_files"]
