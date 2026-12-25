"""The rules both files share: the style number, the size, the styles whose colour is typed by hand, and the problems
that are reported."""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import Any, Iterable

from .excel import text

PASS, CHECK_FAILED = "PASS", "CHECK FAILED"
MAX_LISTED = 20                      # parts in a list shown in a message, then "and N more"
MAX_TEXT = 60                        # characters of a cell's text shown in a message, then "…"

# The styles whose colour is not the style number: the merchandiser types their fabric / colour pattern. There are 18 in
# all; 2 of Sport Flannel and the 3 of Core / Cold Ladies are not known yet. In the portal the list can be edited.
DEFAULT_EXCEPTIONS = ("201WAAL", "203WAAL", "206WAAL", "75201AA", "75204PP", "75932PP", "75951PP", "76201AA", "76204PP",
                      "76932PP", "76951PP",                       # CVC
                      "75098AA", "75098AS")                       # Sport Flannel
EXPECTED_EXCEPTIONS = 18
# Master column "Program" of the exception styles known so far: a style of these programs that is not in the list is told
# (a warning), never added by itself. The fabric code is no sign: 71105BK has a CVC fabric but is Broadcloth.
EXCEPTION_PROGRAMS = ("CVC", "Sport Flannel")

GROUPS = ("REG", "TAL", "BIG")                                    # the size groups, in the order they are listed
_WORD_SIZE = re.compile(r"(?=.*[A-Z])[A-Z0-9][A-Z0-9 ./-]*")      # XXS, M, LT, 1X, 2XT: a size with a letter in it
_SLEEVE = re.compile(r"3[2-6]")
_NECK = re.compile(r"(1[3-9]|2[0-2])(?:\.?([05]))?")              # 145 or 14.5 -> 14.5; 15 or 150 -> 15
_LETTER_SIZE = re.compile(r"(?:(\d)X|(X*)([SML]))(T?)")
_DRESS_SIZE = re.compile(r"(\d+(?:\.\d)?)/(\d+)")


@dataclass
class Issue:
    """A problem in a file: an error or a warning of the report."""

    code: str
    message: str
    sheet: str | None = None
    row: int | None = None
    cell: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {"code": self.code, "sheet": self.sheet, "row": self.row, "cell": self.cell, "message": self.message}


# --- the style --------------------------------------------------------------------------------------

def clean_style(value: Any) -> tuple[str, str]:
    """(style, style as the master file writes it): a "10" in front is left out (10201WAAL -> 201WAAL, 10MS70119 ->
    MS70119); every other style is kept (112324431)."""
    master = text(value)
    return (master[2:] if master.startswith("10") and len(master) > 2 else master), master


def style_key(style: Any) -> str:
    """A style as it is compared: capitals, without spaces."""
    return "".join(text(style).split()).upper()


def clean_exceptions(styles: Iterable[Any]) -> list[str]:
    """The exception list as it is kept: each style once, without the "10" in front, in the order given."""
    found: dict[str, str] = {}
    for value in styles:
        style = clean_style(value)[0]
        if style:
            found.setdefault(style_key(style), style.upper())
    return list(found.values())


# --- the size ---------------------------------------------------------------------------------------

def read_size(size: Any, dimension: Any) -> tuple[str, str | None] | None:
    """(size, size group) of a row of the size table; None for a combination that is not known (to be checked by hand).

    - no dimension: the size is "Size" (XXS, M, LT, 1X);
    - Size is REG, TAL or BIG: that is the size group, the size is "Dimension" (S, M, XLT, 4X);
    - Size is 32 to 36 (sleeve) and Dimension a neck size (145 = 14.5): both are kept, "14.5/32"."""
    size, dimension = text(size).upper(), text(dimension).upper()
    if not dimension:
        return (size, None) if size not in GROUPS and _WORD_SIZE.fullmatch(size) else None
    if size in GROUPS:
        return (dimension, size) if dimension not in GROUPS and _WORD_SIZE.fullmatch(dimension) else None
    neck = _NECK.fullmatch(dimension)
    if neck and _SLEEVE.fullmatch(size):
        return f"{neck[1]}{'.5' if neck[2] == '5' else ''}/{size}", None
    return None


def size_rank(size: str | None, group: str | None = None) -> tuple:
    """The order sizes are listed in: REG, TAL, BIG; XXS, XS, S, M, L, XL, XXL (2X), 3X, ... and then the tall ones (LT,
    XLT, 2XT); dress shirts by neck, then sleeve. A size that is not known comes last (and keeps its place)."""
    place = GROUPS.index(group) if group in GROUPS else len(GROUPS)
    letter = _LETTER_SIZE.fullmatch(size or "")
    if letter:
        tall = 1 if letter[4] else 0
        if letter[1]:
            step = int(letter[1]) + 1.0                           # 1X = XL, 2X = XXL, 3X, 4X
        else:
            step = {"S": -1.0, "M": 0.0, "L": 1.0}[letter[3]] + (-1 if letter[3] == "S" else 1) * len(letter[2])
        return (place, 0, tall, step, 0.0)
    dress = _DRESS_SIZE.fullmatch(size or "")
    if dress:
        return (place, 1, 0, float(dress[1]), float(dress[2]))
    return (place, 2, 0, 0.0, 0.0)


# --- texts for the messages -------------------------------------------------------------------------

def shown(value: Any) -> str:
    """The text of a cell for a message: at most MAX_TEXT characters."""
    full = text(value)
    return full if len(full) <= MAX_TEXT else full[:MAX_TEXT] + "…"


def some(items: Iterable[Any]) -> str:
    """'A, B, C and 4 more': at most MAX_LISTED items."""
    every = [str(item) for item in items]
    return ", ".join(every[:MAX_LISTED]) + (f" and {len(every) - MAX_LISTED} more" if len(every) > MAX_LISTED else "")


def row_list(rows: Iterable[int]) -> str:
    """[5, 9, 10, 11] -> 'rows 5, 9, 10, 11'."""
    every = sorted(set(rows))
    return f"{'rows' if len(every) != 1 else 'row'} {some(every)}"


def count(number: int, word: str) -> str:
    """'1 style', '36 styles', '1,200 lines'."""
    return f"{number:,} {word}{'' if number == 1 else 's'}"
