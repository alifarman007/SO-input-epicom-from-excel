"""The size ratio: the percentage of each size per style (Quince sends it by mail, not in the file), and
the split of a colour's units by it into whole units per size.

The split is exact (fractions, no floating point) and keeps the colour's total: each size gets the
whole part of its share, and the units left over go one each to the sizes with the largest remainders
(largest remainder method; on a tie, the larger percentage first, then the size given first).
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from fractions import Fraction
from typing import Any, Mapping

from .errors import SizeRatioError

ALL_STYLES = "*"                  # the key of the ratio for every style that has none of its own
DEFAULT_SIZES = ("XS", "S", "M", "L", "XL", "XXL", "XXXL")   # the sizes of the buyer's mail
TOLERANCE = Fraction(1, 2)        # a style's percentages must add up to 100 ± 0.5 (figures rounded in a mail)
MAX_STYLES = 10_000
MAX_SIZES = 50
MAX_SIZE_CHARS = 40
HUNDRED = Fraction(100)


@dataclass(frozen=True)
class Ratio:
    """One style's size ratio: the style as given ("*" = every style), the sizes in the order given and
    their percentages (exact)."""

    style: str
    sizes: tuple[str, ...]
    percents: tuple[Fraction, ...]

    @property
    def total(self) -> Fraction:
        return sum(self.percents, Fraction(0))

    def as_dict(self) -> dict[str, int | float]:
        """{size: percent} as JSON numbers (10.3, 0, 32.25)."""
        return {size: number(p) for size, p in zip(self.sizes, self.percents)}


def unique_keys(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    """``object_pairs_hook`` for json.loads: a key given twice in one object is refused (json.loads alone keeps the
    last one, so a size typed twice would silently lose a value). Raises SizeRatioError."""
    seen: set[str] = set()
    for key, _ in pairs:
        if key in seen:
            raise SizeRatioError(f'The size ratio has "{safe_text(key)}" twice in the same object; give each style '
                                 "and each size once.")
        seen.add(key)
    return dict(pairs)


def safe_text(value: str) -> str:
    """Text for a message, also when it holds characters that are not valid Unicode (a lone surrogate from a JSON
    escape such as \\ud800 is shown as that escape)."""
    return value.encode("utf-8", "backslashreplace").decode("utf-8")


def _valid_text(value: str) -> bool:
    try:
        value.encode("utf-8")
    except UnicodeEncodeError:
        return False
    return True


def number(value: Fraction) -> int | float:
    return int(value) if value.denominator == 1 else float(value)


def style_key(style: str) -> str:
    """A style code for matching: single spaces, case ignored."""
    return " ".join(str(style).split()).casefold()


def parse_ratios(value: Mapping[str, Any] | None) -> dict[str, Ratio]:
    """Check the size ratio given by the caller: {style or "*": {size: percent}} -> {style key: Ratio}.

    A percentage is a number, or a text such as "10.3" or "10.3%", from 0 to 100; a style's percentages
    must add up to 100 (± 0.5, for figures rounded in a mail). "*" is the ratio of every style that has
    none of its own. Raises SizeRatioError.
    """
    if value is None:
        return {}
    if not isinstance(value, Mapping):
        raise SizeRatioError('The size ratio must be an object: {"<style>" or "*": {"<size>": <percent>, ...}}.')
    if len(value) > MAX_STYLES:
        raise SizeRatioError(f"The size ratio names {len(value):,} styles; at most {MAX_STYLES:,} are allowed.")
    ratios: dict[str, Ratio] = {}
    for style, sizes in value.items():
        if not isinstance(style, str) or not style.strip():
            raise SizeRatioError('A style in the size ratio is empty: name the style, or use "*" for every style.')
        if not _valid_text(style):
            raise SizeRatioError(f"The style {safe_text(style)} in the size ratio is not valid text.")
        shown = " ".join(style.split())
        key = ALL_STYLES if shown == ALL_STYLES else style_key(shown)
        if key in ratios:
            raise SizeRatioError(f"Style {shown} is in the size ratio twice.")
        ratios[key] = _parse_style(shown, sizes)
    return ratios


def _parse_style(style: str, sizes: Any) -> Ratio:
    what = "every style (*)" if style == ALL_STYLES else f"style {style}"
    if not isinstance(sizes, Mapping) or not sizes:
        raise SizeRatioError(f'The size ratio of {what} must be an object of sizes and percentages, e.g. '
                             '{"S": 40, "M": 60}.')
    if len(sizes) > MAX_SIZES:
        raise SizeRatioError(f"The size ratio of {what} has {len(sizes)} sizes; at most {MAX_SIZES} are allowed.")
    names: list[str] = []
    percents: list[Fraction] = []
    seen: set[str] = set()
    for size, raw in sizes.items():
        name = " ".join(size.split()) if isinstance(size, str) else ""
        if not name:
            raise SizeRatioError(f"The size ratio of {what} has a size without a name.")
        if not _valid_text(name):
            raise SizeRatioError(f"The size ratio of {what} has the size {safe_text(name)}, which is not valid text.")
        if len(name) > MAX_SIZE_CHARS:
            raise SizeRatioError(f"The size ratio of {what} has a size name longer than {MAX_SIZE_CHARS} characters.")
        if name.casefold() in seen:
            raise SizeRatioError(f"The size ratio of {what} has size {name} twice.")
        seen.add(name.casefold())
        percent = parse_percent(raw)
        if percent is None:
            raise SizeRatioError(f"The size ratio of {what}: {name} is {raw!r}, not a percentage from 0 to 100.")
        names.append(name)
        percents.append(percent)
    ratio = Ratio(style, tuple(names), tuple(percents))
    total = ratio.total
    if total == 0:
        raise SizeRatioError(f"The size ratio of {what} is 0% for every size.")
    if abs(total - HUNDRED) > TOLERANCE:
        raise SizeRatioError(f"The size ratio of {what} adds up to {_shown(total)}%, not 100%.")
    return ratio


def parse_percent(value: Any) -> Fraction | None:
    """A percentage from 0 to 100, exactly as written (10.3 -> 103/10); "10.3%" and "10,3" too. None if not."""
    if isinstance(value, bool):
        return None
    try:
        if isinstance(value, int):
            percent = Fraction(value)
        elif isinstance(value, float):
            if not math.isfinite(value):
                return None
            percent = Fraction(repr(value))          # the shortest text of the float: 10.3, not 10.300000000000001
        elif isinstance(value, str):
            raw = value.strip().removesuffix("%").strip()
            if raw.count(",") == 1 and "." not in raw:
                raw = raw.replace(",", ".")              # 10,3 (a decimal comma)
            if not raw or not raw.replace(".", "", 1).isdigit():
                return None
            percent = Fraction(Decimal(raw))
        else:
            return None
    except (InvalidOperation, ValueError, OverflowError, ZeroDivisionError):
        return None
    return percent if 0 <= percent <= HUNDRED else None


def _shown(value: Fraction) -> str:
    """A percentage for a message: 99.9, 105, 100.5004 (never rounded into the tolerance: 100.5004 is not 100.5)."""
    return f"{float(value):.6f}".rstrip("0").rstrip(".")


def split(total: int, ratio: Ratio) -> list[tuple[str, int]]:
    """``total`` units split by the ratio: [(size, whole units)], in the ratio's size order, adding up to
    ``total``. The percentages are taken relative to their own sum (99.9 or 100.2 count as 100)."""
    whole = ratio.total
    shares = [Fraction(total) * percent / whole for percent in ratio.percents]
    units = [math.floor(share) for share in shares]
    left = total - sum(units)
    rank = sorted(range(len(shares)), key=lambda i: (-(shares[i] - units[i]), -ratio.percents[i], i))
    for i in rank[:left]:
        units[i] += 1
    return list(zip(ratio.sizes, units))
