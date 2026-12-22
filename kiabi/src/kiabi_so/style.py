"""The style number of a Kiabi order file.

The sheet does not have it: a file is the order of one style, and the user says which one. Some file
names have it ("FKS27SDBROD@EA1601.xlsx": the style number, then @ and the supplier), some do not.
"""

from __future__ import annotations

import re
import unicodedata

from .errors import StyleError, StyleMissingError

MAX_STYLE = 40                                   # characters
# a word that looks like a Kiabi style number, such as FKS27SDBROD or FSW26PBAGGY: 2 letters, the season (S or W and the
# year), then the name. Strict on purpose: a wrong guess is worse than none, as the user then types it
_STYLE_WORD = re.compile(r"[A-Z]{2}[SW]\d{2}[A-Z0-9]{3,}")
_CODE = re.compile(r"(?=[A-Z0-9]*[A-Z])(?=[A-Z0-9]*\d)[A-Z0-9]{5,}")       # one word of letters and digits: ABC123
_EXTENSION = re.compile(r"\.(?:xlsx|xlsm|xlsb|xls|ods|csv)$", re.IGNORECASE)


def clean_style(value: object) -> str | None:
    """The style number as it is used: in capitals, with single spaces, without what comes after an @
    ("fks27sdbrod@EA1601" -> "FKS27SDBROD"). None when there is none (empty, or nothing before the @). Raises
    StyleError when it cannot be a style number."""
    if value is None:
        return None
    # line breaks and other control characters are spaces; characters that are not seen (zero width) are dropped
    typed = "".join(" " if unicodedata.category(ch) in ("Cc", "Zl", "Zp") else ch for ch in str(value)
                    if unicodedata.category(ch) != "Cf")
    style = " ".join(typed.partition("@")[0].split()).upper()
    if not style:
        return None
    if len(style) > MAX_STYLE:
        raise StyleError(f"The style number '{style[:MAX_STYLE]}…' is too long ({len(style)} characters; at most "
                         f"{MAX_STYLE}).")
    if not any(ch.isalnum() for ch in style):
        raise StyleError(f"'{style}' is not a style number.")
    return style


def style_from_name(name: object) -> str | None:
    """The style number in a file name, or None.

    What comes after an @ is left out ("FKS27SDBROD@EA1601.xlsx"). It is the only word that looks like a Kiabi style
    number ("Kiabi_FSW26PBAGGY (1).xlsx"); when there is none, the part before an @, when that is one word of letters and
    digits ("ABC123@EA1601.xlsx"). Anything else, also two styles, is None: the user types it.
    """
    stem = _EXTENSION.sub("", re.split(r"[\\/]", str(name or ""))[-1]).upper()
    before, at, _ = stem.partition("@")
    words = {word for word in re.split(r"[^A-Z0-9]+", before) if _STYLE_WORD.fullmatch(word)}
    if len(words) == 1:
        return words.pop()
    code = before.strip()
    return code if at and not words and len(code) <= MAX_STYLE and _CODE.fullmatch(code) else None


def choose_style(style: object, file_name: object) -> tuple[str, str | None]:
    """(the style number of the file, the one its name has or None). The one given (``style``) counts; without it
    the one in the file name. Raises StyleMissingError when there is neither, StyleError for one that cannot be."""
    in_name = style_from_name(file_name)
    chosen = clean_style(style) or in_name
    if chosen is None:
        raise StyleMissingError(f"Kiabi files do not have the style number in them, and the file name '{file_name}' "
                                "does not have it either.")
    return chosen, in_name
