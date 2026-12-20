"""Quantity per PO / style / UPC / colour / size / delivery date from a Dockers order file.

Dockers styles are ordered by several accounts (Liverpool; IAC, RETRO, ORBICO, KARMA, BR and MODALUX are
coming), each with its own file layout. Only Liverpool (sheet "EPIC" of the Order Commit file) can be read now.

Typical use from Python (e.g. an API)::

    from dockers_so import extract_orders, to_json

    report = extract_orders(data, name="Liverpool.xlsx", account="liverpool")
    json_text = to_json(report)
"""

from ._version import __version__
from .accounts import ACCOUNTS, COMING_ACCOUNTS, DEFAULT_ACCOUNT, parse_account
from .builder import build_report, extract_orders
from .errors import AccountError, DockersError, InputFileError
from .excel import open_workbook
from .report import format_summary, to_json, write_json

__all__ = [
    "__version__",
    "AccountError",
    "ACCOUNTS",
    "build_report",
    "COMING_ACCOUNTS",
    "DEFAULT_ACCOUNT",
    "DockersError",
    "extract_orders",
    "format_summary",
    "InputFileError",
    "open_workbook",
    "parse_account",
    "to_json",
    "write_json",
]
