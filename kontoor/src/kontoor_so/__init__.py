"""Kontoor sales orders, in two steps: the master file gives style, CRD and quantity (every size null), the PO files that
come 30 to 60 days later fill in the sizes.

Typical use from Python (e.g. an API)::

    from kontoor_so import extract_orders, to_json

    first = extract_orders(master, name="Carryover master file.xlsx", tab="Oct Buy")      # 36 styles, no sizes
    then = extract_orders(po_file, name="PODetail - 2507.xls", saved={"SO-1": first})     # 13 styles have sizes now
    json_text = to_json(then)
"""

from ._version import __version__
from .builder import extract_orders, file_kind, find_order, is_order_file
from .errors import InputFileError, KontoorError, TabError
from .excel import open_workbook
from .master import month_tabs
from .order import SalesOrder
from .report import format_summary, to_json, write_json
from .rules import DEFAULT_EXCEPTIONS, EXPECTED_EXCEPTIONS, clean_exceptions, clean_style, style_key

__all__ = [
    "__version__",
    "clean_exceptions",
    "clean_style",
    "DEFAULT_EXCEPTIONS",
    "EXPECTED_EXCEPTIONS",
    "extract_orders",
    "file_kind",
    "find_order",
    "format_summary",
    "InputFileError",
    "is_order_file",
    "KontoorError",
    "month_tabs",
    "open_workbook",
    "SalesOrder",
    "style_key",
    "TabError",
    "to_json",
    "write_json",
]
