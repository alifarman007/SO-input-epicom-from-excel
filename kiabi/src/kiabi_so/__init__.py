"""Quantity per shipment / style / colour / size / delivery date from a Kiabi order file (one style per file).

The style number is not in the sheet: the caller gives it, or the file name has it ("FKS27SDBROD@EA1601.xlsx").

Typical use from Python (e.g. an API)::

    from kiabi_so import extract_orders, to_json

    report = extract_orders(data, name="order.xlsx", style="FKS27SDBROD")
    json_text = to_json(report)
"""

from ._version import __version__
from .builder import extract_orders, is_order_file
from .errors import InputFileError, KiabiError, StyleError, StyleMissingError
from .excel import open_workbook
from .report import format_summary, to_json, write_json
from .style import choose_style, clean_style, style_from_name

__all__ = [
    "__version__",
    "choose_style",
    "clean_style",
    "extract_orders",
    "format_summary",
    "InputFileError",
    "is_order_file",
    "KiabiError",
    "open_workbook",
    "StyleError",
    "StyleMissingError",
    "style_from_name",
    "to_json",
    "write_json",
]
