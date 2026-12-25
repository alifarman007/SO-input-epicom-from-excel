"""Quantity per PO / style / colour / size / delivery date from an Academy Order Commit file.

The file is Academy's PO export (sheet "Complex Pack Item Details"). An order line is the sum of every row of one
PO + style + colour + size + delivery date: the units ordered on their own and the units that come in packs.

Typical use from Python (e.g. an API)::

    from academy_so import extract_orders, to_json

    report = extract_orders(data, name="Academy.xlsx")
    json_text = to_json(report)
"""

from ._version import __version__
from .builder import build_report, extract_orders
from .errors import AcademyError, InputFileError
from .excel import open_workbook
from .report import format_summary, to_json, write_json

__all__ = [
    "__version__",
    "AcademyError",
    "build_report",
    "extract_orders",
    "format_summary",
    "InputFileError",
    "open_workbook",
    "to_json",
    "write_json",
]
