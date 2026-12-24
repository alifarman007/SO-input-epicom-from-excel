"""Order lines from a Next Contract Confirmation Report: one line per delivery and size, with the PO (Contract No), the
type (Online, Retail), the delivery number, the style (Item Number and Item Description: "355889-PULL ON BROWN BG"),
the colour (from the Item Description), the size, its Item / Option code, the ex-factory date and the quantity.

Typical use from Python (e.g. an API)::

    from next_so import extract_orders, to_json

    report = extract_orders(data, name="D05273_NSL Bangladesh_NXTB1373244.xlsx")
    json_text = to_json(report)
"""

from ._version import __version__
from .builder import extract_orders, is_order_file
from .colour import colour_from_description
from . import isolated
from .errors import InputFileError, NextError, UnreadableFile
from .excel import open_workbook
from .report import format_summary, to_json, write_json

__all__ = [
    "__version__",
    "colour_from_description",
    "extract_orders",
    "format_summary",
    "InputFileError",
    "is_order_file",
    "isolated",
    "NextError",
    "open_workbook",
    "to_json",
    "UnreadableFile",
    "write_json",
]
