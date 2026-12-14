"""Quantity per style / colour / size / delivery date from a Quince forecast export and a size ratio.

The export (sheet "Detail") gives the units per style and colour (the last month column, e.g.
"May 27 (Units)", Open POs + Req Receipts) and the Export Date (the delivery date), but no sizes:
Quince sends the size ratio (% per size) by mail. Each colour's units are split by its style's ratio
into whole units per size, keeping the colour's total.

Typical use from Python (e.g. an API)::

    from quince_so import extract_orders, to_json

    report = extract_orders(data, name="F1 Forecast.xlsx",
                            size_ratios={"*": {"XS": 10.3, "S": 29.5, "M": 32.2, "L": 19.5, "XL": 8.5}})
    json_text = to_json(report)
"""

from ._version import __version__
from .builder import build_report, extract_orders
from .errors import InputFileError, QuinceError, SizeRatioError
from .excel import open_workbook
from .ratio import ALL_STYLES, DEFAULT_SIZES, parse_ratios, split, unique_keys
from .report import format_summary, to_json, write_json

__all__ = [
    "__version__",
    "ALL_STYLES",
    "build_report",
    "DEFAULT_SIZES",
    "extract_orders",
    "format_summary",
    "InputFileError",
    "open_workbook",
    "parse_ratios",
    "QuinceError",
    "SizeRatioError",
    "split",
    "to_json",
    "unique_keys",
    "write_json",
]
