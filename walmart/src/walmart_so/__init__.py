"""Order lines (source, style, colour, size, delivery date, quantity) from a Walmart AEX Excel file.

Initial Set (Pack Details - IS): whole packs per cluster (Store List) are given to the in-store
dates of the Store Summary plan; quantity of a size = Ratio x packs. REPL (Store / Online): every
line's Repl Quantity on its table's REPL Date. Totals are checked against the file (PASS / FAIL).

Typical use from Python (e.g. an API)::

    from walmart_so import extract_orders, to_json

    report = extract_orders(uploaded_bytes, name="upload.xlsx")   # or a file path
    json_text = to_json(report)
"""

from ._version import __version__
from .builder import build_report, extract_orders, size_key
from .errors import InputFileError, WalmartError
from .report import format_summary, to_json, write_json

__all__ = [
    "__version__",
    "build_report",
    "extract_orders",
    "format_summary",
    "InputFileError",
    "size_key",
    "to_json",
    "WalmartError",
    "write_json",
]
