"""Quantity per PO / style / colour / size from a Dunnes Stores Order Commit Excel file.

Each PO sheet ("87804- GRP", "87808 ONL", ...) lists packs: a ratio pack (several sizes in one
pack) or a solid pack (one size). Quantity of a size = No in Pack x No of Packs of its pack.
The style number comes from the SKU sheet. Totals and pack figures are checked (PASS / FAIL).

Typical use from Python (e.g. an API)::

    from dunnes_so import extract_orders, to_json

    report = extract_orders(uploaded_bytes, name="upload.xlsx")   # or a file path
    json_text = to_json(report)
"""

from ._version import __version__
from .builder import build_report, extract_orders
from .errors import DunnesError, InputFileError
from .excel import load_workbook
from .report import format_summary, to_json, write_json

__all__ = [
    "__version__",
    "build_report",
    "DunnesError",
    "extract_orders",
    "format_summary",
    "InputFileError",
    "load_workbook",
    "to_json",
    "write_json",
]
