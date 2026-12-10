"""Order lines from an Amazon Order Commit Excel file.

Each row's C-ASIN is looked up in the ASIN master data (style = Model number, colour = Color
Name, size = Size); quantity = Requested Quantity and delivery date = Ex-Factory Date come from
the commit file. Rows with the same style / colour / size / delivery date are added together.

Typical use from Python (e.g. an API)::

    from so_builder import load_master, build_sales_orders, to_json

    master = load_master()                  # data/masters; load once, reuse
    report = build_sales_orders(uploaded_bytes, master=master, name="upload.xlsx")   # or a file path
    json_text = to_json(report)
"""

from ._version import __version__
from .builder import build_report, build_sales_orders, size_key
from .errors import InputFileError, MasterDataError, SOBuilderError
from .master import Item, Master, load_master
from .report import format_summary, to_json, write_json

__all__ = [
    "__version__",
    "build_report",
    "build_sales_orders",
    "format_summary",
    "InputFileError",
    "Item",
    "load_master",
    "Master",
    "MasterDataError",
    "size_key",
    "SOBuilderError",
    "to_json",
    "write_json",
]
