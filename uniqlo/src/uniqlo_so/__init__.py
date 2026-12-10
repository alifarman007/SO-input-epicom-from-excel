"""Quantity per order plan / style / colour / size / delivery date from two Uniqlo (GU) exports.

The Raw Material Order List Report (sheet ExcelOut(Color)) gives style, colour and delivery date per
Order Plan Number + colour; the Finished Goods Order List (sheet ExcelOut(PO)) gives the sizes and
their quantities. The files are joined on Order Plan Number; cancelled rows are skipped.

Typical use from Python (e.g. an API)::

    from uniqlo_so import extract_orders, to_json

    report = extract_orders(rm_bytes, fg_bytes, raw_material_name="rm.xlsx",
                            finished_goods_name="fg.xls")          # or two file paths
    json_text = to_json(report)
"""

from ._version import __version__
from .builder import build_report, extract_orders
from .errors import InputFileError, UniqloError
from .excel import open_workbook
from .report import format_summary, to_json, write_json

__all__ = [
    "__version__",
    "build_report",
    "extract_orders",
    "format_summary",
    "InputFileError",
    "open_workbook",
    "to_json",
    "UniqloError",
    "write_json",
]
