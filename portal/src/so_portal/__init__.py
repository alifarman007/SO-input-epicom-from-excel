"""SO Portal: a light web page + HTTP API over the Amazon, Dunnes Stores, Walmart, Uniqlo, Quince,
Dockers, Kiabi, Next, Academy and Kontoor extractors.

Upload a customer order Excel file and get the order lines (style, colour, size, delivery date,
quantity) as JSON, ready to be put into the ERP. Run ``so-portal`` (or ``python -m so_portal``)
and open http://127.0.0.1:8000. In Python: ``from so_portal.app import create_app``.
"""

from ._version import __version__

__all__ = ["__version__"]
