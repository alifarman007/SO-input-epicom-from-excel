"""Read a Walmart AEX workbook into plain records.

- ``Pack Details - IS``: Initial Set packs (Pack Name, Pack Qty, Total Packs, Total Units) and
  their lines (Supplier Stock, Color, Size, Ratio).
- ``Pack Details - Store REPL`` / ``Pack Details - Online REPL``: one table per REPL Date.
- ``Store Summary``: the items, the Initial Set plan (In-Store date x cluster: Total Qty per item)
  and the Type / Units / In-Store date table at the bottom.
- ``Online Summary``: the online items (Total Units) and its Type / Units table.
- ``Store List``: how many packs of each Initial Set pack every store (cluster) receives.
- ``Item Info``: every Supplier Stock ID / Color / Clothing Size.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from typing import Any

from .errors import InputFileError
from .xlsx import Sheet, Workbook, column_letters

STORE_SUMMARY = "Store Summary"
ONLINE_SUMMARY = "Online Summary"
PACK_IS_SHEET = "Pack Details - IS"
PACK_REPL_SHEET = "Pack Details - Store REPL"
PACK_ONLINE_REPL_SHEETS = ("Pack Details - Online REPL", "Pack Details - Online")
STORE_LIST = "Store List"
ITEM_INFO = "Item Info"


@dataclass
class Issue:
    """One entry of ``errors`` or ``warnings``; ``quantity`` = units concerned, when known."""

    code: str
    message: str
    sheet: str | None = None
    quantity: int | None = None

    def to_dict(self) -> dict[str, Any]:
        return {"code": self.code, "sheet": self.sheet, "quantity": self.quantity, "message": self.message}


# --- cell values -----------------------------------------------------------------------------

def text(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def norm(value: Any) -> str:
    """Text for comparing labels: lower case, single spaces, en / em dashes as '-'."""
    return " ".join(text(value).replace("–", "-").replace("—", "-").lower().split())


def to_float(value: Any) -> float | None:
    if value is None or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        number = float(value)
    else:
        try:
            number = float(str(value).strip().replace(",", ""))
        except ValueError:
            return None
    return number if math.isfinite(number) else None


def to_int(value: Any) -> int | None:
    number = to_float(value)
    return int(round(number)) if number is not None else None


_DATE_SPELLINGS = ("%d %b %Y", "%d-%b-%Y", "%d/%b/%Y", "%m/%d/%Y", "%Y-%m-%d", "%d %B %Y")
_SERIAL_MIN, _SERIAL_MAX = 25569, 73050   # Excel date serial numbers 1970-01-01 .. 2099-12-31


def iso_date(value: Any) -> str | None:
    """'15 Mar 2027', '03/29/2027' (month first, as Walmart writes it), '2027-03-29' or an Excel
    date -> '2027-03-29'; None when it is not a date."""
    if isinstance(value, datetime):
        return value.date().isoformat()
    if isinstance(value, date):
        return value.isoformat()
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        if _SERIAL_MIN <= value <= _SERIAL_MAX:
            return (date(1899, 12, 30) + timedelta(days=int(value))).isoformat()
        return None
    raw = text(value)
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}[T ][\d:.]+", raw):
        raw = raw[:10]
    for spelling in _DATE_SPELLINGS:
        try:
            return datetime.strptime(raw, spelling).date().isoformat()
        except ValueError:
            continue
    return None


def _cell(row: tuple[Any, ...], col: int | None) -> Any:
    return row[col] if col is not None and col < len(row) else None


def _label_col(row: tuple[Any, ...], label: str) -> int | None:
    wanted = norm(label).rstrip(":")
    for col, value in enumerate(row):
        if norm(value).rstrip(":") == wanted:
            return col
    return None


def _labeled(row: tuple[Any, ...], label: str) -> Any:
    """The value right of a label cell ('Pack Qty' | 8 -> 8)."""
    col = _label_col(row, label)
    return _cell(row, col + 1) if col is not None else None


def _columns(row: tuple[Any, ...], wanted: dict[str, tuple[str, ...]]) -> dict[str, int]:
    """Column of each field by header text. The FIRST cell with a header wins: some sheets repeat
    a header further right (helper columns, a second 'Total Units' block)."""
    cells: dict[str, int] = {}
    for col, value in enumerate(row):
        if text(value):
            cells.setdefault(norm(value), col)
    found: dict[str, int] = {}
    for name, aliases in wanted.items():
        for alias in aliases:
            if norm(alias) in cells:
                found[name] = cells[norm(alias)]
                break
    return found


# --- records ---------------------------------------------------------------------------------

@dataclass
class SummaryItem:
    style: str
    colour: str
    description: str
    total_units: int | None


@dataclass
class IsLine:
    style: str                 # Supplier Stock
    description: str | None
    colour: str | None
    size: str | None
    ratio: int | None
    row: int


@dataclass
class IsTable:
    index: int
    row: int                   # Excel row of 'Sup. Name'
    pack_name: str | None
    pack_qty: int | None
    total_packs: int | None
    total_units: int | None
    lines: list[IsLine] = field(default_factory=list)


@dataclass
class ReplLine:
    style: str
    description: str | None
    colour: str | None
    size: str | None
    vendor_pack: int | None
    repl_qty: int | None
    vendor_packs: int | None
    row: int


@dataclass
class ReplTable:
    source: str                # STORE_REPL | ONLINE_REPL
    sheet: str
    index: int
    row: int                   # Excel row of 'REPL Date'
    repl_date: str | None
    raw_date: Any
    lines: list[ReplLine] = field(default_factory=list)
    stated_qty: int | None = None
    stated_packs: int | None = None
    total_row: int | None = None

    @property
    def quantity(self) -> int:
        return sum(line.repl_qty or 0 for line in self.lines)

    @property
    def vendor_packs(self) -> int:
        return sum(line.vendor_packs or 0 for line in self.lines)


@dataclass
class ClusterPlan:
    """Store Summary: Total Qty of one item for one cluster on one in-store date."""
    in_store: str
    style: str
    description: str
    colour: str
    cluster: str
    is_qty: float
    total_qty: int
    column: str


@dataclass
class StoreAllocation:
    store: str
    cluster: str
    packs: dict[str, int]      # pack name -> number of packs


@dataclass
class TypeRow:
    type: str                  # IS | REP
    units: int
    in_store: str | None
    row: int


@dataclass
class TypeTable:
    sheet: str
    dated: bool                # has an In-Store date column
    rows: list[TypeRow]


@dataclass
class InfoItem:
    style: str
    colour: str
    size: str


@dataclass
class Extraction:
    sheets: list[str]
    season: str | None = None
    department: str | None = None
    fineline: str | None = None
    fineline_description: str | None = None
    supplier: str | None = None
    supplier_id: str | None = None
    factory_id: str | None = None
    items: list[SummaryItem] = field(default_factory=list)
    online_items: list[SummaryItem] = field(default_factory=list)
    is_tables: list[IsTable] = field(default_factory=list)
    repl_tables: list[ReplTable] = field(default_factory=list)
    cluster_plans: list[ClusterPlan] = field(default_factory=list)
    store_list: list[StoreAllocation] = field(default_factory=list)
    type_tables: list[TypeTable] = field(default_factory=list)
    item_info: list[InfoItem] | None = None     # None: no usable Item Info sheet
    errors: list[Issue] = field(default_factory=list)
    warnings: list[Issue] = field(default_factory=list)


# --- sheets ----------------------------------------------------------------------------------

def _find_sheet(workbook: Workbook, names: str | tuple[str, ...]) -> Sheet | None:
    wanted = {norm(name) for name in ((names,) if isinstance(names, str) else names)}
    for title in workbook.sheetnames:
        if norm(title) in wanted:
            return workbook[title]
    return None


_ITEM_COLUMNS = {
    "season": ("Season",),
    "department": ("Department",),
    "fineline": ("Fineline Number",),
    "supplier": ("Supplier Name", "Supplier"),
    "supplier_id": ("Supplier ID",),
    "factory_id": ("Factory ID",),
    "description": ("Item Description",),
    "style": ("Supplier Stock#", "Supplier Stock"),
    "colour": ("Color",),
    "total_units": ("Total Units",),
}


def _item_header(grid: list[tuple[Any, ...]]) -> tuple[int, dict[str, int]] | None:
    for index, row in enumerate(grid[:30]):
        columns = _columns(row, _ITEM_COLUMNS)
        if {"style", "description", "colour"} <= columns.keys():
            return index, columns
    return None


def _item_rows(grid: list[tuple[Any, ...]], header: tuple[int, dict[str, int]]):
    """(row index, style, description, colour, row) of each item row below the header."""
    index, cols = header
    for r in range(index + 1, len(grid)):
        row = grid[r]
        style, description, colour = (text(_cell(row, cols[k])) for k in ("style", "description", "colour"))
        if style and description and colour and to_float(colour) is None:   # numeric colour: footer row
            yield r, style, description, colour, row


def _parse_items(grid, header) -> list[SummaryItem]:
    cols = header[1]
    return [SummaryItem(style, colour, description, to_int(_cell(row, cols.get("total_units"))))
            for _, style, description, colour, row in _item_rows(grid, header)]


def _parse_is_tables(sheet: Sheet) -> tuple[str | None, list[IsTable]]:
    grid = list(sheet.iter_rows())
    fl_desc = next((text(v) for row in grid[:12] if text(v := _labeled(row, "FL Desc"))), None)
    columns = {"walmart_style": ("Style",), "style": ("Supplier Stock", "Supplier Stock#"),
               "description": ("Item Description",), "colour": ("Color",), "size": ("Size",), "ratio": ("Ratio",)}
    tables: list[IsTable] = []
    r = 0
    while r < len(grid):
        row = grid[r]
        if _label_col(row, "Sup. Name") is None:
            r += 1
            continue
        pack_row = grid[r + 1] if r + 1 < len(grid) else ()
        cols = _columns(grid[r + 2] if r + 2 < len(grid) else (), columns)
        table = IsTable(len(tables) + 1, r + 1, text(_labeled(pack_row, "Pack Name")) or None,
                        to_int(_labeled(pack_row, "Pack Qty")), to_int(_labeled(pack_row, "Total Packs")),
                        to_int(_labeled(row, "Total Units")))
        r += 3
        while r < len(grid):
            data = grid[r]
            if _label_col(data, "Sup. Name") is not None:
                break
            style = text(_cell(data, cols.get("style")))
            walmart_style = text(_cell(data, cols.get("walmart_style")))
            if not style and not walmart_style:
                break
            if walmart_style.lower().startswith("total") or style.lower().startswith("total"):
                r += 1
                continue
            table.lines.append(IsLine(style, text(_cell(data, cols.get("description"))) or None,
                                      text(_cell(data, cols.get("colour"))) or None,
                                      text(_cell(data, cols.get("size"))) or None,
                                      to_int(_cell(data, cols.get("ratio"))), r + 1))
            r += 1
        if table.pack_name or table.lines:
            tables.append(table)
    return fl_desc, tables


_REPL_COLUMNS = {
    "style": ("Style",),
    "description": ("Item Description",),
    "colour": ("Color",),
    "size": ("Size",),
    "vendor_pack": ("Vendor Pack",),
    "repl_qty": ("Repl Quantity",),
    "vendor_packs": ("# Of Vendor Packs", "# of Vendor Packs"),
}


def _parse_repl_tables(sheet: Sheet, source: str) -> list[ReplTable]:
    grid = list(sheet.iter_rows())
    tables: list[ReplTable] = []
    r = 0
    while r < len(grid):
        if _label_col(grid[r], "REPL Date") is None:
            r += 1
            continue
        raw_date = _labeled(grid[r], "REPL Date")
        cols = _columns(grid[r + 2] if r + 2 < len(grid) else (), _REPL_COLUMNS)
        table = ReplTable(source, sheet.title, len(tables) + 1, r + 1, iso_date(raw_date), raw_date)
        r += 3
        while r < len(grid):
            data = grid[r]
            if _label_col(data, "REPL Date") is not None:
                break
            style = text(_cell(data, cols.get("style")))
            if style.lower().startswith("total") or norm(data[0] if data else None).startswith("total for"):
                table.stated_qty = to_int(_cell(data, cols.get("repl_qty")))
                table.stated_packs = to_int(_cell(data, cols.get("vendor_packs")))
                table.total_row = r + 1
                r += 1
                break
            if style:
                table.lines.append(ReplLine(style, text(_cell(data, cols.get("description"))) or None,
                                            text(_cell(data, cols.get("colour"))) or None,
                                            text(_cell(data, cols.get("size"))) or None,
                                            to_int(_cell(data, cols.get("vendor_pack"))),
                                            to_int(_cell(data, cols.get("repl_qty"))),
                                            to_int(_cell(data, cols.get("vendor_packs"))), r + 1))
            r += 1
        if table.lines:
            tables.append(table)
    return tables


def _parse_cluster_plans(grid, header, warnings: list[Issue]) -> list[ClusterPlan]:
    """The Initial Set Distribution Plan of the Store Summary.

    The block is found from its labels, not fixed columns: the label column holds the first
    'In-Store date'; cluster columns run from the next column to the next 'In-Store date' (the
    Replenishment plan) or the first empty cluster header. A date covers the columns to its right
    until the next date. 'IS Qty' is on the item row, 'Total Qty' on a row below it.
    """
    header_index, cols = header
    date_index = label_col = None
    for index, row in enumerate(grid[:header_index]):
        col = _label_col(row, "In-Store date")
        if col is not None:
            date_index, label_col = index, col
            break
    if date_index is None:
        warnings.append(Issue("STORE_SUMMARY_PLAN", "No 'In-Store date' label above the item header: the "
                              "Initial Set plan cannot be read.", STORE_SUMMARY))
        return []
    date_row, header_row = grid[date_index], grid[header_index]
    start = label_col + 1
    end = start - 1
    for col in range(start, max(len(date_row), len(header_row))):
        if norm(_cell(date_row, col)) == "in-store date":
            break
        cluster = norm(_cell(header_row, col))
        if not cluster or cluster == "total units":
            break
        end = col
    date_by_col: dict[int, str] = {}
    current: str | None = None
    for col in range(start, end + 1):
        value = _cell(date_row, col)
        if text(value):
            current = iso_date(value)
            if current is None:   # never let the previous date run on into this column
                warnings.append(Issue("STORE_SUMMARY_PLAN", f"Cell {column_letters(col + 1)}{date_index + 1}: "
                                      f"in-store date {text(value)!r} is not a date.", STORE_SUMMARY))
        if current:
            date_by_col[col] = current

    plans: list[ClusterPlan] = []
    for r, style, description, colour, row in _item_rows(grid, header):
        total_row = None
        for k in range(r, min(r + 8, len(grid))):
            if norm(_cell(grid[k], label_col)) == "total qty":
                total_row = grid[k]
                break
            if k > r and text(_cell(grid[k], cols["style"])):
                break
        if total_row is None:
            warnings.append(Issue("STORE_SUMMARY_PLAN", f"Item {style} / {colour} (row {r + 1}) has no 'Total Qty' row "
                                  f"in column {column_letters(label_col + 1)}.", STORE_SUMMARY))
            continue
        for col in range(start, end + 1):
            total_qty = to_int(_cell(total_row, col))
            if not total_qty:
                continue
            is_qty = to_float(_cell(row, col)) or 0.0
            cluster = text(_cell(header_row, col))
            if col not in date_by_col or not cluster:
                warnings.append(Issue("STORE_SUMMARY_PLAN", f"Item {style} / {colour}, column "
                                      f"{column_letters(col + 1)}: Total Qty {total_qty:,} has no in-store date or "
                                      f"cluster.", STORE_SUMMARY, total_qty))
                continue
            plans.append(ClusterPlan(date_by_col[col], style, description, colour, cluster, is_qty, total_qty,
                                     column_letters(col + 1)))
    return plans


def _parse_store_list(sheet: Sheet, warnings: list[Issue]) -> list[StoreAllocation]:
    """Row 1: Store, Cluster and the pack names; row 2 marks each pack's 'No of Packs' column."""
    if sheet.max_row < 3:
        return []
    header1 = next(sheet.iter_rows(1, 1))
    header2 = next(sheet.iter_rows(2, 2))
    cols = _columns(header1, {"store": ("Store",), "cluster": ("Cluster",)})
    packs = {col: text(header1[col]) for col, value in enumerate(header2)
             if norm(value) == "no of packs" and text(_cell(header1, col))}
    if "store" not in cols or "cluster" not in cols or not packs:
        warnings.append(Issue("STORE_LIST_HEADER", "Store List: no Store / Cluster column or no 'No of Packs' "
                              "column in rows 1-2; it cannot be read.", STORE_LIST))
        return []
    stores = []
    for row in sheet.iter_rows(3):
        store, cluster = text(_cell(row, cols["store"])), text(_cell(row, cols["cluster"]))
        if not store or not cluster or to_float(cluster) is not None:   # numeric cluster: the total row
            continue
        counts = {name: n for col, name in packs.items() if (n := to_int(_cell(row, col)) or 0) > 0}
        stores.append(StoreAllocation(store, cluster, counts))
    return stores


def _parse_type_table(sheet: Sheet, name: str) -> TypeTable | None:
    """The small 'Type | Alloc Type | Units | In-Store date' table at the bottom of a summary sheet."""
    grid = list(sheet.iter_rows())
    for r, row in enumerate(grid):
        cols = {norm(value): col for col, value in enumerate(row) if text(value)}
        if "type" in cols and "units" in cols:
            type_col, units_col, date_col = cols["type"], cols["units"], cols.get("in-store date")
            rows = []
            for k in range(r + 1, len(grid)):
                kind = text(_cell(grid[k], type_col))
                if not kind:
                    break
                rows.append(TypeRow(kind.upper(), to_int(_cell(grid[k], units_col)) or 0,
                                    iso_date(_cell(grid[k], date_col)) if date_col is not None else None, k + 1))
            return TypeTable(name, date_col is not None, rows)
    return None


def _parse_item_info(sheet: Sheet) -> list[InfoItem] | None:
    grid = list(sheet.iter_rows())
    wanted = {"style": ("Supplier Stock ID", "Supplier Stock#", "Supplier Stock"), "colour": ("Color",),
              "size": ("Clothing Size", "Size")}
    for r, row in enumerate(grid[:10]):
        cols = _columns(row, wanted)
        if len(cols) == len(wanted):
            break
    else:
        return None
    items = []
    for row in grid[r + 1:]:
        style, colour, size = (text(_cell(row, cols[k])) for k in ("style", "colour", "size"))
        if style and colour and size:
            items.append(InfoItem(style, colour, size))
    return items


def extract(content: bytes) -> Extraction:
    """Read the AEX workbook. Raises InputFileError when it is not an .xlsx or not an AEX file."""
    workbook = Workbook(content)
    summary = _find_sheet(workbook, STORE_SUMMARY)
    if summary is None:
        raise InputFileError(f"it is not a Walmart AEX workbook: there is no '{STORE_SUMMARY}' sheet "
                             f"(sheets: {', '.join(workbook.sheetnames) or 'none'})")
    ex = Extraction(sheets=workbook.sheetnames)

    grid = list(summary.iter_rows())
    header = _item_header(grid)
    if header is None:
        ex.errors.append(Issue("STORE_SUMMARY_HEADER", "Store Summary: no item header row (Supplier Stock#, Item "
                               "Description, Color) in the first 30 rows, so the Initial Set plan cannot be read.",
                               STORE_SUMMARY))
    else:
        ex.items = _parse_items(grid, header)
        ex.cluster_plans = _parse_cluster_plans(grid, header, ex.warnings)
        first = next(_item_rows(grid, header), None)
        if first is not None:
            row, cols = first[4], header[1]
            ex.season, ex.department, ex.fineline, ex.supplier, ex.supplier_id, ex.factory_id = (
                text(_cell(row, cols.get(k))) or None
                for k in ("season", "department", "fineline", "supplier", "supplier_id", "factory_id"))

    online = _find_sheet(workbook, ONLINE_SUMMARY)
    if online is not None:
        online_grid = list(online.iter_rows())
        online_header = _item_header(online_grid)
        ex.online_items = _parse_items(online_grid, online_header) if online_header else []

    is_sheet = _find_sheet(workbook, PACK_IS_SHEET)
    if is_sheet is None:
        ex.warnings.append(Issue("MISSING_SHEET", f"No '{PACK_IS_SHEET}' sheet: no Initial Set packs.", PACK_IS_SHEET))
    else:
        ex.fineline_description, ex.is_tables = _parse_is_tables(is_sheet)
    for names, source in ((PACK_REPL_SHEET, "STORE_REPL"), (PACK_ONLINE_REPL_SHEETS, "ONLINE_REPL")):
        sheet = _find_sheet(workbook, names)
        if sheet is not None:
            ex.repl_tables += _parse_repl_tables(sheet, source)

    store_list = _find_sheet(workbook, STORE_LIST)
    if store_list is not None:
        ex.store_list = _parse_store_list(store_list, ex.warnings)
    for name, sheet in ((STORE_SUMMARY, summary), (ONLINE_SUMMARY, online)):
        table = _parse_type_table(sheet, name) if sheet is not None else None
        if table is not None:
            ex.type_tables.append(table)
    info = _find_sheet(workbook, ITEM_INFO)
    if info is not None:
        ex.item_info = _parse_item_info(info)
        if ex.item_info is None:
            ex.warnings.append(Issue("ITEM_INFO_HEADER", "Item Info has no Supplier Stock ID / Color / Clothing Size "
                                     "header in rows 1-10; it was not used.", ITEM_INFO))
    return ex
