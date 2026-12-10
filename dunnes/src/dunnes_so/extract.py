"""Read the SKU sheet and the PO ("Packing Details") sheets of a Dunnes Order Commit workbook.

Parsing only: problems are appended to the ``errors`` / ``warnings`` lists passed in.
Adding up and the PASS/FAIL checks are in builder.py.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import date
from typing import Any

from .excel import (Sheet, cell_name, clean_text, jsonable, label_key, parse_colour, parse_date, parse_size,
                    parse_whole_number)

# --- PO sheet columns, found by header text (case, spaces and punctuation ignored) ------------

PO_COLUMNS: dict[str, tuple[str, ...]] = {
    "pack": ("packs", "pack", "packcode"),
    "ean": ("ean", "eancode", "barcode"),
    "colour": ("colour", "color", "colourname", "colorname"),
    "size": ("size", "sizename"),
    "no_in_pack": ("noinpack", "numberinpack", "qtyinpack"),
    "pack_qty": ("packqty", "packquantity"),
    "no_of_packs": ("noofpacks", "numberofpacks"),
    "total_units": ("totalunits", "totalqty", "totalquantity"),
}
REQUIRED_PO_COLUMNS = ("pack", "colour", "size", "no_in_pack", "pack_qty", "no_of_packs", "total_units")
COLUMN_TITLES = {"pack": "Packs", "ean": "EAN", "colour": "Colour", "size": "Size", "no_in_pack": "No in Pack",
                 "pack_qty": "Pack Qty", "no_of_packs": "No of Packs", "total_units": "Total Units"}
HEADER_SEARCH_ROWS = 30
MIN_HEADER_COLUMNS = 4          # a row with 4+ of the 7 required headers is taken as the header row
TOTALS = "totals"               # the spec's end-of-data label
TOTAL_LIKE = frozenset({"total", "totals", "grandtotal", "grandtotals"})
PACKING_TITLE = "packingdetails"

# --- SKU sheet labels ---------------------------------------------------------------------------

STYLE_LABELS = frozenset({"style", "styleno", "stylenumber", "stylecode"})
SUPPLIER_LABELS = frozenset({"supplier", "supplierno", "suppliernumber", "suppliercode"})
SKU_COLOUR_LABELS = ("colour", "color", "colourcode", "colorcode")
SKU_COLOUR_NAME_LABELS = ("colourname", "colorname", "colourdescription", "colordescription")
SKU_SIZE_LABELS = ("size", "sizename")
SKU_EAN_LABELS = ("primaryean", "ean")

# --- delivery date labels, most preferred first (the order the spec lists them) ----------------

DATE_LABELS: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("Delivery Date", ("deliverydate",)),
    ("Delivery", ("delivery",)),
    ("Ship Date", ("shipdate",)),
    ("FOB Date", ("fobdate",)),                       # also "FOB (Date)"
    ("Ex-Factory", ("exfactory", "exfactorydate")),
    ("Due Date", ("duedate",)),
)
_DATE_LABEL_BY_KEY = {key: (priority, title) for priority, (title, keys) in enumerate(DATE_LABELS)
                      for key in keys}
_INLINE_LABEL = re.compile(r"(?P<label>[^:]+?)\s*(?::|\s[-–]\s)\s*(?P<rest>.*)", re.S)


@dataclass
class Issue:
    code: str
    message: str
    sheet: str | None = None
    row: int | None = None
    cell: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {"code": self.code, "sheet": self.sheet, "row": self.row, "cell": self.cell,
                "message": self.message}


@dataclass
class FoundDate:
    """A delivery-date label and the date next to it (``value`` None: no readable date)."""

    label: str
    priority: int
    sheet: str
    label_cell: str
    value_cell: str | None
    value: date | None
    raw: Any
    note: str | None = None

    def source(self) -> dict[str, Any]:
        return {"label": self.label, "sheet": self.sheet, "label_cell": self.label_cell,
                "value_cell": self.value_cell}


@dataclass
class SizeRow:
    row: int
    size: str
    no_in_pack: int
    quantity: int | None        # No in Pack x No of Packs; None when the pack itself is unusable


@dataclass
class Pack:
    code: str
    row: int
    block: int                  # packs in the same block have no empty row between them
    colour: str | None
    ean: str | None
    pack_qty: int | None
    no_of_packs: int | None
    total_units: int | None
    member_rows: list[int] = field(default_factory=list)   # every row of the pack with a size or No in Pack
    sizes: list[SizeRow] = field(default_factory=list)      # those rows that could be read
    counted: bool = True        # False: Colour or No of Packs unusable, so no quantity is taken from it

    @property
    def kind(self) -> str:
        """'ratio' (several sizes in one pack) or 'solid' (one size per pack)."""
        return "ratio" if len(self.member_rows) > 1 else "solid"


@dataclass
class POSheet:
    sheet: str
    po: str
    po_type: str
    hidden: bool
    header_row: int
    columns: dict[str, int]
    packs: list[Pack]
    totals_row: int | None
    total_packs: int | None
    total_units: int | None
    ignored_cells: list[dict[str, Any]]
    dates: list[FoundDate]


@dataclass
class SkuItem:
    row: int
    colour_code: str | None
    colour: str | None
    size: str
    ean: str | None


@dataclass
class SkuInfo:
    sheet: str
    style: str | None = None
    style_description: str | None = None
    supplier_code: str | None = None
    supplier_name: str | None = None
    header_row: int | None = None
    items: list[SkuItem] = field(default_factory=list)
    dates: list[FoundDate] = field(default_factory=list)


# --- recognising a PO sheet ---------------------------------------------------------------------

def find_po_header(sheet: Sheet) -> tuple[int, dict[str, int]] | None:
    """The header row (Packs, EAN, Colour, Size, ...) in the first rows, and the column of each field."""
    best: tuple[int, dict[str, int], int] | None = None
    for row in range(1, HEADER_SEARCH_ROWS + 1):
        columns: dict[str, int] = {}
        for col, value in sheet.row(row).items():
            key = label_key(value)
            for field_name, aliases in PO_COLUMNS.items():
                if key in aliases:
                    columns.setdefault(field_name, col)
                    break
        score = sum(1 for f in REQUIRED_PO_COLUMNS if f in columns)
        if score >= MIN_HEADER_COLUMNS and (best is None or score > best[2]):
            best = (row, columns, score)
            if score == len(REQUIRED_PO_COLUMNS):
                break
    return (best[0], best[1]) if best else None


def has_packing_title(sheet: Sheet) -> bool:
    return any(label_key(value) == PACKING_TITLE for row in range(1, 6) for value in sheet.row(row).values())


def has_totals_label(sheet: Sheet) -> bool:
    """'Totals' in column A, the end of a Dunnes packing list."""
    return any(label_key(cells.get(1)) == TOTALS for cells in sheet.rows.values())


def name_starts_with_number(sheet: Sheet) -> bool:
    return re.match(r"\s*\d", sheet.name) is not None


def po_from_sheet_name(name: str) -> tuple[str | None, str]:
    """'87804- GRP' -> ('87804', 'GRP'): the first number is the PO, the text after it the PO type."""
    match = re.search(r"\d+", name)
    if not match:
        return None, ""
    return match.group(0), name[match.end():].lstrip(" \t-_.:;,–—").strip()


# --- PO sheets ----------------------------------------------------------------------------------

class _PackReader:
    """Walks the data rows of one PO sheet and groups them into packs."""

    def __init__(self, sheet: Sheet, columns: dict[str, int], errors: list[Issue], warnings: list[Issue]):
        self.sheet = sheet
        self.columns = columns
        self.errors = errors
        self.warnings = warnings
        self.packs: list[Pack] = []
        self.current: Pack | None = None
        self.block = 0
        self.codes: dict[str, int] = {}

    # helpers
    def raw(self, row: int) -> dict[str, Any]:
        return {f: self.sheet.value(row, col) for f, col in self.columns.items()}

    def labels(self, row: int) -> set[str]:
        """Label text in the Packs column and in column A (where 'Totals' is written)."""
        return {label_key(self.sheet.value(row, self.columns["pack"])), label_key(self.sheet.value(row, 1))}

    def error(self, code: str, row: int, field_name: str | None, message: str) -> None:
        cell = cell_name(row, self.columns[field_name]) if field_name else None
        self.errors.append(Issue(code, message, self.sheet.name, row, cell))

    def warn(self, code: str, row: int, message: str) -> None:
        self.warnings.append(Issue(code, message, self.sheet.name, row))

    def count(self, row: int, field_name: str) -> tuple[int | None, bool]:
        """A whole, non-negative number from the row. Returns (number, problem_reported)."""
        number, problem = parse_whole_number(self.sheet.value(row, self.columns[field_name]))
        if problem is None and number is not None and number < 0:
            problem = f"{number} is negative"
        if problem:
            self.error("INVALID_NUMBER", row, field_name,
                       f"{COLUMN_TITLES[field_name]} on row {row} cannot be used: {problem}.")
            return None, True
        return number, False

    def why_empty(self, row: int, field_name: str) -> str:
        return self.sheet.formula_note(row, self.columns[field_name])

    def end_group(self) -> None:
        """An empty row (or a skipped row): the pack above is closed."""
        self.current = None
        self.block += 1

    # rows
    def read_row(self, row: int) -> None:
        raw = self.raw(row)
        if all(value is None for value in raw.values()):
            self.end_group()
            return
        if label_key(raw["pack"]) == PACKING_TITLE or (
                label_key(raw["pack"]) in PO_COLUMNS["pack"] and label_key(raw["size"]) in PO_COLUMNS["size"]):
            self.warn("REPEATED_HEADER", row, f"Row {row} repeats the title or header row and was skipped.")
            self.end_group()
            return
        code = clean_text(raw["pack"])
        if code is not None:
            self.start_pack(row, raw, code)
            self.add_size_row(self.current, row, raw)
            return
        if raw["size"] is None and raw["no_in_pack"] is None:
            values = ", ".join(f"{COLUMN_TITLES[f]} {jsonable(v)!r}" for f, v in raw.items() if v is not None)
            self.error("UNEXPECTED_ROW", row, None,
                       f"Row {row} has {values} but no pack code and no size; it was not counted.")
            return
        if self.current is None:
            self.error("NO_PACK_HEADER", row, "pack",
                       f"Row {row} has a size but no pack code, and no pack starts above it (an empty row or "
                       "the header is above it); it was not counted.")
            return
        conflict = self.conflict(raw)
        if conflict:
            pack = self.current
            self.error("CONFLICTING_ROW", row, None,
                       f"Row {row} has no pack code but {conflict}, so it is unclear whether it belongs to pack "
                       f"{pack.code} (row {pack.row}) or is a pack whose code is missing; it was not counted.")
            return
        self.note_sub_row_values(row, raw)
        self.add_size_row(self.current, row, raw)

    def start_pack(self, row: int, raw: dict[str, Any], code: str) -> None:
        colour = parse_colour(raw["colour"])
        no_of_packs, bad_packs = self.count(row, "no_of_packs")
        pack_qty, _ = self.count(row, "pack_qty")
        total_units, _ = self.count(row, "total_units")
        pack = Pack(code=code, row=row, block=self.block, colour=colour, ean=clean_text(raw.get("ean")),
                    pack_qty=pack_qty, no_of_packs=no_of_packs, total_units=total_units)
        if colour is None:
            pack.counted = False
            self.error("MISSING_COLOUR", row, "colour", f"Pack {code} on row {row} has no Colour"
                       f"{self.why_empty(row, 'colour')}; its sizes were not counted.")
        if no_of_packs is None:
            pack.counted = False
            if not bad_packs:
                self.error("MISSING_NO_OF_PACKS", row, "no_of_packs", f"Pack {code} on row {row} has no No of "
                           f"Packs{self.why_empty(row, 'no_of_packs')}; its sizes were not counted.")
        if code in self.codes:
            self.warn("DUPLICATE_PACK_CODE", row, f"Pack code {code} is used on rows {self.codes[code]} and {row}.")
        self.codes.setdefault(code, row)
        self.packs.append(pack)
        self.current = pack

    def add_size_row(self, pack: Pack, row: int, raw: dict[str, Any]) -> None:
        if raw["size"] is None and raw["no_in_pack"] is None:
            return                                  # a pack header with its sizes on the rows below
        pack.member_rows.append(row)
        size, size_problem = parse_size(raw["size"])
        if size_problem:
            self.error("INVALID_SIZE", row, "size", f"Row {row}: {size_problem}; the row was not counted.")
            return
        no_in_pack, bad_number = self.count(row, "no_in_pack")
        if bad_number:
            return
        if size is None:
            self.error("MISSING_SIZE", row, "size", f"Row {row} has No in Pack {no_in_pack} but no Size"
                       f"{self.why_empty(row, 'size')}; it was not counted.")
            return
        if no_in_pack is None:
            self.error("MISSING_NO_IN_PACK", row, "no_in_pack", f"Size {size} on row {row} (pack {pack.code}) "
                       f"has no No in Pack{self.why_empty(row, 'no_in_pack')}; it was not counted.")
            return
        quantity = no_in_pack * pack.no_of_packs if pack.counted and pack.no_of_packs is not None else None
        pack.sizes.append(SizeRow(row=row, size=size, no_in_pack=no_in_pack, quantity=quantity))

    def conflict(self, raw: dict[str, Any]) -> str | None:
        """Why a row without a pack code cannot inherit the Colour and No of Packs of the pack above."""
        pack = self.current
        colour = parse_colour(raw["colour"])
        if colour is not None and colour != pack.colour:
            return f"Colour {colour} (pack {pack.code} is {pack.colour})"
        if raw["no_of_packs"] is not None:
            number, _ = parse_whole_number(raw["no_of_packs"])
            if number is None or number != pack.no_of_packs:
                return f"No of Packs {jsonable(raw['no_of_packs'])} (pack {pack.code} has {pack.no_of_packs})"
        return None

    def note_sub_row_values(self, row: int, raw: dict[str, Any]) -> None:
        """A sub-row is counted with its pack; own Pack Qty / Total Units that disagree are only noted."""
        pack = self.current
        no_in_pack, _ = parse_whole_number(raw["no_in_pack"])
        own_units = no_in_pack * pack.no_of_packs if None not in (no_in_pack, pack.no_of_packs) else None
        for field_name, allowed in (("pack_qty", {pack.pack_qty}), ("total_units", {pack.total_units, own_units})):
            if raw[field_name] is None:
                continue
            number, _ = parse_whole_number(raw[field_name])
            if number is None or number not in allowed:
                self.warn("SUB_ROW_VALUE", row, f"Row {row} (part of pack {pack.code}, row {pack.row}) has "
                          f"{COLUMN_TITLES[field_name]} {jsonable(raw[field_name])}, which matches neither the "
                          "pack nor the row; the row was counted with the pack.")

    def finish(self) -> None:
        for pack in self.packs:
            if not pack.member_rows:
                self.error("NO_SIZES", pack.row, "size", f"Pack {pack.code} on row {pack.row} has no size rows.")


def parse_po_sheet(sheet: Sheet, po: str, po_type: str, header_row: int, columns: dict[str, int],
                   errors: list[Issue], warnings: list[Issue]) -> POSheet:
    reader = _PackReader(sheet, columns, errors, warnings)
    rows = [row for row in sheet.rows if row > header_row]

    # The data ends at the 'Totals' row. Without one, at the last 'Total' / 'Grand Total' row.
    # Any other 'Total' row before the end is a subtotal and is skipped.
    totals_rows = [row for row in rows if TOTALS in reader.labels(row)]
    total_like = [row for row in rows if reader.labels(row) & TOTAL_LIKE]
    totals_row = totals_rows[0] if totals_rows else (total_like[-1] if total_like else None)

    previous = header_row
    for row in rows:
        if totals_row is not None and row >= totals_row:
            break
        if row > previous + 1:
            reader.end_group()                      # the rows in between are empty
        previous = row
        if row in total_like:
            reader.warn("SUBTOTAL_ROW", row, f"Row {row} looks like a subtotal and was skipped; the data ends at "
                        f"the Totals row {totals_row}.")
            reader.end_group()
            continue
        reader.read_row(row)
    reader.finish()

    dates = find_delivery_dates(sheet)
    total_packs = total_units = None
    ignored: list[dict[str, Any]] = []
    if totals_row is None:
        errors.append(Issue("NO_TOTALS_ROW", f"No 'Totals' row below the data on sheet '{sheet.name}': total "
                            "units and total packs cannot be checked.", sheet.name))
    else:
        total_packs, bad = reader.count(totals_row, "no_of_packs")
        if total_packs is None and not bad:
            errors.append(Issue("MISSING_TOTAL", f"The Totals row {totals_row} has no No of Packs"
                                f"{reader.why_empty(totals_row, 'no_of_packs')}.", sheet.name, totals_row,
                                cell_name(totals_row, columns["no_of_packs"])))
        total_units, bad = reader.count(totals_row, "total_units")
        if total_units is None and not bad:
            errors.append(Issue("MISSING_TOTAL", f"The Totals row {totals_row} has no Total Units"
                                f"{reader.why_empty(totals_row, 'total_units')}.", sheet.name, totals_row,
                                cell_name(totals_row, columns["total_units"])))
        # Cells after the Totals row are ignored (e.g. a stray 310), except a delivery-date label.
        used = {cell_name(totals_row, c) for c in (1, columns["pack"], columns["no_of_packs"], columns["total_units"])}
        used |= {c for d in dates for c in (d.label_cell, d.value_cell) if c}
        ignored = [{"cell": cell_name(r, c), "value": jsonable(v)} for (r, c), v in sorted(sheet.cells.items())
                   if r >= totals_row and cell_name(r, c) not in used]
        # Pack rows after the Totals row would be lost without a word: report them.
        lost = [row for row in rows if row > totals_row and clean_text(sheet.value(row, columns["pack"]))
                and not (reader.labels(row) & TOTAL_LIKE) and sheet.value(row, columns["size"]) is not None]
        if lost:
            errors.append(Issue("DATA_AFTER_TOTALS", f"Rows {', '.join(map(str, lost))} have a pack code and a size "
                                f"but come after the Totals row {totals_row}; they were not counted.", sheet.name,
                                lost[0]))
    return POSheet(sheet=sheet.name, po=po, po_type=po_type, hidden=sheet.hidden, header_row=header_row,
                   columns=columns, packs=reader.packs, totals_row=totals_row, total_packs=total_packs,
                   total_units=total_units, ignored_cells=ignored, dates=dates)


# --- SKU sheet ----------------------------------------------------------------------------------

def find_sku_sheets(sheets: list[Sheet]) -> list[Sheet]:
    """Sheets named 'SKU...' (else titled 'SKU Details'), visible ones first."""
    found = [s for s in sheets if label_key(s.name).startswith("sku")]
    if not found:
        found = [s for s in sheets if any(label_key(s.value(r, c)) == "skudetails"
                                          for r in range(1, 4) for c in range(1, 4))]
    return sorted(found, key=lambda s: s.hidden)


def _next_cells(sheet: Sheet, row: int, col: int) -> tuple[int, int]:
    """The column right after a label (past its merged range) and the column after that one."""
    first = sheet.merged_end(row, col)[1] + 1
    return first, sheet.merged_end(row, first)[1] + 1


def _first(keys: dict[str, int], labels: tuple[str, ...]) -> int | None:
    return next((keys[label] for label in labels if label in keys), None)


def parse_sku(sheet: Sheet, errors: list[Issue]) -> SkuInfo:
    info = SkuInfo(sheet=sheet.name)
    style_seen = supplier_seen = False
    for row in range(1, 11):
        for col, value in sheet.row(row).items():
            key = label_key(value)
            if key in STYLE_LABELS and not style_seen:
                style_seen = True
                # The style number is the cell right of the label (B2), never a cell further right.
                style_col, description_col = _next_cells(sheet, row, col)
                info.style = clean_text(sheet.value(row, style_col))
                info.style_description = clean_text(sheet.value(row, description_col))
                if info.style is None:
                    errors.append(Issue("STYLE_NOT_FOUND", f"The cell right of the 'Style' label "
                                        f"({cell_name(row, style_col)}) is empty{sheet.formula_note(row, style_col)}"
                                        ", so the style number is unknown.", sheet.name, row,
                                        cell_name(row, style_col)))
            elif key in SUPPLIER_LABELS and not supplier_seen:
                supplier_seen = True
                code_col, name_col = _next_cells(sheet, row, col)
                info.supplier_code = clean_text(sheet.value(row, code_col))
                info.supplier_name = clean_text(sheet.value(row, name_col))
    if not style_seen:
        errors.append(Issue("STYLE_NOT_FOUND", "The SKU sheet has no 'Style' label (normally A2, with the style "
                            "number in B2), so the style number is unknown.", sheet.name))

    for row in range(1, 21):
        keys: dict[str, int] = {}
        for col, value in sheet.row(row).items():
            key = label_key(value)
            if key:
                keys.setdefault(key, col)
        colour_col, size_col = _first(keys, SKU_COLOUR_LABELS), _first(keys, SKU_SIZE_LABELS)
        if colour_col and size_col:
            info.header_row = row
            break
    if info.header_row is None:
        errors.append(Issue("SKU_LIST_NOT_FOUND", "The SKU sheet has no header row with 'Colour' and 'Size', so "
                            "colours and sizes cannot be checked.", sheet.name))
    else:
        # Colour code is under 'Colour' and the colour name in the next column (it has no header).
        name_col = _first(keys, SKU_COLOUR_NAME_LABELS)
        if name_col is None and colour_col + 1 != size_col:
            name_col = colour_col + 1
        ean_col = _first(keys, SKU_EAN_LABELS)
        for row in sorted(r for r in sheet.rows if r > info.header_row):
            code = clean_text(sheet.value(row, colour_col))
            name = parse_colour(sheet.value(row, name_col)) if name_col else None
            size, _ = parse_size(sheet.value(row, size_col))
            if size is None or (code is None and name is None):
                continue                            # not a SKU line (an empty row or a note below the list)
            info.items.append(SkuItem(row=row, colour_code=code, colour=name, size=size,
                                      ean=clean_text(sheet.value(row, ean_col)) if ean_col else None))
    info.dates = find_delivery_dates(sheet)
    return info


# --- delivery dates -----------------------------------------------------------------------------

def _first_value(sheet: Sheet, cells: list[tuple[int, int]]) -> tuple[tuple[int, int], Any] | None:
    for cell in cells:
        value = sheet.value(*cell)
        if value is not None:
            return cell, value
    return None


def _date_next_to(sheet: Sheet, row: int, col: int, title: str, priority: int) -> FoundDate:
    last_row, last_col = sheet.merged_end(row, col)
    right = _first_value(sheet, [(row, c) for c in range(last_col + 1, last_col + 4)])
    below = _first_value(sheet, [(r, col) for r in range(last_row + 1, last_row + 4)])
    for found in (right, below):
        if found is None:
            continue
        (r, c), raw = found
        value, note = parse_date(raw)
        if value is not None:
            return FoundDate(title, priority, sheet.name, cell_name(row, col), cell_name(r, c), value, raw, note)
    nearest = right or below
    return FoundDate(title, priority, sheet.name, cell_name(row, col),
                     cell_name(*nearest[0]) if nearest else None, None, nearest[1] if nearest else None)


def find_delivery_dates(sheet: Sheet) -> list[FoundDate]:
    """Every delivery-date label on the sheet ('Delivery Date', 'Ship Date', 'FOB Date', ...) with the
    date to its right or below it, or in the same cell after a colon ('Delivery Date: 01/10/2027')."""
    found: list[FoundDate] = []
    for (row, col), value in sorted(sheet.cells.items()):
        if not isinstance(value, str):
            continue
        text = value.strip()
        inline = _INLINE_LABEL.fullmatch(text)
        if inline and label_key(inline["label"]) in _DATE_LABEL_BY_KEY:
            key, rest = label_key(inline["label"]), inline["rest"].strip()
        elif label_key(text) in _DATE_LABEL_BY_KEY:
            key, rest = label_key(text), ""
        else:
            continue
        priority, title = _DATE_LABEL_BY_KEY[key]
        if rest:
            here = cell_name(row, col)
            parsed, note = parse_date(rest)
            found.append(FoundDate(title, priority, sheet.name, here, here, parsed, rest, note))
        else:
            found.append(_date_next_to(sheet, row, col, title, priority))
    return found
