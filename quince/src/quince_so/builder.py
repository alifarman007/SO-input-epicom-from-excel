"""Read the Quince forecast export and build the JSON-ready report.

The sheet "Detail" has, under a few title rows (one of them "Export Date"), one row per fabric / style /
colour / attribute ("Open POs", "Req Receipts") with the units per month in columns "<Mon YY> (Units)".
The file has no sizes: Quince sends the size ratio (% per size) by mail.

An order line is one style + colour + size:

- style: Style; colour: Product Color;
- quantity: the units in the LAST month column (e.g. "May 27 (Units)"), Open POs + Req Receipts of the
  colour, split into sizes by the style's size ratio (whole units; the colour's total stays the same);
- delivery date: the Export Date at the top of the sheet.

Without a size ratio for a style its units have no order lines (error SIZE_RATIO_MISSING).
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from datetime import datetime, timezone
from typing import Any, Mapping

from ._version import __version__
from .errors import InputFileError
from .excel import (MONTHS, Source, Workbook, cell, column_letter, header_key, is_blank, open_workbook, parse_date,
                    parse_quantity, text)
from .ratio import ALL_STYLES, Ratio, parse_ratios, split, style_key

SCHEMA_VERSION = "1"
PASS, CHECK_FAILED = "PASS", "CHECK FAILED"
SHEET = "Detail"
HEADER_SEARCH_ROWS = 30
# field: header aliases in header_key form (preferred first)
FIELDS = {
    "style": ("style",), "colour": ("productcolor", "productcolour", "color", "colour"),
    "attribute": ("attribute",), "product": ("productname",), "fabric": ("fabricdescription",),
}
REQUIRED = ("style", "colour")
LABELS = {"style": "Style", "colour": "Product Color"}
# the attributes whose units are added up (header_key -> as the file writes it)
ATTRIBUTES = {"openpos": "Open POs", "reqreceipts": "Req Receipts"}
NO_ATTRIBUTE = "(blank)"
MONTH_HEADER = re.compile(r"([A-Za-z]{3,9})[\s\-'/.]*(\d{4}|\d{2})\s*\(\s*units?\s*\)", re.IGNORECASE)
EXPORT_DATE = "exportdate"


@dataclass
class Issue:
    code: str
    message: str
    sheet: str | None = None
    row: int | None = None
    cell: str | None = None
    style: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {"code": self.code, "sheet": self.sheet, "row": self.row, "cell": self.cell, "style": self.style,
                "message": self.message}


@dataclass
class MonthColumn:
    index: int
    header: str
    month: str                      # "2027-05"
    quantity: int = 0               # units of the rows used


@dataclass
class Colour:
    colour: str
    quantity: int = 0
    attributes: dict[str, int] = field(default_factory=dict)
    rows: list[int] = field(default_factory=list)
    sizes: list[dict[str, Any]] | None = None     # after the split


@dataclass
class Style:
    key: str
    style: str
    product: str
    colours: dict[str, Colour] = field(default_factory=dict)     # colour key -> colour, in file order
    ratio: Ratio | None = None

    @property
    def quantity(self) -> int:
        return sum(c.quantity for c in self.colours.values())


@dataclass
class Table:
    sheet: str
    rows: list[list[Any]]
    header: int                     # index in rows (Excel row = header + 1)
    columns: dict[str, int]         # field -> column index
    months: list[MonthColumn]       # every month column, left to right; the last one is used


def extract_orders(source: Source, *, name: str | None = None,
                   size_ratios: Mapping[str, Any] | None = None) -> dict[str, Any]:
    """Read a Quince forecast export (a path, bytes or a binary file) and return the report.

    ``name``: the file name shown in the report (useful for uploaded bytes). ``size_ratios``: the size
    ratio, {style or "*": {size: percent}} ("*" = every style without its own; a style's percentages add
    up to 100); without it there are no order lines. Raises :class:`quince_so.SizeRatioError` when the
    size ratio cannot be used and :class:`quince_so.InputFileError` when the file cannot be read or is not
    the expected export; every other problem is reported inside the result ("CHECK FAILED").
    """
    ratios = parse_ratios(size_ratios)              # checked first: it needs no file
    book = open_workbook(source, name=name)
    try:
        return build_report(book, ratios, given=size_ratios is not None)
    finally:
        book.close()


# --- reading ------------------------------------------------------------------------------------

def _month(header: str) -> str | None:
    """'May 27 (Units)' -> '2027-05'; None when the header is not a month column."""
    match = MONTH_HEADER.fullmatch(header)
    month = MONTHS.get(match[1].lower()) if match else None
    if not month:
        return None
    year = int(match[2])
    return f"{year + 2000 if year < 100 else year:04d}-{month:02d}"


def _find_header(rows: list[list[Any]]) -> tuple[int, dict[str, int], list[MonthColumn]] | None:
    for r, row in enumerate(rows[:HEADER_SEARCH_ROWS]):
        keys = [header_key(v) for v in row]
        columns: dict[str, int] = {}
        for name, aliases in FIELDS.items():
            for alias in aliases:
                if alias in keys:
                    columns[name] = keys.index(alias)
                    break
        months = [MonthColumn(c, text(v), m) for c, v in enumerate(row) if (m := _month(text(v)))]
        if all(f in columns for f in REQUIRED) and months:
            return r, columns, months
    return None


def _read_table(book: Workbook) -> Table:
    detail = book.find_sheet(SHEET)
    for sheet in ([detail] if detail else []) + [s for s in book.sheet_names if s != detail]:
        rows = book.read(sheet)
        found = _find_header(rows)
        if found:
            return Table(sheet, rows, *found)
    shown = ", ".join(f"'{s}'" for s in book.sheet_names[:10]) or "none"
    raise InputFileError(f"'{book.name}' has no sheet with the columns Style, Product Color and a month column such "
                         f"as 'May 27 (Units)' in its first {HEADER_SEARCH_ROWS} rows (its sheets: {shown}). Is this "
                         "the Quince forecast export (sheet 'Detail')?")


def _export_date(table: Table, errors: list[Issue], warnings: list[Issue]) -> tuple[str | None, dict[str, Any]]:
    """The Export Date at the top of the sheet: the cell right of the label (or under it)."""
    info: dict[str, Any] = {"cell": None, "text": None, "date": None, "read_as": None}
    for r, row in enumerate(table.rows[:table.header]):
        for c, value in enumerate(row):
            if header_key(value) != EXPORT_DATE:
                continue
            right = next(((c2, v) for c2, v in enumerate(row[c + 1:c + 4], c + 1) if not is_blank(v)), None)
            if right is not None:                                               # B3 next to "Export Date" in A3
                at_row, at_col, raw = r, right[0], right[1]
            elif r + 1 < table.header and not is_blank(cell(table.rows[r + 1], c)):   # or under the label
                at_row, at_col, raw = r + 1, c, cell(table.rows[r + 1], c)
            else:
                at_row, at_col, raw = r, c + 1, None
            info["cell"] = f"{column_letter(at_col)}{at_row + 1}"
            found, how = parse_date(raw)
            info.update(text=text(raw) or None, date=found.isoformat() if found else None, read_as=how or None)
            if found is None:
                code = "MISSING_DELIVERY_DATE" if is_blank(raw) else "INVALID_DATE"
                what = "is empty" if is_blank(raw) else f"is {text(raw)!r}, not a date"
                errors.append(Issue(code, f"The Export Date (the delivery date) {what}; the order lines have no "
                                    "delivery date.", table.sheet, at_row + 1, info["cell"]))
            elif how == "month/day/year":
                warnings.append(Issue("DATE_READ_MONTH_FIRST", f"The Export Date {text(raw)!r} is no date when read "
                                      f"day first, so it is read month first: {found.isoformat()}.", table.sheet,
                                      at_row + 1, info["cell"]))
            return info["date"], info
    errors.append(Issue("MISSING_DELIVERY_DATE", f"No 'Export Date' above the header (row {table.header + 1}); the "
                        "order lines have no delivery date.", table.sheet))
    return None, info


def _read_styles(table: Table, used: MonthColumn, errors: list[Issue], warnings: list[Issue]
                 ) -> tuple[dict[str, Style], int, dict[str, int]]:
    """The styles and colours with their units (style key -> Style, in file order), the number of data
    rows, and the units per attribute."""
    cols = table.columns
    styles: dict[str, Style] = {}
    seen: dict[tuple[str, str, str], tuple[int, int]] = {}     # (style, colour, attribute) -> (row, units)
    per_attribute: dict[str, int] = {}
    blank: list[int] = []                                      # rows with a style and colour but no units
    data_rows = 0
    for r in range(table.header + 1, len(table.rows)):
        row, excel_row = table.rows[r], r + 1
        raw_style, raw_colour, raw_qty = cell(row, cols["style"]), cell(row, cols["colour"]), cell(row, used.index)
        if is_blank(raw_style) and is_blank(raw_colour) and is_blank(raw_qty):
            continue
        data_rows += 1
        style, colour = text(raw_style), text(raw_colour)
        ref = f"{column_letter(used.index)}{excel_row}"
        try:
            quantity = 0 if is_blank(raw_qty) else parse_quantity(raw_qty)
        except ValueError:
            errors.append(Issue("INVALID_NUMBER", f"Row {excel_row}: {used.header} is {text(raw_qty)!r}, not a whole "
                                "number of units; the row is not used.", table.sheet, excel_row, ref, style or None))
            continue
        if is_blank(raw_qty) and style and colour:
            blank.append(excel_row)
        if not style or not colour:
            if quantity:
                empty = " / ".join(LABELS[f] for f, v in (("style", style), ("colour", colour)) if not v)
                errors.append(Issue("MISSING_VALUE", f"Row {excel_row}: no {empty} for {quantity:,} units; the row is "
                                    "not used.", table.sheet, excel_row, ref, style or None))
            continue
        attribute = text(cell(row, cols.get("attribute"))) if "attribute" in cols else ""
        attribute_key = header_key(attribute)
        if attribute_key and attribute_key not in ATTRIBUTES:
            if quantity:
                errors.append(Issue("UNKNOWN_ATTRIBUTE", f"Row {excel_row}: Attribute {attribute!r} is not Open POs or "
                                    f"Req Receipts; its {quantity:,} units are not used.", table.sheet, excel_row, ref,
                                    style))
            continue
        key = (style_key(style), style_key(colour), attribute_key)
        if key in seen:
            first, first_qty = seen[key]
            what = f"{style} {colour}" + (f" {attribute}" if attribute else "")
            if first_qty == quantity:
                warnings.append(Issue("DUPLICATE_ROW", f"Row {excel_row}: {what} is also on row {first} with the same "
                                      f"{quantity:,} units (another fabric?); counted once.", table.sheet, excel_row,
                                      ref, style))
            else:
                errors.append(Issue("CONFLICTING_ROWS", f"Row {excel_row}: {what} is also on row {first} with other "
                                    f"units ({quantity:,} here, {first_qty:,} there); row {first} is used.",
                                    table.sheet, excel_row, ref, style))
            continue
        seen[key] = (excel_row, quantity)
        entry = styles.get(key[0])
        if entry is None:
            entry = styles[key[0]] = Style(key[0], style, text(cell(row, cols.get("product"))))
        elif not entry.product:
            entry.product = text(cell(row, cols.get("product")))
        shade = entry.colours.get(key[1])
        if shade is None:
            shade = entry.colours[key[1]] = Colour(colour)
        shade.quantity += quantity
        name = ATTRIBUTES.get(attribute_key, NO_ATTRIBUTE)
        shade.attributes[name] = shade.attributes.get(name, 0) + quantity
        shade.rows.append(excel_row)
        per_attribute[name] = per_attribute.get(name, 0) + quantity
        for month in table.months:
            try:
                month.quantity += 0 if is_blank(cell(row, month.index)) else parse_quantity(cell(row, month.index))
            except ValueError:
                pass                       # (only the used column must be numbers; checked above)
    if blank:
        shown = ", ".join(map(str, blank[:20])) + (f" and {len(blank) - 20} more" if len(blank) > 20 else "")
        warnings.append(Issue("BLANK_UNITS", f"{len(blank)} row(s) have no value in '{used.header}' and count as 0 units "
                              f"(row(s) {shown}). An Excel error such as #N/A, or a formula without a saved result, also "
                              "reads as empty: check these rows in the file.", table.sheet, blank[0],
                              f"{column_letter(used.index)}{blank[0]}"))
    return styles, data_rows, per_attribute


# --- the report ---------------------------------------------------------------------------------

def _units(value: int) -> str:
    return f"{value:,} unit{'' if value == 1 else 's'}"


def build_report(book: Workbook, ratios: dict[str, Ratio], *, given: bool = True) -> dict[str, Any]:
    """The report of an open workbook. ``ratios``: from :func:`quince_so.ratio.parse_ratios`; ``given``:
    whether the caller sent a size ratio at all (an empty one counts as none)."""
    errors: list[Issue] = []
    warnings: list[Issue] = []
    table = _read_table(book)
    used = table.months[-1]
    delivery, export = _export_date(table, errors, warnings)
    styles, data_rows, per_attribute = _read_styles(table, used, errors, warnings)

    lines: list[dict[str, Any]] = []
    missing: list[Style] = []
    for entry in styles.values():
        if entry.quantity == 0:
            continue
        entry.ratio = ratios.get(entry.key) or ratios.get(ALL_STYLES)
        if entry.ratio is None:
            missing.append(entry)
            continue
        for shade in entry.colours.values():
            if shade.quantity == 0:
                continue
            parts = [(size, units) for size, units in split(shade.quantity, entry.ratio) if units > 0]
            shade.sizes = [{"size": size, "quantity": units} for size, units in parts]
            lines.extend({"style": entry.style, "colour": shade.colour, "size": size, "delivery_date": delivery,
                          "quantity": units} for size, units in parts)

    with_units = [s for s in styles.values() if s.quantity > 0]
    colours = sum(1 for s in with_units for c in s.colours.values() if c.quantity > 0)
    file_quantity = sum(s.quantity for s in styles.values())
    not_split = sum(s.quantity for s in missing)
    if missing:
        listed = ", ".join(f"{s.style} ({s.quantity:,})" for s in missing[:20])
        more = f" and {len(missing) - 20} more" if len(missing) > 20 else ""
        if not ratios:
            message = (f"The file has no sizes and no size ratio was given, so there are no order lines yet: give the "
                       f"size ratio (% per size) of each style ({len(missing)} styles, {_units(not_split)}: "
                       f"{listed}{more}).")
        else:
            message = (f"No size ratio for {len(missing)} style{'' if len(missing) == 1 else 's'} with units: "
                       f"{listed}{more} ({_units(not_split)} in all); their units are not in the order lines.")
        issue = Issue("SIZE_RATIO_MISSING", message, table.sheet)
        errors.append(issue)
    if file_quantity == 0 and any(m.quantity for m in table.months[:-1]):
        filled = ", ".join(f"'{m.header}' has {_units(m.quantity)}" for m in table.months[:-1] if m.quantity)
        errors.append(Issue("NO_UNITS_IN_LAST_MONTH", f"The last month column '{used.header}', the one used, has no units, "
                            f"but {filled}: check which month is to be ordered.", table.sheet, table.header + 1,
                            f"{column_letter(used.index)}{table.header + 1}"))
    unused = [r.style for k, r in ratios.items() if k != ALL_STYLES and k not in styles]
    if unused:
        warnings.append(Issue("SIZE_RATIO_UNUSED", f"The size ratio names {len(unused)} style(s) that are not in the "
                              f"file: {', '.join(unused[:20])}{' …' if len(unused) > 20 else ''}."))

    # checks: every colour's sizes add up to the colour; lines + units without a ratio = the file
    failures: list[dict[str, Any]] = []
    for entry in with_units:
        for shade in entry.colours.values():
            if shade.sizes is not None and sum(s["quantity"] for s in shade.sizes) != shade.quantity:
                failures.append({"code": "SPLIT_TOTAL", "style": entry.style, "message": f"{entry.style} {shade.colour}: "
                                 f"the sizes add up to {sum(s['quantity'] for s in shade.sizes):,}, not "
                                 f"{shade.quantity:,}."})
    order_quantity = sum(line["quantity"] for line in lines)
    if order_quantity + not_split != file_quantity:
        failures.append({"code": "FILE_TOTAL", "message": f"The order lines ({order_quantity:,}) and the units without "
                         f"a size ratio ({not_split:,}) do not add up to the file's {file_quantity:,} units."})

    status = CHECK_FAILED if errors or failures else PASS
    split_styles = {line["style"] for line in lines}
    split_colours = sum(1 for s in with_units if s.ratio for c in s.colours.values() if c.quantity)
    dates = sorted({line["delivery_date"] for line in lines if line["delivery_date"]})
    if lines:
        summary = (f"{len(lines):,} order lines, {_units(order_quantity)}: {len(split_styles)} style(s) "
                   f"({split_colours} colours) split into sizes by the size ratio"
                   + (f"; {len(missing)} style(s) ({_units(not_split)}) without a size ratio" if missing else "")
                   + (f"; delivery date {dates[0]}" if len(dates) == 1 else ""))
    elif with_units:
        summary = (f"No order lines yet: the file has {_units(file_quantity)} in {len(with_units)} style(s) "
                   f"({colours} colours) from '{used.header}', but no sizes")
    else:
        summary = f"No order lines: the file has no units in '{used.header}'"
    message = summary + "." + (f" {len(errors) + len(failures)} error(s), see errors." if errors or failures else
                               f" No errors ({len(warnings)} warning(s)).")
    return {
        "status": status,
        "message": message,
        "file": book.name,
        "orders": lines,
        "totals": {"lines": len(lines), "quantity": order_quantity, "styles": len(split_styles),
                   "delivery_dates": len(dates), "file_quantity": file_quantity},
        "size_ratio": {r.style: r.as_dict() for r in ratios.values()} if given else None,
        "validation": {
            "note": "Each colour's sizes add up to the colour's units; the order lines and the units of styles "
                    "without a size ratio add up to the file's units.",
            "file_quantity": file_quantity, "order_quantity": order_quantity, "not_split_quantity": not_split,
            "failures": failures,
        },
        "errors": [e.to_dict() for e in errors],
        "warnings": [w.to_dict() for w in warnings],
        "styles": [{
            "style": s.style, "product_name": s.product, "quantity": s.quantity,
            "ratio": s.ratio.as_dict() if s.ratio else None,
            "lines": sum(len(c.sizes or []) for c in s.colours.values()),
            "colours": [{"colour": c.colour, "quantity": c.quantity, "attributes": c.attributes, "rows": c.rows,
                         "sizes": c.sizes} for c in s.colours.values()],
        } for s in styles.values()],
        "source": {
            "sheet": table.sheet, "header_row": table.header + 1, "rows": data_rows,
            "quantity_column": _month_info(used),
            "other_quantity_columns": [_month_info(m) for m in table.months[:-1]],
            "export_date": export,
            "attributes": per_attribute,
        },
        "schema_version": SCHEMA_VERSION,
        "tool": f"quince-so {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }


def _month_info(month: MonthColumn) -> dict[str, Any]:
    return {"header": month.header, "column": column_letter(month.index), "month": month.month,
            "quantity": month.quantity}
