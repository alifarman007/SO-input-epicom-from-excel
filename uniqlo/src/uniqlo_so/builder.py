"""Join the two Uniqlo (GU) exports on Order Plan Number and build the JSON-ready report.

Raw Material Order List Report, sheet ``ExcelOut(Color)``: one row per order plan + colour, with the
style (Sample Code), the colour (Color), a colour quantity (Order Qty(pcs)) and the delivery date
(Contracted ETD).
Finished Goods Order List, sheet ``ExcelOut(PO)``: one row per order plan + colour + size, with the
PO quantity of that size (Order Qty(pcs)).

An order line is one FG size row whose order plan + colour is in the RM file: style, colour and
delivery date come from the RM row, size and quantity from the FG row. The RM colour quantity is
only compared with the FG sizes (a difference is a warning). Rows whose Document Status is Cancel
are skipped in both files.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime, timezone
from typing import Any

from ._version import __version__
from .errors import InputFileError
from .excel import (HEADER_SEARCH_ROWS, Source, Workbook, cell, column_letter, find_header, is_blank,
                    is_date_value, open_workbook, parse_date, parse_quantity, text)

SCHEMA_VERSION = "1"
PASS, CHECK_FAILED = "PASS", "CHECK FAILED"
RM, FG = "raw_material", "finished_goods"
RM_SHEET, FG_SHEET = "ExcelOut(Color)", "ExcelOut(PO)"
RM_WHAT, FG_WHAT = "Raw Material Order List Report", "Finished Goods Order List"

# field: header aliases in header_key form (preferred first)
RM_FIELDS = {
    "opn": ("orderplannumber",), "style": ("samplecode",), "colour": ("color", "colour"),
    "quantity": ("orderqtypcs", "orderqty"), "etd": ("contractedetd",), "status": ("documentstatus",),
    "colour_code": ("colorcode", "colourcode"), "order_no": ("orderno",), "business_unit": ("businessunit",),
    "item_code": ("itemcode",), "item": ("item",),
}
RM_REQUIRED = ("opn", "style", "colour", "quantity", "etd", "status")
FG_FIELDS = {
    "opn": ("orderplannumber",), "colour": ("color", "colour"), "size": ("size",),
    "quantity": ("orderqtypcs", "orderqty"), "status": ("documentstatus",),
    "colour_code": ("colorcode", "colourcode"), "size_code": ("sizecode",), "style": ("samplecode",),
    "etd": ("contractedetd",), "order_no": ("orderno",), "answered": ("answeredstatus",),
    "business_unit": ("businessunit",),
}
FG_REQUIRED = ("opn", "colour", "size", "quantity", "status")
LABELS = {
    "opn": "Order Plan Number", "style": "Sample Code", "colour": "Color", "quantity": "Order Qty(pcs)",
    "etd": "Contracted ETD", "status": "Document Status", "size": "Size",
}
SIZE_ORDER = ("XXS", "XS", "S", "M", "L", "XL", "XXL", "3XL", "4XL", "5XL")


@dataclass
class Issue:
    code: str
    message: str
    file: str | None = None
    sheet: str | None = None
    row: int | None = None
    cell: str | None = None
    order_plan_number: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return {"code": self.code, "file": self.file, "sheet": self.sheet, "row": self.row, "cell": self.cell,
                "order_plan_number": self.order_plan_number, "message": self.message}


@dataclass
class Table:
    role: str                              # RM or FG
    book: str                              # file name
    sheet: str
    header_row: int                        # Excel row number
    columns: dict[str, int]                # field -> column index
    other_etd: list[int]                   # RM: the other "Contracted ETD" columns (order-info section)
    rows: list[tuple[int, list[Any]]]      # (Excel row number, cells) of the data rows
    cancelled: int = 0

    def at(self, row: list[Any], name: str) -> Any:
        return cell(row, self.columns.get(name))

    def ref(self, name: str, excel_row: int) -> str | None:
        column = self.columns.get(name)
        return f"{column_letter(column)}{excel_row}" if column is not None else None


@dataclass
class ColourOrder:
    """An order plan + colour of the RM file (several active rows are added up)."""

    rows: list[int]
    opn: str
    style: str
    colour: str
    colour_code: str
    quantity: int | None                   # None when a row's quantity cannot be read
    etd: date | None
    order_nos: list[str]
    business_unit: str
    item_code: str
    item: str


@dataclass
class SizeOrder:
    """An order plan + colour + size of the FG file (several active rows are added up)."""

    rows: list[int]
    opn: str
    colour: str
    colour_code: str
    size: str
    size_code: str
    quantity: int
    style: str
    etd: date | None
    order_no: str
    answered: str
    business_unit: str


@dataclass
class Plan:
    """What the FG file says about one order plan."""

    opn: str
    colours: dict[str, dict[str, SizeOrder]] = field(default_factory=dict)   # colour key -> size -> order
    order_nos: list[str] = field(default_factory=list)


def extract_orders(raw_material: Source, finished_goods: Source, *, raw_material_name: str | None = None,
                   finished_goods_name: str | None = None) -> dict[str, Any]:
    """Read the Raw Material Order List Report and the Finished Goods Order List (each a path, bytes or
    binary file) and return the report.

    The names are the file names shown in the report (useful for uploaded bytes). Files given the
    other way round are recognised by their sheets and swapped (warning FILES_SWAPPED).
    Raises :class:`uniqlo_so.InputFileError` when a file cannot be read or is not the expected
    export; every other problem is reported inside the result (``status`` is then "CHECK FAILED").
    """
    rm = open_workbook(raw_material, name=raw_material_name)
    try:
        fg = open_workbook(finished_goods, name=finished_goods_name)
    except BaseException:
        rm.close()
        raise
    try:
        return build_report(rm, fg)
    finally:
        rm.close()
        fg.close()


# --- reading ------------------------------------------------------------------------------------

def _is_cancelled(status: str) -> bool:
    return status.casefold().startswith("cancel")


def _colour_key(colour: str) -> str:
    return " ".join(colour.split()).casefold()


def _not_this_file(book: Workbook, sheet: str, what: str) -> InputFileError:
    shown = ", ".join(f"'{s}'" for s in book.sheet_names[:10]) or "none"
    return InputFileError(f"'{book.name}' has no '{sheet}' sheet, so it is not the {what} (its sheets: {shown}).")


def _read_table(book: Workbook, role: str) -> Table:
    wanted, fields, required, what = ((RM_SHEET, RM_FIELDS, RM_REQUIRED, RM_WHAT) if role == RM else
                                      (FG_SHEET, FG_FIELDS, FG_REQUIRED, FG_WHAT))
    sheet = book.find_sheet(wanted)
    if sheet is None:
        raise _not_this_file(book, wanted, what)
    rows = book.read(sheet)
    header, found, best = find_header(rows, fields, required)
    if header is None:
        missing = ", ".join(f"'{LABELS[f]}'" for f in required if f not in found)
        raise InputFileError(f"'{book.name}', sheet '{sheet}': no header row with the column(s) {missing} in the "
                             f"first {HEADER_SEARCH_ROWS} rows (closest: row {best + 1}). Is this the {what}?")
    # a header that occurs twice: Contracted ETD of the RM file is in the order-info section and in the
    # "Color Order Detail" section; the detail one (the last) is used, the other is only compared
    columns = {f: (cols[-1] if f == "etd" else cols[0]) for f, cols in found.items()}
    other_etd = found.get("etd", [])[:-1]
    keys = [columns[f] for f in required if f != "status"]
    data = [(r + 1, rows[r]) for r in range(header + 1, len(rows))
            if not all(is_blank(cell(rows[r], c)) for c in keys)]
    return Table(role, book.name, sheet, header + 1, columns, other_etd, data)


def _missing(table: Table, row: list[Any], excel_row: int, fields: tuple[str, ...], what: str,
             errors: list[Issue]) -> bool:
    """MISSING_VALUE when one of ``fields`` is empty on an active row; True if so (the row is skipped)."""
    empty = [f for f in fields if is_blank(table.at(row, f))]
    if empty:
        opn = text(table.at(row, "opn")) or None
        errors.append(Issue("MISSING_VALUE", f"Row {excel_row}: no {' / '.join(LABELS[f] for f in empty)}; "
                            f"the row is not used ({what}).", table.role, table.sheet, excel_row,
                            table.ref(empty[0], excel_row), opn))
    return bool(empty)


def _parse_rm(table: Table, errors: list[Issue], warnings: list[Issue]) -> dict[tuple[str, str], ColourOrder]:
    orders: dict[tuple[str, str], ColourOrder] = {}
    for excel_row, row in table.rows:
        if _is_cancelled(text(table.at(row, "status"))):
            table.cancelled += 1
            continue
        if _missing(table, row, excel_row, ("opn", "style", "colour"), "no style or colour for the order plan",
                    errors):
            continue
        opn, style, colour = text(table.at(row, "opn")), text(table.at(row, "style")), text(table.at(row, "colour"))
        try:
            quantity: int | None = parse_quantity(table.at(row, "quantity"))
        except ValueError:
            quantity = None
            errors.append(Issue("INVALID_NUMBER", f"Row {excel_row}: Order Qty(pcs) {table.at(row, 'quantity')!r} "
                                "is not a whole number of pieces; the colour quantity check is skipped.",
                                RM, table.sheet, excel_row, table.ref("quantity", excel_row), opn))
        raw_etd = table.at(row, "etd")
        etd = parse_date(raw_etd)
        if etd is None:
            errors.append(Issue("MISSING_DELIVERY_DATE" if is_blank(raw_etd) else "INVALID_DATE",
                                f"Row {excel_row}: Contracted ETD {raw_etd!r} is not a date; the order plan's lines "
                                "have no delivery date.", RM, table.sheet, excel_row, table.ref("etd", excel_row), opn))
        for column in table.other_etd:
            other = parse_date(cell(row, column))
            if other is not None and etd is not None and other != etd:
                warnings.append(Issue("ETD_COLUMNS_DIFFER", f"Row {excel_row}: the two Contracted ETD columns differ "
                                      f"({other.isoformat()} in {column_letter(column)}, {etd.isoformat()} in the "
                                      "Color Order Detail section); the detail one is used.", RM, table.sheet,
                                      excel_row, table.ref("etd", excel_row), opn))
        key = (opn, _colour_key(colour))
        order_no = text(table.at(row, "order_no"))
        known = orders.get(key)
        if known is None:
            orders[key] = ColourOrder([excel_row], opn, style, colour, text(table.at(row, "colour_code")), quantity,
                                      etd, [order_no] if order_no else [], text(table.at(row, "business_unit")),
                                      text(table.at(row, "item_code")), text(table.at(row, "item")))
            continue
        # the same order plan + colour on another active row
        if known.style != style or known.etd != etd:
            errors.append(Issue("CONFLICTING_COLOUR_ORDERS", f"Order plan {opn} colour {colour} is on active rows "
                                f"{', '.join(map(str, known.rows))} and {excel_row} with a different Sample Code or "
                                f"Contracted ETD; row {known.rows[0]} is used.", RM, table.sheet, excel_row,
                                None, opn))
        else:
            warnings.append(Issue("SEVERAL_COLOUR_ORDERS", f"Order plan {opn} colour {colour} is on active rows "
                                  f"{', '.join(map(str, known.rows))} and {excel_row}; their Order Qty(pcs) are added "
                                  "up for the quantity check.", RM, table.sheet, excel_row, None, opn))
        known.rows.append(excel_row)
        known.quantity = None if None in (known.quantity, quantity) else known.quantity + quantity
        if order_no and order_no not in known.order_nos:
            known.order_nos.append(order_no)
    return orders


def _parse_fg(table: Table, errors: list[Issue]) -> dict[str, Plan]:
    plans: dict[str, Plan] = {}
    for excel_row, row in table.rows:
        if _is_cancelled(text(table.at(row, "status"))):
            table.cancelled += 1
            continue
        if _missing(table, row, excel_row, ("opn", "colour", "size"), "its quantity is not in the output", errors):
            continue
        opn, colour = text(table.at(row, "opn")), text(table.at(row, "colour"))
        raw_size = table.at(row, "size")
        if is_date_value(raw_size):
            errors.append(Issue("INVALID_SIZE", f"Row {excel_row}: Size {text(raw_size)!r} is a date (Excel changed "
                                "it); the row is not used.", FG, table.sheet, excel_row, table.ref("size", excel_row),
                                opn))
            continue
        try:
            quantity = parse_quantity(table.at(row, "quantity"))
        except ValueError:
            errors.append(Issue("INVALID_NUMBER", f"Row {excel_row}: Order Qty(pcs) {table.at(row, 'quantity')!r} is "
                                "not a whole number of pieces; the row is not used.", FG, table.sheet, excel_row,
                                table.ref("quantity", excel_row), opn))
            continue
        size, order_no = text(raw_size), text(table.at(row, "order_no"))
        plan = plans.setdefault(opn, Plan(opn))
        if order_no and order_no not in plan.order_nos:
            plan.order_nos.append(order_no)
        sizes = plan.colours.setdefault(_colour_key(colour), {})
        known = sizes.get(size)
        if known is not None:
            errors.append(Issue("DUPLICATE_SIZE_ROW", f"Order plan {opn} {colour} size {size} is on active rows "
                                f"{', '.join(map(str, known.rows))} and {excel_row}; their quantities are added up "
                                "- check that one is not a copy.", FG, table.sheet, excel_row, None, opn))
            known.rows.append(excel_row)
            known.quantity += quantity
            continue
        sizes[size] = SizeOrder([excel_row], opn, colour, text(table.at(row, "colour_code")), size,
                                text(table.at(row, "size_code")), quantity, text(table.at(row, "style")),
                                parse_date(table.at(row, "etd")), order_no, text(table.at(row, "answered")),
                                text(table.at(row, "business_unit")))
    return plans


# --- joining ------------------------------------------------------------------------------------

def _size_rank(order: SizeOrder) -> tuple[int, int, str]:
    if order.size_code.isdigit():
        return 0, int(order.size_code), order.size
    if order.size.upper() in SIZE_ORDER:
        return 1, SIZE_ORDER.index(order.size.upper()), order.size
    return 2, 0, order.size


def _colour_rank(code: str, colour: str) -> tuple[int, int, str]:
    return (0, int(code), colour) if code.isdigit() else (1, 0, colour)


def _iso(value: date | None) -> str | None:
    return value.isoformat() if value else None


def _date_rank(value: str | None) -> str:
    return value or "9999-99-99"


def _pcs(value: int | None) -> str:
    return "?" if value is None else f"{value:,}"


def build_report(rm_book: Workbook, fg_book: Workbook) -> dict[str, Any]:
    errors: list[Issue] = []
    warnings: list[Issue] = []
    if (rm_book.find_sheet(RM_SHEET) is None and fg_book.find_sheet(FG_SHEET) is None
            and rm_book.find_sheet(FG_SHEET) is not None and fg_book.find_sheet(RM_SHEET) is not None):
        rm_book, fg_book = fg_book, rm_book
        warnings.append(Issue("FILES_SWAPPED", f"The files were given the other way round: '{rm_book.name}' is read "
                              f"as the {RM_WHAT} and '{fg_book.name}' as the {FG_WHAT}."))
    rm_table, fg_table = _read_table(rm_book, RM), _read_table(fg_book, FG)
    colour_orders = _parse_rm(rm_table, errors, warnings)
    plans = _parse_fg(fg_table, errors)

    rm_plans: dict[str, list[ColourOrder]] = defaultdict(list)     # in RM row order
    for order in colour_orders.values():
        rm_plans[order.opn].append(order)

    ranked_lines: list[tuple[tuple[Any, ...], dict[str, Any]]] = []
    plans_out: list[dict[str, Any]] = []
    no_fg_po: list[dict[str, Any]] = []
    compared = same = 0
    etd_differs = 0
    for opn, rm_colours in rm_plans.items():
        plan = plans.get(opn)
        first = rm_colours[0]
        if plan is None:
            no_fg_po.append({
                "order_plan_number": opn, "style": first.style, "business_unit": first.business_unit,
                "delivery_date": _iso(first.etd), "rm_order_nos": sorted({n for o in rm_colours for n in o.order_nos}),
                "rm_quantity": None if any(o.quantity is None for o in rm_colours) else
                sum(o.quantity for o in rm_colours),
                "colours": [{"colour": o.colour, "rm_quantity": o.quantity} for o in rm_colours],
            })
            continue
        colours_out: list[dict[str, Any]] = []
        qty_notes: list[str] = []
        for order in sorted(rm_colours, key=lambda o: _colour_rank(o.colour_code, o.colour)):
            sizes = plan.colours.get(_colour_key(order.colour))
            if sizes is None:
                po = f" {', '.join(plan.order_nos)}" if plan.order_nos else ""
                warnings.append(Issue("COLOUR_NOT_IN_FG", f"Order plan {opn} ({order.style}): colour {order.colour} "
                                      f"(RM {_pcs(order.quantity)} pcs) is not on the FG PO{po}; it has no order "
                                      "lines.", RM, rm_table.sheet, order.rows[0], None, opn))
                colours_out.append({"colour": order.colour, "colour_code": order.colour_code, "quantity": 0,
                                    "rm_quantity": order.quantity, "difference": None if order.quantity is None
                                    else -order.quantity, "sizes": []})
                compared += 1
                qty_notes.append(f"{order.colour} RM {_pcs(order.quantity)} / FG 0")
                continue
            ranked = sorted(sizes.values(), key=_size_rank)
            fg_total = sum(s.quantity for s in ranked)
            for size in ranked:
                if size.quantity > 0:
                    line = {"order_plan_number": opn, "style": order.style, "colour": order.colour,
                            "size": size.size, "delivery_date": _iso(order.etd), "quantity": size.quantity}
                    ranked_lines.append(((_date_rank(line["delivery_date"]), order.style, opn,
                                          _colour_rank(order.colour_code, order.colour), _size_rank(size)), line))
            codes = {s.colour_code for s in ranked if s.colour_code}
            if order.colour_code and codes and codes != {order.colour_code}:
                warnings.append(Issue("COLOUR_CODE_DIFFERS", f"Order plan {opn} colour {order.colour}: Color Code "
                                      f"{order.colour_code} in the RM file, {', '.join(sorted(codes))} in the FG file.",
                                      FG, fg_table.sheet, ranked[0].rows[0], None, opn))
            compared += 1
            if order.quantity is not None and order.quantity == fg_total:
                same += 1
            elif order.quantity is not None:
                qty_notes.append(f"{order.colour} RM {order.quantity:,} / FG {fg_total:,} "
                                 f"({fg_total - order.quantity:+,})")
            colours_out.append({"colour": order.colour, "colour_code": order.colour_code, "quantity": fg_total,
                                "rm_quantity": order.quantity, "difference": None if order.quantity is None else
                                fg_total - order.quantity,
                                "sizes": [{"size": s.size, "quantity": s.quantity} for s in ranked]})
        rm_keys = {_colour_key(o.colour) for o in rm_colours}
        for key, sizes in plan.colours.items():
            if key not in rm_keys:
                some = next(iter(sizes.values()))
                total = sum(s.quantity for s in sizes.values())
                errors.append(Issue("COLOUR_NOT_IN_RM", f"Order plan {opn}: colour {some.colour} of the FG PO "
                                    f"({total:,} pcs in {len(sizes)} sizes) is not in the RM file, so it has no style "
                                    "and delivery date; it is not in the output.", FG, fg_table.sheet, some.rows[0],
                                    None, opn))
        fg_rows = [s for sizes in plan.colours.values() for s in sizes.values()]
        if qty_notes:
            warnings.append(Issue("QTY_DIFFERS", f"Order plan {opn} ({first.style}): FG PO quantity differs from the RM "
                                  f"colour quantity - {'; '.join(qty_notes)}. The FG quantities are used.",
                                  None, None, None, None, opn))
        rm_etds = sorted({o.etd for o in rm_colours if o.etd})
        fg_etds = sorted({s.etd for s in fg_rows if s.etd})
        if rm_etds and fg_etds and rm_etds != fg_etds:
            etd_differs += 1
            warnings.append(Issue("ETD_DIFFERS", f"Order plan {opn} ({first.style}): Contracted ETD "
                                  f"{', '.join(d.isoformat() for d in rm_etds)} in the RM file is used; the FG PO "
                                  f"{', '.join(plan.order_nos)} has {', '.join(d.isoformat() for d in fg_etds)}.",
                                  None, None, None, None, opn))
        rm_styles = {o.style for o in rm_colours}
        fg_styles = {s.style for s in fg_rows if s.style}
        if fg_styles and fg_styles != rm_styles:
            warnings.append(Issue("STYLE_DIFFERS", f"Order plan {opn}: Sample Code {', '.join(sorted(rm_styles))} in "
                                  f"the RM file is used; the FG PO has {', '.join(sorted(fg_styles))}.",
                                  None, None, None, None, opn))
        not_answered = sorted({s.order_no for s in fg_rows if s.answered.casefold() == "not answered"})
        if not_answered:
            warnings.append(Issue("PO_NOT_ANSWERED", f"Order plan {opn} ({first.style}): FG PO "
                                  f"{', '.join(not_answered)} is 'Not Answered' (not accepted yet); its lines are "
                                  "included.", FG, fg_table.sheet, None, None, opn))
        plans_out.append({
            "order_plan_number": opn, "style": first.style, "item_code": first.item_code, "item": first.item,
            "business_unit": first.business_unit, "delivery_date": _iso(first.etd),
            "fg_delivery_dates": [d.isoformat() for d in fg_etds],
            "rm_order_nos": sorted({n for o in rm_colours for n in o.order_nos}), "fg_order_nos": plan.order_nos,
            "lines": sum(1 for c in colours_out for s in c["sizes"] if s["quantity"] > 0),
            "quantity": sum(c["quantity"] for c in colours_out),
            "rm_quantity": None if any(o.quantity is None for o in rm_colours) else sum(o.quantity for o in rm_colours),
            "colours": colours_out,
        })

    not_in_rm: list[dict[str, Any]] = []
    for opn, plan in plans.items():
        if opn in rm_plans:
            continue
        fg_rows = [s for sizes in plan.colours.values() for s in sizes.values()]
        not_in_rm.append({
            "order_plan_number": opn, "style": ", ".join(sorted({s.style for s in fg_rows if s.style})),
            "business_unit": fg_rows[0].business_unit,
            "fg_delivery_dates": sorted({s.etd.isoformat() for s in fg_rows if s.etd}),
            "fg_order_nos": plan.order_nos, "fg_quantity": sum(s.quantity for s in fg_rows),
            "colours": [{"colour": next(iter(sizes.values())).colour,
                         "fg_quantity": sum(s.quantity for s in sizes.values())} for sizes in plan.colours.values()],
        })
    if no_fg_po:
        total = sum(p["rm_quantity"] or 0 for p in no_fg_po)
        warnings.append(Issue("NO_FG_PO", f"{len(no_fg_po)} order plan(s) of the RM file ({total:,} pcs) are not in the "
                              "FG file, so their sizes are unknown and they are not in the output: "
                              f"{', '.join(p['order_plan_number'] for p in no_fg_po)}. See unmatched.no_fg_po.",
                              RM, rm_table.sheet))
    if not_in_rm:
        total = sum(p["fg_quantity"] for p in not_in_rm)
        warnings.append(Issue("NOT_IN_RM", f"{len(not_in_rm)} order plan(s) of the FG file ({total:,} pcs) are not in "
                              "the RM file, so they have no RM style / delivery date and are not in the output: "
                              f"{', '.join(p['order_plan_number'] for p in not_in_rm)}. See unmatched.not_in_rm.",
                              FG, fg_table.sheet))

    lines = [line for _, line in sorted(ranked_lines, key=lambda item: item[0])]
    plans_out.sort(key=lambda p: (_date_rank(p["delivery_date"]), p["style"], p["order_plan_number"]))
    no_fg_po.sort(key=lambda p: (_date_rank(p["delivery_date"]), p["style"], p["order_plan_number"]))
    not_in_rm.sort(key=lambda p: (_date_rank(p["fg_delivery_dates"][0] if p["fg_delivery_dates"] else None),
                                  p["style"], p["order_plan_number"]))

    total = sum(l["quantity"] for l in lines)
    dates = sorted({l["delivery_date"] for l in lines if l["delivery_date"]})
    styles = {l["style"] for l in lines}
    status = CHECK_FAILED if errors else PASS
    summary = (f"{len(lines):,} order lines, {total:,} units from {len(plans_out)} order plan(s), {len(styles)} "
               f"style(s), {len(dates)} delivery date(s)" + (f" ({dates[0]} to {dates[-1]})" if len(dates) > 1 else
                                                              f" ({dates[0]})" if dates else ""))
    left_out = []
    if no_fg_po:
        left_out.append(f"{len(no_fg_po)} RM order plan(s) without a FG PO")
    if not_in_rm:
        left_out.append(f"{len(not_in_rm)} FG order plan(s) not in the RM file")
    message = summary + (f". Not in the output: {' and '.join(left_out)}" if left_out else "") + "."
    message += (f" {len(errors)} error(s), see errors." if errors else
                f" No errors ({len(warnings)} warning(s)).")
    rm_total = sum(c["rm_quantity"] for p in plans_out for c in p["colours"] if c["rm_quantity"] is not None)
    return {
        "status": status,
        "message": message,
        "file": f"{rm_book.name} + {fg_book.name}",
        "files": {RM: rm_book.name, FG: fg_book.name},
        "orders": lines,
        "totals": {"lines": len(lines), "quantity": total, "order_plans": len(plans_out), "styles": len(styles),
                   "delivery_dates": len(dates)},
        "comparison": {
            "note": "Matched order plans: RM colour quantity and Contracted ETD against the FG PO. The order lines "
                    "use the FG quantities and the RM delivery dates; differences are warnings.",
            "colours": compared, "same_quantity": same, "different_quantity": compared - same,
            "rm_quantity": rm_total, "fg_quantity": sum(p["quantity"] for p in plans_out),
            "order_plans_with_other_etd": etd_differs,
        },
        "errors": [e.to_dict() for e in errors],
        "warnings": [w.to_dict() for w in warnings],
        "order_plans": plans_out,
        "unmatched": {"no_fg_po": no_fg_po, "not_in_rm": not_in_rm},
        "sources": {
            table.role: {"file": table.book, "sheet": table.sheet, "header_row": table.header_row,
                         "rows": len(table.rows), "cancelled_rows": table.cancelled}
            for table in (rm_table, fg_table)
        },
        "schema_version": SCHEMA_VERSION,
        "tool": f"uniqlo-so {__version__}",
        "generated_at": datetime.now(timezone.utc).isoformat(timespec="seconds"),
    }
