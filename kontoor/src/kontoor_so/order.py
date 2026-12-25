"""The sales order of one month tab: a row per style and CRD (from the master file), and the POs that fill their sizes.

The order is kept as its report (JSON): ``styles`` are the rows and ``pos`` the size lines under their PO number. So the
report that was sent last is all that is needed to go on with it (see update.py)."""

from __future__ import annotations

from dataclasses import dataclass, field
from datetime import date
from typing import Any, Iterable, Mapping

from .rules import size_rank, style_key

Key = tuple[str, str]                # (style as it is compared, CRD as 2027-03-11): what a PO is matched on


@dataclass
class SizeLine:
    """A size of a PO: ``delivery_date`` is its CRD (2027-03-11)."""

    style: str
    colour_code: str
    size: str
    size_group: str | None
    delivery_date: str
    quantity: int

    @property
    def key(self) -> Key:
        return style_key(self.style), self.delivery_date

    def to_dict(self) -> dict[str, Any]:
        return {"style": self.style, "colour_code": self.colour_code, "size": self.size, "size_group": self.size_group,
                "delivery_date": self.delivery_date, "quantity": self.quantity}


@dataclass
class PO:
    """A PO of a PO file with its size lines."""

    number: str
    file: str
    lines: list[SizeLine] = field(default_factory=list)

    @property
    def quantity(self) -> int:
        return sum(line.quantity for line in self.lines)

    def crds(self) -> dict[str, set[str]]:
        """style -> its CRDs in this PO."""
        found: dict[str, set[str]] = {}
        for line in self.lines:
            found.setdefault(line.key[0], set()).add(line.delivery_date)
        return found

    def to_dict(self) -> dict[str, Any]:
        return {"po": self.number, "file": self.file, "quantity": self.quantity,
                "lines": [line.to_dict() for line in self.lines]}


@dataclass
class StyleRow:
    """A style and CRD of the master file. ``colour``: the colour typed by hand, None when none was typed."""

    style: str
    master_style: str
    delivery_date: str | None
    master_quantity: int
    program: str | None = None
    colour: str | None = None

    @property
    def key(self) -> Key:
        return style_key(self.style), self.delivery_date or ""


class SalesOrder:
    """The rows of one month tab and the POs that were used so far, by PO number."""

    def __init__(self, rows: Iterable[StyleRow], pos: Iterable[PO] = ()) -> None:
        self.rows = list(rows)
        self.pos: dict[str, PO] = {po.number: po for po in pos}
        # a PO is matched on the style without the "10"; one that writes the master's own style number matches too
        self._rows: dict[Key, StyleRow] = {}
        for row in self.rows:
            self._rows.setdefault(row.key, row)
        for row in self.rows:
            self._rows.setdefault((style_key(row.master_style), row.key[1]), row)

    def row_of(self, line: SizeLine) -> StyleRow | None:
        """The row this size line belongs to: the same style AND the same CRD."""
        return self._rows.get(line.key)

    def dates_of(self, style: str) -> list[str]:
        """The CRDs this order has for a style (for the message of a PO that does not match)."""
        wanted = style_key(style)
        return sorted({key[1] for key in self._rows if key[0] == wanted and key[1]})

    def _filled(self) -> dict[Key, list[tuple[PO, SizeLine]]]:
        filled: dict[Key, list[tuple[PO, SizeLine]]] = {}
        for po in self.pos.values():
            for line in po.lines:
                row = self.row_of(line)
                if row is not None:
                    filled.setdefault(row.key, []).append((po, line))
        return filled

    def lines(self, exceptions: Iterable[str]) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
        """(the order lines, the styles). A row without a PO is one line without a size, with the master quantity; a row
        with POs has a line per size, the sum over all its POs (this total takes the place of the master quantity)."""
        by_hand = {style_key(style) for style in exceptions}
        filled = self._filled()
        orders: list[dict[str, Any]] = []
        styles: list[dict[str, Any]] = []
        for row in self.rows:
            exception = style_key(row.style) in by_hand
            colour = row.colour or (None if exception else row.style)
            sizes: dict[tuple[str | None, str], dict[str, Any]] = {}
            pos: dict[str, None] = {}
            codes: dict[str, None] = {}
            for po, line in filled.get(row.key, ()):
                entry = sizes.setdefault((line.size_group, line.size), {"quantity": 0, "pos": {}})
                entry["quantity"] += line.quantity
                entry["pos"][po.number] = None
                pos[po.number] = None
                if line.colour_code:
                    codes[line.colour_code] = None

            def line_of(size: str | None, group: str | None, numbers: Iterable[str], quantity: int) -> dict[str, Any]:
                return {"po": ", ".join(numbers) or None, "style": row.style, "master_style": row.master_style,
                        "colour": colour, "size": size, "size_group": group, "delivery_date": row.delivery_date,
                        "quantity": quantity}

            if sizes:
                for group, size in sorted(sizes, key=lambda item: size_rank(item[1], item[0])):
                    entry = sizes[(group, size)]
                    orders.append(line_of(size, group, entry["pos"], entry["quantity"]))
            else:
                orders.append(line_of(None, None, (), row.master_quantity))
            quantity = sum(entry["quantity"] for entry in sizes.values()) if sizes else row.master_quantity
            styles.append({"style": row.style, "master_style": row.master_style, "program": row.program,
                           "delivery_date": row.delivery_date, "colour": colour, "needs_colour": exception,
                           "colour_codes": list(codes), "sizes": len(sizes), "pos": list(pos),
                           "master_quantity": row.master_quantity, "quantity": quantity,
                           "difference": quantity - row.master_quantity})
        return orders, styles

    # --- the order from the report that was sent last ------------------------------------------------

    @classmethod
    def from_report(cls, report: Mapping[str, Any]) -> SalesOrder:
        """The sales order of a report of this package (as the portal keeps it: colours and file numbers may have been
        typed since). Raises ValueError when it is not one, or when its order lines are not those of its styles and POs."""
        styles, pos, orders = (report.get(name) for name in ("styles", "pos", "orders"))
        if not (isinstance(styles, list) and isinstance(pos, list) and isinstance(orders, list)):
            raise ValueError("it has no 'styles', 'pos' and 'orders' (the lists of a Kontoor report)")
        colours: dict[Key, str] = {}
        for line in orders:
            if isinstance(line, Mapping) and isinstance(line.get("colour"), str) and line["colour"].strip():
                colours.setdefault((style_key(line.get("style")), str(line.get("delivery_date") or "")),
                                   line["colour"].strip())
        try:
            rows = []
            for item in styles:
                row = StyleRow(_text(item["style"]), _text(item["master_style"]), _iso(item["delivery_date"]),
                               _quantity(item["master_quantity"]), item.get("program"))
                colour = colours.get(row.key)
                # typed by hand: the colour of an exception style, and one that is not the style number
                if colour and (item.get("needs_colour") or style_key(colour) != style_key(row.style)):
                    row.colour = colour
                rows.append(row)
            order = cls(rows, [PO(_text(item["po"]), str(item.get("file") or ""), [
                SizeLine(_text(line["style"]), str(line.get("colour_code") or ""), _text(line["size"]),
                         line.get("size_group") or None, _iso(line["delivery_date"]) or "", _quantity(line["quantity"]))
                for line in item["lines"]]) for item in pos])
            sent = _totals(orders)
        except (KeyError, TypeError, AttributeError, ValueError) as exc:
            raise ValueError(f"its 'styles', 'pos' or 'orders' cannot be read ({type(exc).__name__}: {exc})") from exc
        if sent != _totals(order.lines(())[0]):
            raise ValueError("its 'orders' are not the lines of its 'styles' and 'pos'")
        return order


def _totals(orders: Iterable[Mapping[str, Any]]) -> dict[tuple, int]:
    totals: dict[tuple, int] = {}
    for line in orders:
        key = (style_key(line["style"]), line.get("delivery_date") or "", line.get("size_group") or "",
               line.get("size") or "")
        totals[key] = totals.get(key, 0) + _quantity(line["quantity"])
    return totals


def _text(value: Any) -> str:
    if not isinstance(value, str) or not value.strip():
        raise ValueError(f"{value!r} is no text")
    return value.strip()


def _iso(value: Any) -> str | None:
    return None if value is None else date.fromisoformat(value).isoformat()


def _quantity(value: Any) -> int:
    if isinstance(value, bool) or not isinstance(value, (int, float)) or value != int(value) or value < 0:
        raise ValueError(f"{value!r} is no quantity")
    return int(value)
