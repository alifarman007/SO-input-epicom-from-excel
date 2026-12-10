"""Initial Set packs -> in-store dates, and REPL lines, as lots of identical packs.

Initial Set: the Store List gives, per cluster, how many packs of each pack the stores receive;
the Store Summary gives, per cluster / item / in-store date, the Total Qty. Whole packs are given
to dates so that every date's Total Qty is met exactly (a pack is never split; which store gets
which date does not matter, the output is not per store). What cannot be matched is kept, without
a delivery date, and reported as an error.

A pack is matched to its Store Summary item by its lines' Supplier Stock and Color. A pack that also
holds the plus sizes of the item (HQ272801A + HQ272801AP) belongs to that one item.

REPL: every line keeps its table's REPL Date.
"""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from typing import Iterable

from .aex import PACK_IS_SHEET, STORE_LIST, STORE_SUMMARY, Extraction, Issue, IsTable, text

SOLVER_NODE_LIMIT = 50_000

SizeKey = tuple[str, str, str, str]   # style, description, colour, size
ItemKey = tuple[str, str]             # style, colour


@dataclass
class Lot:
    """``count`` identical packs on one in-store date; ``sizes`` = units of each size in one pack."""

    source: str                # STORE_IS | STORE_REPL | ONLINE_REPL
    in_store: str | None       # None: no date could be given
    count: int
    sizes: dict[SizeKey, int]


def clean(value) -> str:
    return " ".join(str(value or "").split()).upper()


def summary_item(item: ItemKey, known: Iterable[ItemKey]) -> ItemKey:
    """The Summary item a line belongs to: itself, or the item of the same colour whose style starts
    the line's style (HQ272801AP, the plus sizes, belongs to HQ272801A). Unknown: the line itself."""
    known = set(known)
    if item in known:
        return item
    style, colour = item
    matches = [k for k in known if k[1] == colour and k[0] and style.startswith(k[0])]
    return max(matches, key=lambda k: len(k[0])) if matches else item


# --- whole packs -> dates --------------------------------------------------------------------

def _candidates(total: int, is_qty: float, packs: list[str], qty: dict[str, int], remaining: dict[str, int],
                previous: set[str]) -> list[dict[str, int]]:
    """Whole-pack combinations (1 or 2 pack types) that give exactly ``total`` units, best first."""
    options: list[dict[str, int]] = []
    for pack in packs:
        q = qty[pack]
        if remaining[pack] and total % q == 0 and total // q <= remaining[pack]:
            options.append({pack: total // q})
    for i, first in enumerate(packs):
        for second in packs[i + 1:]:
            q1, q2 = qty[first], qty[second]
            if not remaining[first] or not remaining[second]:
                continue
            for x1 in range(1, min(remaining[first], total // q1) + 1):
                rest = total - x1 * q1
                if rest > 0 and rest % q2 == 0 and rest // q2 <= remaining[second]:
                    options.append({first: x1, second: rest // q2})

    def score(option: dict[str, int]) -> tuple:
        exhausts = sum(1 for p, n in option.items() if n == remaining[p])
        is_match = sum(1 for p in option if abs(qty[p] - is_qty) < 1e-9)
        continuity = sum(1 for p in option if p in previous)
        return (len(option), -is_match, -exhausts, -continuity, tuple(packs.index(p) for p in option))

    options.sort(key=score)
    return options


def _solve_dates(demand: list[tuple[str, int, float]], supply: dict[str, int], qty: dict[str, int],
                 packs: list[str]) -> list[dict[str, int]] | None:
    """One {pack: count} per date that meets every date exactly and uses every pack, or None."""
    nodes = 0

    def dfs(index: int, remaining: dict[str, int], previous: set[str]) -> list[dict[str, int]] | None:
        nonlocal nodes
        nodes += 1
        if nodes > SOLVER_NODE_LIMIT:
            return None
        if index == len(demand):
            return [] if not any(remaining.values()) else None
        _, total, is_qty = demand[index]
        if sum(remaining[p] * qty[p] for p in packs) != sum(t for _, t, _ in demand[index:]):
            return None
        for option in _candidates(total, is_qty, packs, qty, remaining, previous):
            after = dict(remaining)
            for pack, count in option.items():
                after[pack] -= count
            tail = dfs(index + 1, after, set(option))
            if tail is not None:
                return [option] + tail
        return None

    return dfs(0, dict(supply), set())


# --- Initial Set -----------------------------------------------------------------------------

def initial_set_lots(ex: Extraction, errors: list[Issue], warnings: list[Issue]) -> list[Lot]:
    tables: dict[str, IsTable] = {}
    for t in ex.is_tables:
        name = clean(t.pack_name)
        if not name:
            errors.append(Issue("NO_PACK_NAME", f"Pack Details - IS row {t.row}: a pack table without a Pack Name; no "
                                "store can receive it, so its units are not in the orders.", PACK_IS_SHEET, t.total_units))
        elif name in tables:
            errors.append(Issue("DUPLICATE_PACK", f"Pack {t.pack_name} is on Pack Details - IS twice (rows "
                                f"{tables[name].row} and {t.row}); only the first was used.", PACK_IS_SHEET, t.total_units))
        else:
            tables[name] = t

    sizes: dict[str, dict[SizeKey, int]] = {}   # pack -> units of each size in one pack
    for name, t in tables.items():
        per_pack: dict[SizeKey, int] = defaultdict(int)
        for line in t.lines:
            if not line.ratio:
                continue
            if not (line.style and line.colour and line.size) or line.ratio < 0:
                errors.append(Issue("MISSING_VALUE", f"Pack {t.pack_name}, Pack Details - IS row {line.row}: Ratio "
                                    f"{line.ratio} without a Supplier Stock, Color or Size (or a negative Ratio); the "
                                    "line is not in the orders.", PACK_IS_SHEET))
                continue
            per_pack[(clean(line.style), clean(line.description), clean(line.colour), clean(line.size))] += line.ratio
        if not per_pack:
            errors.append(Issue("NO_SIZES", f"Pack {t.pack_name} (Pack Details - IS row {t.row}) has no size line "
                                "with a Ratio; it gives no units.", PACK_IS_SHEET))
        sizes[name] = dict(per_pack)

    known = ({(clean(i.style), clean(i.colour)) for i in ex.items}
             | {(clean(p.style), clean(p.colour)) for p in ex.cluster_plans})
    item_of: dict[str, ItemKey | None] = {}
    for name, per_pack in sizes.items():
        items = {summary_item((style, colour), known) for style, _, colour, _ in per_pack}
        item_of[name] = next(iter(items)) if len(items) == 1 else None

    supply: dict[str, dict[str, int]] = defaultdict(lambda: defaultdict(int))   # cluster -> pack -> packs
    unknown: dict[str, list[int]] = defaultdict(lambda: [0, 0])                 # pack -> [stores, packs]
    for store in ex.store_list:
        for pack, count in store.packs.items():
            if clean(pack) in tables:
                supply[clean(store.cluster)][clean(pack)] += count
            else:
                unknown[pack][0] += 1
                unknown[pack][1] += count
    for pack, (stores, count) in unknown.items():
        errors.append(Issue("UNKNOWN_PACK", f"Store List: {count:,} packs of '{pack}' ({stores:,} stores) are not on "
                            "Pack Details - IS; they are not in the orders.", STORE_LIST))

    plans: dict[tuple[str, ItemKey], list] = defaultdict(list)
    for p in ex.cluster_plans:
        plans[(clean(p.cluster), (clean(p.style), clean(p.colour)))].append(p)

    lots: list[Lot] = []
    mixed: dict[str, int] = defaultdict(int)
    planned: set[tuple[str, ItemKey]] = set()

    def add(day: str | None, name: str, count: int) -> None:
        if count and sizes[name]:
            lots.append(Lot("STORE_IS", day, count, sizes[name]))

    for cluster, packs in supply.items():
        by_item: dict[ItemKey, list[str]] = defaultdict(list)
        for name in sorted(packs, key=lambda n: tables[n].index):
            if not sizes[name]:
                continue
            if item_of[name] is None:
                mixed[name] += packs[name]
                add(None, name, packs[name])
            else:
                by_item[item_of[name]].append(name)

        for item, names in by_item.items():
            planned.add((cluster, item))
            qty = {n: sum(sizes[n].values()) for n in names}
            have = {n: packs[n] for n in names}
            supply_units = sum(have[n] * qty[n] for n in names)
            demand = [(p.in_store, p.total_qty, p.is_qty) for p in sorted(plans.get((cluster, item), []),
                                                                         key=lambda p: p.in_store)]
            demand_units = sum(total for _, total, _ in demand)
            what = f"{item[0]} / {item[1]} in {cluster}"
            solution, problem = None, None
            if not demand:
                problem = Issue("NO_PLAN", f"{what}: {supply_units:,} units from the Store List, but the Store "
                                "Summary has no in-store date plan for it; output without a delivery date.",
                                STORE_SUMMARY, supply_units)
            elif demand_units != supply_units:
                problem = Issue("PLAN_MISMATCH", f"{what}: the Store Summary plans {demand_units:,} units, the Store "
                                f"List packs give {supply_units:,}; output without a delivery date.",
                                STORE_SUMMARY, supply_units)
            else:
                solution = _solve_dates(demand, have, qty, names)
                if solution is None:
                    plan = ", ".join(f"{day} {total:,}" for day, total, _ in demand)
                    problem = Issue("NOT_ASSIGNABLE", f"{what}: {supply_units:,} units cannot be split into whole "
                                    f"packs per in-store date ({plan}); output without a delivery date.",
                                    STORE_SUMMARY, supply_units)
            if problem is not None:
                errors.append(problem)
                for n in names:
                    add(None, n, have[n])
                continue
            used: dict[str, set[str]] = defaultdict(set)
            for (day, _, _), option in zip(demand, solution):
                for n, count in option.items():
                    add(day, n, count)
                    used[n].add(day)
            for i, a in enumerate(names):          # same pack qty, other size ratios, other dates
                for b in names[i + 1:]:
                    if qty[a] == qty[b] and sizes[a] != sizes[b] and used[a] != used[b]:
                        warnings.append(Issue("ESTIMATED_SIZE_SPLIT", f"{what}: packs {tables[a].pack_name} and "
                                              f"{tables[b].pack_name} have the same Pack Qty but other size ratios; "
                                              f"their split over {', '.join(sorted(used[a] | used[b]))} is an "
                                              "estimate.", STORE_SUMMARY))

    for name, count in mixed.items():
        units = count * sum(sizes[name].values())
        items = sorted({f"{style} / {colour}" for style, _, colour, _ in sizes[name]})
        errors.append(Issue("MIXED_PACK", f"Pack {tables[name].pack_name} holds several Store Summary items "
                            f"({', '.join(items)}), so it cannot be matched to an in-store date plan; {count:,} packs "
                            f"({units:,} units) output without a delivery date.", PACK_IS_SHEET, units))
    for (cluster, (style, colour)), cluster_plans in plans.items():
        if (cluster, (style, colour)) not in planned:
            units = sum(p.total_qty for p in cluster_plans)
            errors.append(Issue("PLAN_WITHOUT_PACKS", f"{style} / {colour} in {cluster}: the Store Summary plans "
                                f"{units:,} units, but the Store List gives that cluster no pack of it; these units "
                                "are not in the orders.", STORE_SUMMARY, units))
    return lots


# --- REPL ------------------------------------------------------------------------------------

def repl_lots(ex: Extraction, errors: list[Issue]) -> list[Lot]:
    lots: list[Lot] = []
    for t in ex.repl_tables:
        if not t.repl_date:
            errors.append(Issue("MISSING_REPL_DATE", f"{t.sheet} row {t.row}: REPL Date {text(t.raw_date)!r} is not a "
                                f"date; its {t.quantity:,} units are output without a delivery date.", t.sheet, t.quantity))
        for line in t.lines:
            quantity = line.repl_qty or 0
            if quantity == 0:
                continue
            if quantity < 0 or not (line.colour and line.size):
                errors.append(Issue("MISSING_VALUE", f"{t.sheet} row {line.row}: {line.style} has Repl Quantity "
                                    f"{quantity:,} but no Color or Size (or a negative quantity); the line is not in "
                                    "the orders.", t.sheet, quantity))
                continue
            key = (clean(line.style), clean(line.description), clean(line.colour), clean(line.size))
            lots.append(Lot(t.source, t.repl_date, 1, {key: quantity}))
    return lots
