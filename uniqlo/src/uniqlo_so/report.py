"""Write the report as JSON and print a short summary."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

MAX_SHOWN = 15


def to_json(report: dict[str, Any], *, compact: bool = False) -> str:
    if compact:
        return json.dumps(report, ensure_ascii=False, separators=(",", ":"))
    return json.dumps(report, ensure_ascii=False, indent=2)


def write_json(report: dict[str, Any], path: str | Path, *, compact: bool = False) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(to_json(report, compact=compact) + "\n", encoding="utf-8")
    return path


def format_summary(report: dict[str, Any], output: Path | None = None) -> str:
    rm, fg = report["sources"]["raw_material"], report["sources"]["finished_goods"]
    totals, comparison, unmatched = report["totals"], report["comparison"], report["unmatched"]
    lines = [
        f"RM file : {rm['file']}  ({rm['sheet']}: {rm['rows']:,} rows, {rm['cancelled_rows']:,} cancelled)",
        f"FG file : {fg['file']}  ({fg['sheet']}: {fg['rows']:,} rows, {fg['cancelled_rows']:,} cancelled)",
        f"Orders  : {totals['lines']:,} lines, {totals['quantity']:,} units, {totals['order_plans']} order plans, "
        f"{totals['styles']} styles, {totals['delivery_dates']} delivery dates",
        f"Compare : RM colour qty = FG sizes for {comparison['same_quantity']} of {comparison['colours']} colours; "
        f"ETD differs for {comparison['order_plans_with_other_etd']} order plans (RM ETD used)",
    ]
    if unmatched["no_fg_po"]:
        pcs = sum(p["rm_quantity"] or 0 for p in unmatched["no_fg_po"])
        lines.append(f"Left out: {len(unmatched['no_fg_po'])} RM order plans without a FG PO ({pcs:,} pcs in RM)")
    if unmatched["not_in_rm"]:
        pcs = sum(p["fg_quantity"] for p in unmatched["not_in_rm"])
        lines.append(f"Left out: {len(unmatched['not_in_rm'])} FG order plans not in the RM file ({pcs:,} pcs in FG)")
    lines.append(f"Status  : {report['status']} - {report['message']}")
    for error in report["errors"][:MAX_SHOWN]:
        lines.append(f"  ERROR {error['code']}: {error['message']}")
    if len(report["errors"]) > MAX_SHOWN:
        lines.append(f"  ... and {len(report['errors']) - MAX_SHOWN} more errors (see the JSON)")
    by_code: dict[str, list[dict[str, Any]]] = {}
    for warning in report["warnings"]:
        by_code.setdefault(warning["code"], []).append(warning)
    for code, items in by_code.items():
        more = f" (x{len(items)}, first shown)" if len(items) > 1 else ""
        lines.append(f"  WARNING {code}{more}: {items[0]['message']}")
    if output is not None:
        lines.append(f"JSON    : {output}")
    return "\n".join(lines)
