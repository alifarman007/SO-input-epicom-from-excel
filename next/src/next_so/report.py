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
    source, totals, check = report["source"], report["totals"], report["validation"]
    hidden = "" if source["hidden_rows"] is None else f", {source['hidden_rows']:,} hidden"
    # the Totals as the message shows them: only when the lines of the deliveries that have one do not add up to them
    shown = f" (Totals: {check['file_quantity']:,})"
    checked = shown if check["file_quantity"] and shown in report["message"] else ""
    supplier = f" (supplier {report['supplier']})" if report["supplier"] else ""
    lines = [
        f"File    : {report['file']}  (sheet {source['sheet']}: {source['deliveries']:,} deliveries, "
        f"{source['rows']:,} quantity rows{hidden}, first heading row {source['header_row']})",
        f"Booking : {report['booking_ref'] or '(none)'}{supplier}",
        f"Orders  : {totals['lines']:,} lines, {totals['quantity']:,} units{checked}, {totals['styles']} styles, "
        f"{totals['pos']} POs, {totals['deliveries']} deliveries, {totals['colours']} colours, "
        f"{totals['delivery_dates']} delivery date(s)",
        f"Status  : {report['status']} - {report['message']}",
    ]
    problems = [*report["errors"], *check["failures"]]
    for error in problems[:MAX_SHOWN]:
        lines.append(f"  ERROR {error['code']}: {error['message']}")
    if len(problems) > MAX_SHOWN:
        lines.append("  ... more errors (see the JSON)")
    by_code: dict[str, list[dict[str, Any]]] = {}
    for warning in report["warnings"]:
        by_code.setdefault(warning["code"], []).append(warning)
    for code, items in by_code.items():
        more = f" (x{len(items)}, first shown)" if len(items) > 1 else ""
        lines.append(f"  WARNING {code}{more}: {items[0]['message']}")
    if output is not None:
        lines.append(f"JSON    : {output}")
    return "\n".join(lines)
