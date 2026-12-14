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
    source, totals = report["source"], report["totals"]
    used, export = source["quantity_column"], source["export_date"]
    others = ", ".join(f"{m['header']} {m['quantity']:,}" for m in source["other_quantity_columns"])
    lines = [
        f"File    : {report['file']}  ({source['sheet']}: {source['rows']:,} rows, header row {source['header_row']})",
        f"Units   : {used['header']} (column {used['column']}): {used['quantity']:,}"
        + (f"  [not used: {others}]" if others else ""),
        f"Date    : Export Date {export['text'] or '-'} -> {export['date'] or 'none'}"
        + (f" ({export['read_as']})" if export["read_as"] else ""),
        f"Orders  : {totals['lines']:,} lines, {totals['quantity']:,} of {totals['file_quantity']:,} units, "
        f"{totals['styles']} styles",
    ]
    lines.append(f"Status  : {report['status']} - {report['message']}")
    for error in [*report["errors"], *report["validation"]["failures"]][:MAX_SHOWN]:
        lines.append(f"  ERROR {error['code']}: {error['message']}")
    if len(report["errors"]) + len(report["validation"]["failures"]) > MAX_SHOWN:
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
