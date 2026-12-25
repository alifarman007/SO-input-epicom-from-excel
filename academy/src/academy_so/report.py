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
    lines = [
        f"File    : {report['file']}  ({source['sheet']}: {source['rows']:,} rows{hidden}, header row "
        f"{source['header_row']})",
        f"Orders  : {totals['lines']:,} lines, {totals['quantity']:,} of {check['file_quantity']:,} units, "
        f"{totals['styles']} styles, {totals['pos']} POs, {totals['delivery_dates']} delivery date(s)",
        f"Status  : {report['status']} - {report['message']}",
    ]
    problems = [*report["errors"], *check["failures"]]
    for error in problems[:MAX_SHOWN]:
        lines.append(f"  ERROR {error['code']}: {error['message']}")
    if len(problems) > MAX_SHOWN:
        lines.append("  ... more errors (see the JSON)")
    for warning in report["warnings"]:
        lines.append(f"  WARNING {warning['code']}: {warning['message']}")
    if output is not None:
        lines.append(f"JSON    : {output}")
    return "\n".join(lines)
