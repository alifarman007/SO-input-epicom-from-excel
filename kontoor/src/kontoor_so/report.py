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
    totals = report["totals"]
    lines = [f"File    : {report['file']}  ({'month tab ' + report['tab'] if report['tab'] else 'PO file'})",
             f"Orders  : {totals['lines']:,} lines, {totals['quantity']:,} pcs, {totals['styles']} styles"
             + (f" ({totals['sized_styles']} with sizes)" if "sized_styles" in totals else ""),
             f"Status  : {report['status']} - {report['message']}"]
    problems = [*report["errors"], *report["validation"]["failures"]]
    for error in problems[:MAX_SHOWN]:
        lines.append(f"  ERROR {error['code']}: {error['message']}")
    if len(problems) > MAX_SHOWN:
        lines.append("  ... more errors (see the JSON)")
    for warning in report["warnings"]:
        lines.append(f"  WARNING {warning['code']}: {warning['message']}")
    for style in report["styles"]:
        if style["difference"]:
            lines.append(f"  DIFFERS {style['style']}: master {style['master_quantity']:,}, POs {style['quantity']:,} "
                         f"({style['difference']:+,})")
    for item in report["not_used"]:
        lines.append(f"  NOT USED PO {item['po']} ({item['style']}, CRD {item['delivery_date']}, {item['quantity']:,} pcs): "
                     f"{item['message']}")
    if output is not None:
        lines.append(f"JSON    : {output}")
    return "\n".join(lines)
