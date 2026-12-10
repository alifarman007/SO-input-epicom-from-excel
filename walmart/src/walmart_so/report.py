"""Write the report as JSON and print a short summary."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any

LABELS = {"STORE_IS": "Store IS", "STORE_REPL": "Store REPL", "ONLINE_REPL": "Online REPL"}


def to_json(report: dict[str, Any], *, compact: bool = False) -> str:
    if compact:
        return json.dumps(report, ensure_ascii=False, separators=(",", ":"))
    return json.dumps(report, ensure_ascii=False, indent=2)


def write_json(report: dict[str, Any], path: str | Path, *, compact: bool = False) -> Path:
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(to_json(report, compact=compact) + "\n", encoding="utf-8")
    return path


def format_summary(report: dict[str, Any], output: Path | None = None, *, max_issues: int = 20) -> str:
    fineline = " ".join(x for x in (f"FL {report['fineline']}" if report.get("fineline") else "",
                                    report.get("fineline_description") or "") if x) or "unknown fineline"
    lines = [f"File    : {report['file']}  ({fineline})"]
    for source in report["sources"]:
        for day in source["delivery_dates"]:
            lines.append(f"  {LABELS.get(source['source'], source['source']):<12}: {day['delivery_date'] or 'NO DATE':<10}"
                         f" {day['quantity']:>10,} units")
    totals = report["totals"]
    lines.append(f"  {'Total':<12}: {totals['lines']:,} lines, {totals['quantity']:,} units, {totals['styles']} styles, "
                 f"{totals['delivery_dates']} delivery dates")
    lines.append("Checks  : " + "  ".join(f"{c['check']} {c['status']}" for c in report["validation"]["checks"]))
    lines.append(f"Status  : {'PASS - ' if report['status'] == 'PASS' else ''}{report['message']}")
    for kind, items in (("FAIL", report["validation"]["failures"]), ("ERROR", report["errors"]),
                        ("WARNING", report["warnings"])):
        for item in items[:max_issues]:
            tag = f"[{item['check']}]" if kind == "FAIL" else item["code"]
            lines.append(f"  {kind} {tag}: {item['message']}")
        if len(items) > max_issues:
            lines.append(f"  ... {len(items) - max_issues:,} more in the JSON")
    if output is not None:
        lines.append(f"Output  : {output}")
    return "\n".join(lines)
