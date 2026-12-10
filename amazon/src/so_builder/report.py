"""Write the report as JSON and print a short summary."""

from __future__ import annotations

import json
from pathlib import Path
from typing import Any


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
    check, totals = report["validation"], report["totals"]
    masters = ", ".join(f["file"] for f in report["master"]["files"])
    lines = [
        f"File    : {report['file']}  (sheet '{check['sheet']}', {check['commit_rows']:,} rows, "
        f"{check['zero_quantity_rows']:,} with quantity 0)",
        f"Master  : {masters}  ({report['master']['c_asins']:,} C-ASINs)",
        f"Orders  : {totals['lines']:,} lines  {totals['quantity']:,} units  {totals['styles']:,} styles  "
        f"{totals['delivery_dates']:,} delivery dates",
        f"Check   : commit file {check['expected']:,} units {'=' if check['expected'] == check['found'] else '!='} "
        f"orders {check['found']:,} units  {check['status']}",
        f"Status  : {report['status']} - {report['message']}",
    ]
    for kind, issues in (("ERROR", report["errors"]), ("WARNING", report["warnings"])):
        for item in issues[:max_issues]:
            lines.append(f"  {kind} {item['code']}: {item['message']}")
        if len(issues) > max_issues:
            lines.append(f"  ... {len(issues) - max_issues:,} more {kind.lower()}s in the JSON")
    if output is not None:
        lines.append(f"Output  : {output}")
    return "\n".join(lines)
