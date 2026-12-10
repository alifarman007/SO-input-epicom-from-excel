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


def format_summary(report: dict[str, Any], output: Path | None = None) -> str:
    style = " ".join(x for x in (report.get("style"), report.get("style_description")) if x) or "unknown"
    lines = [f"File    : {report['file']}  (style {style})"]
    checks: dict[str, str] = {}
    for v in report["validation"]["pos"]:          # a PO on two sheets fails if either sheet fails
        checks[v["po"]] = "FAIL" if "FAIL" in (v["status"], checks.get(v["po"])) else v["status"]
    for po in report["pos"]:
        label = f"PO {po['po']} {po['po_type']}".rstrip()
        lines.append(f"  {label:<16}: {po['lines']:>3} lines {po['quantity']:>9,} units {po['packs']:>7,} packs   "
                     f"delivery {po['delivery_date'] or '-':<10}   checks {checks.get(po['po'], '-')}")
    lines.append(f"  {'Total':<16}: {report['totals']['lines']:>3} lines {report['totals']['quantity']:>9,} units")
    lines.append(f"Status  : {report['message'] if report['status'] != 'PASS' else 'PASS - ' + report['message']}")
    for failure in report["validation"]["failures"]:
        lines.append(f"  FAIL [{failure['check']}] {failure['sheet']}: {failure['message']}")
    for error in report["errors"]:
        where = f"{error['sheet']}: " if error["sheet"] else ""
        lines.append(f"  ERROR {error['code']} {where}{error['message']}")
    for warning in report["warnings"]:
        where = f"{warning['sheet']}: " if warning["sheet"] else ""
        lines.append(f"  WARNING {warning['code']} {where}{warning['message']}")
    if report["skipped_sheets"]:
        lines.append("Skipped : " + "; ".join(f"'{s['sheet']}' ({s['reason']})" for s in report["skipped_sheets"]))
    if output is not None:
        lines.append(f"Output  : {output}")
    return "\n".join(lines)
