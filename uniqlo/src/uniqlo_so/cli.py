"""Command line: uniqlo-so RAW_MATERIAL_FILE FINISHED_GOODS_FILE [options]  (or: python -m uniqlo_so ...)."""

from __future__ import annotations

import argparse
import sys
import traceback
from pathlib import Path

from ._version import __version__
from .builder import extract_orders
from .errors import UniqloError
from .report import format_summary, to_json, write_json

EXIT_OK, EXIT_ERROR, EXIT_CHECK_FAILED = 0, 1, 2
PROJECT_ROOT = Path(__file__).resolve().parents[2]


def default_output_path(raw_material_file: Path) -> Path:
    folder = Path.cwd() / "output"
    if not folder.is_dir() and (PROJECT_ROOT / "output").is_dir():
        folder = PROJECT_ROOT / "output"
    return folder / f"{raw_material_file.stem}_orders.json"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="uniqlo-so",
        description="Quantity per order plan / style / colour / size / delivery date from the Uniqlo (GU) Raw "
                    "Material Order List Report and Finished Goods Order List, as JSON.",
    )
    parser.add_argument("raw_material_file", type=Path,
                        help="Raw Material Order List Report (.xlsx, sheet ExcelOut(Color))")
    parser.add_argument("finished_goods_file", type=Path,
                        help="Finished Goods Order List (.xls or .xlsx, sheet ExcelOut(PO))")
    parser.add_argument("-o", "--output", type=Path,
                        help="JSON file to write (default: output/<raw material file name>_orders.json)")
    parser.add_argument("--stdout", action="store_true", help="print the JSON instead of writing a file")
    parser.add_argument("--compact", action="store_true", help="JSON without indentation")
    parser.add_argument("--fail-on-check", action="store_true",
                        help=f"exit with code {EXIT_CHECK_FAILED} when the status is CHECK FAILED")
    parser.add_argument("-q", "--quiet", action="store_true", help="do not print the summary")
    parser.add_argument("--debug", action="store_true", help="show a traceback on errors")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser


def _utf8_streams() -> None:
    """Windows pipes default to cp1252, which cannot write every character a cell may hold."""
    for stream in (sys.stdout, sys.stderr):
        reconfigure = getattr(stream, "reconfigure", None)
        if reconfigure is not None:
            try:
                reconfigure(encoding="utf-8", errors="replace")
            except (OSError, ValueError):
                pass


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    _utf8_streams()
    try:
        report = extract_orders(args.raw_material_file, args.finished_goods_file)
        if args.stdout:
            sys.stdout.write(to_json(report, compact=args.compact) + "\n")
            output = None
        else:
            rm_name = report["files"]["raw_material"]          # the RM file, also when the two were swapped
            rm_path = args.raw_material_file if args.raw_material_file.name == rm_name else args.finished_goods_file
            output = write_json(report, args.output or default_output_path(rm_path), compact=args.compact)
    except UniqloError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        if args.debug:
            traceback.print_exc()
        return EXIT_ERROR
    except Exception as exc:  # unexpected: always show where it happened
        print(f"ERROR: unexpected {type(exc).__name__}: {exc}", file=sys.stderr)
        traceback.print_exc()
        return EXIT_ERROR
    if not args.quiet:
        print(format_summary(report, output), file=sys.stderr if args.stdout else sys.stdout)
    if args.fail_on_check and report["status"] != "PASS":
        return EXIT_CHECK_FAILED
    return EXIT_OK
