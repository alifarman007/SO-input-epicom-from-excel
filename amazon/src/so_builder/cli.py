"""Command line: so-builder ORDER_COMMIT_FILE [options]  (or: python -m so_builder ...)."""

from __future__ import annotations

import argparse
import sys
import traceback
from pathlib import Path

from ._version import __version__
from .builder import build_sales_orders
from .errors import SOBuilderError
from .master import PROJECT_ROOT, load_master
from .report import format_summary, to_json, write_json

EXIT_OK, EXIT_ERROR, EXIT_CHECK_FAILED = 0, 1, 2


def default_output_path(order_file: Path) -> Path:
    folder = Path.cwd() / "output"
    if not folder.is_dir() and (PROJECT_ROOT / "output").is_dir():
        folder = PROJECT_ROOT / "output"
    return folder / f"{order_file.stem}_orders.json"


class _ArgumentParser(argparse.ArgumentParser):
    """argparse exits 2 on a wrong command, but 2 means CHECK FAILED here: use 1."""

    def error(self, message: str):  # type: ignore[override]
        self.print_usage(sys.stderr)
        self.exit(EXIT_ERROR, f"{self.prog}: error: {message}\n")


def build_parser() -> argparse.ArgumentParser:
    parser = _ArgumentParser(
        prog="so-builder",
        description="Order lines (style, colour, size, delivery date, quantity) from an Amazon Order Commit "
                    "Excel file: each C-ASIN is looked up in the ASIN master data. Writes JSON.",
    )
    parser.add_argument("order_file", type=Path, help="Amazon Order Commit workbook (.xlsx)")
    parser.add_argument("-o", "--output", type=Path,
                        help="JSON file to write (default: output/<file name>_orders.json)")
    parser.add_argument("--master", type=Path, action="append",
                        help="master file or folder (default: data/masters); can be given more than once")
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
        master = load_master(args.master)
        report = build_sales_orders(args.order_file, master=master)
        if args.stdout:
            sys.stdout.write(to_json(report, compact=args.compact) + "\n")
            output = None
        else:
            output = write_json(report, args.output or default_output_path(args.order_file), compact=args.compact)
    except SOBuilderError as exc:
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
