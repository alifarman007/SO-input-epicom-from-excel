"""Command line: walmart-so AEX_FILE [options]  (or: python -m walmart_so ...)."""

from __future__ import annotations

import argparse
import sys
import traceback
from pathlib import Path

from ._version import __version__
from .builder import extract_orders
from .errors import WalmartError
from .report import format_summary, to_json, write_json

EXIT_OK, EXIT_ERROR, EXIT_CHECK_FAILED = 0, 1, 2
PROJECT_ROOT = Path(__file__).resolve().parents[2]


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
        prog="walmart-so",
        description="Order lines (source, style, colour, size, delivery date, quantity) from a Walmart AEX "
                    "Excel file, with checks against the file's own totals, as JSON.",
    )
    parser.add_argument("order_file", type=Path, help="Walmart AEX workbook (.xlsx)")
    parser.add_argument("-o", "--output", type=Path,
                        help="JSON file to write (default: output/<file name>_orders.json)")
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
        report = extract_orders(args.order_file)
        if args.stdout:
            sys.stdout.write(to_json(report, compact=args.compact) + "\n")
            output = None
        else:
            output = write_json(report, args.output or default_output_path(args.order_file), compact=args.compact)
    except WalmartError as exc:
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
