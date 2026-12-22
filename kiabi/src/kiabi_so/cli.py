"""Command line: kiabi-so FILE [--style FKS27SDBROD] [options]  (or: python -m kiabi_so ...)."""

from __future__ import annotations

import argparse
import sys
import traceback
from pathlib import Path

from ._version import __version__
from .builder import extract_orders
from .errors import KiabiError
from .report import format_summary, to_json, write_json

EXIT_OK, EXIT_ERROR, EXIT_CHECK_FAILED = 0, 1, 2
PROJECT_ROOT = Path(__file__).resolve().parents[2]


def default_output_path(file: Path) -> Path:
    folder = Path.cwd() / "output"
    if not folder.is_dir() and (PROJECT_ROOT / "output").is_dir():
        folder = PROJECT_ROOT / "output"
    return folder / f"{file.stem}_orders.json"


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="kiabi-so",
        description="Quantity per shipment / style / colour / size / delivery date from a Kiabi order file, as JSON. "
                    "The file has no style number: give it with --style, unless the file name has it.",
    )
    parser.add_argument("file", type=Path, help="the Kiabi order file (.xlsx)")
    parser.add_argument("--style", metavar="STYLE",
                        help="the style number of the file, e.g. FKS27SDBROD (default: the one in the file name)")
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
    output: Path | None = None
    try:
        report = extract_orders(args.file, style=args.style)
        if args.stdout:
            sys.stdout.write(to_json(report, compact=args.compact) + "\n")
        else:
            output = args.output or default_output_path(args.file)
            output = write_json(report, output, compact=args.compact)
    except KiabiError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        if args.debug:
            traceback.print_exc()
        return EXIT_ERROR
    except OSError as exc:      # the JSON cannot be written: -o is a folder, no permission, a full disk
        print(f"ERROR: cannot write {output or 'the JSON'}: {exc}", file=sys.stderr)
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
