"""Command line: kontoor-so MASTER [PO_FILE ...] --tab "Oct Buy"  (or: python -m kontoor_so ...)."""

from __future__ import annotations

import argparse
import sys
import traceback
from pathlib import Path

from ._version import __version__
from .builder import extract_orders
from .errors import KontoorError, TabError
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
        prog="kontoor-so",
        description="The Kontoor sales order of a month tab as JSON: style, colour, CRD and quantity from the master file "
                    "(sizes null), then the sizes from the PO files, put in one after the other.",
    )
    parser.add_argument("file", type=Path, help="the master file (.xlsx); or a PO file alone, to look at it")
    parser.add_argument("po_files", type=Path, nargs="*", help="the PO files (PODetail_....xls), in the order they came")
    parser.add_argument("-t", "--tab", help="the month tab of the master file, e.g. \"Oct Buy\"")
    parser.add_argument("-o", "--output", type=Path,
                        help="JSON file to write (default: output/<file name>_orders.json)")
    parser.add_argument("--stdout", action="store_true", help="print the JSON instead of writing a file")
    parser.add_argument("--compact", action="store_true", help="JSON without indentation")
    parser.add_argument("--fail-on-check", action="store_true",
                        help=f"exit with code {EXIT_CHECK_FAILED} when a status is CHECK FAILED")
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
    passed = True
    summaries: list[str] = []
    try:
        report = extract_orders(args.file, tab=args.tab)
        passed = report["status"] == "PASS"
        for po_file in args.po_files:
            if not args.quiet:
                summaries.append(format_summary(report))
            report = extract_orders(po_file, saved={"order": report})
            passed = passed and report["status"] == "PASS"
        if args.stdout:
            sys.stdout.write(to_json(report, compact=args.compact) + "\n")
        else:
            output = args.output or default_output_path(args.file)
            output = write_json(report, output, compact=args.compact)
    except TabError as exc:
        print(f"ERROR: {exc} Use --tab.", file=sys.stderr)
        for tab in exc.tabs:
            print(f"  --tab \"{tab['name']}\"  ({tab['styles']} styles, {tab['quantity']:,} pcs)", file=sys.stderr)
        return EXIT_ERROR
    except KontoorError as exc:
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
        print("\n\n".join([*summaries, format_summary(report, output)]), file=sys.stderr if args.stdout else sys.stdout)
    if args.fail_on_check and not passed:
        return EXIT_CHECK_FAILED
    return EXIT_OK
