"""Command line: quince-so FILE [--ratio "XS=10.3,S=29.5,..."] [--ratio-file ratios.json] [options]
(or: python -m quince_so ...)."""

from __future__ import annotations

import argparse
import json
import sys
import traceback
from pathlib import Path
from typing import Any

from ._version import __version__
from .builder import extract_orders
from .errors import QuinceError, SizeRatioError
from .ratio import ALL_STYLES, unique_keys
from .report import format_summary, to_json, write_json

EXIT_OK, EXIT_ERROR, EXIT_CHECK_FAILED = 0, 1, 2
PROJECT_ROOT = Path(__file__).resolve().parents[2]


def default_output_path(file: Path) -> Path:
    folder = Path.cwd() / "output"
    if not folder.is_dir() and (PROJECT_ROOT / "output").is_dir():
        folder = PROJECT_ROOT / "output"
    return folder / f"{file.stem}_orders.json"


def parse_ratio_text(value: str) -> dict[str, str]:
    """'XS=10.3, S=29.5, M=32.2' -> {"XS": "10.3", "S": "29.5", "M": "32.2"} (checked later)."""
    ratio: dict[str, str] = {}
    seen: set[str] = set()
    for part in value.split(","):
        if not part.strip():
            continue
        size, equals, percent = part.partition("=")
        if not equals or not size.strip():
            raise SizeRatioError(f"--ratio: {part.strip()!r} is not SIZE=PERCENT (e.g. --ratio \"XS=10,S=30,M=60\").")
        key = " ".join(size.split()).casefold()
        if key in seen:
            raise SizeRatioError(f"--ratio: size {size.strip()} is given twice.")
        seen.add(key)
        ratio[size.strip()] = percent.strip()
    if not ratio:
        raise SizeRatioError("--ratio is empty; e.g. --ratio \"XS=10,S=30,M=60\".")
    return ratio


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="quince-so",
        description="Quantity per style / colour / size / delivery date from a Quince forecast export (sheet "
                    "Detail) and the size ratio (% per size), as JSON.",
    )
    parser.add_argument("file", type=Path, help="the Quince forecast export (.xlsx, sheet Detail)")
    parser.add_argument("--ratio", metavar="SIZE=PCT,...",
                        help='the size ratio of every style, e.g. "XS=10.3,S=29.5,M=32.2,L=19.5,XL=8.5,XXL=0,XXXL=0"')
    parser.add_argument("--ratio-file", type=Path, metavar="FILE.json",
                        help='size ratios per style: {"W-LKT-54": {"XS": 10.3, ...}, "*": {...}} ("*" = every other '
                             "style); --ratio sets \"*\"")
    parser.add_argument("-o", "--output", type=Path, help="JSON file to write (default: output/<file name>_orders.json)")
    parser.add_argument("--stdout", action="store_true", help="print the JSON instead of writing a file")
    parser.add_argument("--compact", action="store_true", help="JSON without indentation")
    parser.add_argument("--fail-on-check", action="store_true",
                        help=f"exit with code {EXIT_CHECK_FAILED} when the status is CHECK FAILED")
    parser.add_argument("-q", "--quiet", action="store_true", help="do not print the summary")
    parser.add_argument("--debug", action="store_true", help="show a traceback on errors")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser


def _ratios(args: argparse.Namespace) -> dict[str, Any] | None:
    ratios: dict[str, Any] | None = None
    if args.ratio_file is not None:
        try:
            ratios = json.loads(args.ratio_file.read_text(encoding="utf-8-sig"), object_pairs_hook=unique_keys)
        except OSError as exc:
            raise SizeRatioError(f"--ratio-file: cannot read {args.ratio_file}: {exc}") from exc
        except SizeRatioError as exc:                       # a key twice
            raise SizeRatioError(f"--ratio-file: {exc}") from exc
        except RecursionError as exc:
            raise SizeRatioError(f"--ratio-file: {args.ratio_file} is not valid JSON: nested too deep") from exc
        except ValueError as exc:
            raise SizeRatioError(f"--ratio-file: {args.ratio_file} is not valid JSON: {exc}") from exc
        if not isinstance(ratios, dict):
            raise SizeRatioError(f'--ratio-file: {args.ratio_file} must hold an object {{"<style>": {{...}}}}.')
    if args.ratio is not None:
        ratios = {**(ratios or {}), ALL_STYLES: parse_ratio_text(args.ratio)}
    return ratios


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
        report = extract_orders(args.file, size_ratios=_ratios(args))
        if args.stdout:
            sys.stdout.write(to_json(report, compact=args.compact) + "\n")
            output = None
        else:
            output = write_json(report, args.output or default_output_path(args.file), compact=args.compact)
    except QuinceError as exc:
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
