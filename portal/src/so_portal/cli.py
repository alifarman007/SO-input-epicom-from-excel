"""Command line: so-portal [--host 127.0.0.1] [--port 8000]  (or: python -m so_portal ...)."""

from __future__ import annotations

import argparse
import logging
import sys

from ._version import __version__
from .config import ConfigError, Settings


def _port(text: str) -> int:
    try:
        port = int(text)
    except ValueError:
        port = 0
    if not 1 <= port <= 65535:
        raise argparse.ArgumentTypeError(f"invalid port {text!r} (use a number from 1 to 65535)")
    return port


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="so-portal",
        description="SO Portal: a web page + HTTP API that turns a customer order Excel file (Amazon, Dunnes "
                    "Stores, Walmart, Uniqlo, Quince, Dockers, Kiabi, Next, Academy, Kontoor) into order lines JSON, each "
                    "line with a file number chosen on the page. Settings: SO_PORTAL_MAX_UPLOAD_MB, "
                    "SO_PORTAL_AMAZON_MASTER, SO_PORTAL_MAX_JOBS, SO_PORTAL_FILE_API_URL, SO_PORTAL_FILE_API_AUTH, "
                    "SO_PORTAL_EPICOMS_STORE, SO_PORTAL_KONTOOR_EXCEPTIONS.",
    )
    parser.add_argument("--host", default="127.0.0.1",
                        help="address to listen on (default 127.0.0.1 = this computer only; 0.0.0.0 = the network)")
    parser.add_argument("--port", type=_port, default=8000, help="port to listen on (default 8000)")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser


def _utf8_streams() -> None:
    """Windows consoles default to cp1252, which cannot write every character a file name may hold."""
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
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(name)s: %(message)s")
    try:
        Settings.from_env()   # a wrong SO_PORTAL_* value: a clear message instead of a traceback
    except ConfigError as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        return 1
    import uvicorn

    from .app import app      # built from the same environment variables

    shown = "localhost" if args.host in ("0.0.0.0", "::") else args.host
    url = f"http://{f'[{shown}]' if ':' in shown else shown}:{args.port}"
    print(f"SO Portal {__version__}: open {url}  (API docs: {url}/docs). Press Ctrl+C to stop.", flush=True)
    uvicorn.run(app, host=args.host, port=args.port)
    return 0
