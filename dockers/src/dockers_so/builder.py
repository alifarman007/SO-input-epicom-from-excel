"""extract_orders: read a Dockers order file and build the JSON-ready report of its account."""

from __future__ import annotations

from typing import Any, Callable

from .accounts import ACCOUNTS, parse_account
from .excel import Source, Workbook, open_workbook
from .liverpool import build_report as build_liverpool_report

# account id -> the reader of its file (add IAC, RETRO ... here when their layouts are known)
READERS: dict[str, Callable[[Workbook, str, str], dict[str, Any]]] = {
    "liverpool": lambda book, account, name: build_liverpool_report(book, account=account, account_name=name),
}


def extract_orders(source: Source, *, name: str | None = None, account: str | None = None) -> dict[str, Any]:
    """Read a Dockers order file (a path, bytes or a binary file) and return the report.

    ``name``: the file name shown in the report (for uploaded bytes). ``account``: the Dockers account
    whose file this is (None: the default, "liverpool"). Raises AccountError for an account that cannot be
    read, InputFileError when the file cannot be read or is not the expected file; every other problem is
    reported inside the result ("CHECK FAILED").
    """
    account_id = parse_account(account)                 # checked first: it needs no file
    book = open_workbook(source, name=name)
    try:
        return READERS[account_id](book, account_id, ACCOUNTS[account_id])
    finally:
        book.close()


def build_report(book: Workbook, account: str | None = None) -> dict[str, Any]:
    """The report of an open workbook (see extract_orders)."""
    account_id = parse_account(account)
    return READERS[account_id](book, account_id, ACCOUNTS[account_id])
