"""Errors that are shown to the user as a plain message, without a traceback."""

from __future__ import annotations

from typing import Any


class KontoorError(Exception):
    """Base class for problems with the input."""


class InputFileError(KontoorError):
    """The file is missing, unreadable, or neither a Kontoor master file nor a Kontoor PO file."""


class TabError(KontoorError):
    """The month tab of the master file must be chosen: it has several and none was named, or there is no such tab.
    ``tabs``: what can be chosen, one {"name", "title", "styles", "quantity"} per tab."""

    def __init__(self, message: str, tabs: list[dict[str, Any]]):
        super().__init__(message)
        self.tabs = tabs
