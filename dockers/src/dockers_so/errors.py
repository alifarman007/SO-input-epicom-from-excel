"""Errors that are shown to the user as a plain message, without a traceback."""


class DockersError(Exception):
    """Base class for problems with the input."""


class InputFileError(DockersError):
    """The file is missing, unreadable, or not the expected Dockers order file."""


class AccountError(DockersError):
    """The Dockers account given by the caller is not one that can be read (unknown, or still coming)."""
