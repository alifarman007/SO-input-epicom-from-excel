"""Errors that are shown to the user as a plain message, without a traceback."""


class WalmartError(Exception):
    """Base class for problems with the input file."""


class InputFileError(WalmartError):
    """The file is missing, unreadable, not an .xlsx workbook, or not a Walmart AEX workbook."""
