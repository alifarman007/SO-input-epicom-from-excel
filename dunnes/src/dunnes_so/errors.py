"""Errors that are shown to the user as a plain message, without a traceback."""


class DunnesError(Exception):
    """Base class for problems with the input file."""


class InputFileError(DunnesError):
    """The file is missing, unreadable or not an .xlsx workbook."""
