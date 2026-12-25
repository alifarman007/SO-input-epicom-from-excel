"""Errors that are shown to the user as a plain message, without a traceback."""


class AcademyError(Exception):
    """Base class for problems with the input."""


class InputFileError(AcademyError):
    """The file is missing, unreadable, or not the expected Academy Order Commit file."""
