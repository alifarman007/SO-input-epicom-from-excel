"""Errors that are shown to the user as a plain message, without a traceback."""


class QuinceError(Exception):
    """Base class for problems with the input."""


class InputFileError(QuinceError):
    """The file is missing, unreadable, or not the expected Quince forecast export."""


class SizeRatioError(QuinceError):
    """The size ratio given by the caller cannot be used (wrong shape, not a percentage, not 100% in all)."""
