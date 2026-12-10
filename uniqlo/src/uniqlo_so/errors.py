"""Errors that are shown to the user as a plain message, without a traceback."""


class UniqloError(Exception):
    """Base class for problems with the input files."""


class InputFileError(UniqloError):
    """A file is missing, unreadable, or not the expected Uniqlo (GU) export."""
