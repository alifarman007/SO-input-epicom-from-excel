"""Errors that are shown to the user as a plain message, without a traceback."""


class SOBuilderError(Exception):
    """Base class for problems with the input files."""


class InputFileError(SOBuilderError):
    """The commit file is missing, unreadable, or has no C-ASIN / quantity / date columns."""


class MasterDataError(SOBuilderError):
    """No usable master data was found."""
