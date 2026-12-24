"""Errors that are shown to the user as a plain message, without a traceback."""


class NextError(Exception):
    """Base class for problems with the input."""


class InputFileError(NextError):
    """The file is missing, unreadable, or not a Next Contract Confirmation Report."""


class UnreadableFile(InputFileError):
    """The file, or the sheet that would be its report, cannot be read safely: a value far out in a sheet, a damaged
    or odd file. Deleting stray values and saving the file again in Excel usually helps."""
