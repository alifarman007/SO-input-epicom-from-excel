"""Errors that are shown to the user as a plain message, without a traceback."""


class KiabiError(Exception):
    """Base class for problems with the input."""


class InputFileError(KiabiError):
    """The file is missing, unreadable, or not the expected Kiabi order file."""


class StyleError(KiabiError):
    """The style number given by the caller cannot be used."""


class StyleMissingError(StyleError):
    """No style number was given, and the file name does not have one either."""
