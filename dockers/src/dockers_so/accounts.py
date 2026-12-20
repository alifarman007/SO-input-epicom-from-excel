"""The Dockers accounts: the buyers that order Dockers styles. Each one sends its own file layout, so
each needs its own reader; only the accounts in ACCOUNTS can be read."""

from __future__ import annotations

from .errors import AccountError

ACCOUNTS: dict[str, str] = {"liverpool": "Liverpool"}      # account id -> name, the ones that can be read
DEFAULT_ACCOUNT = "liverpool"
# the accounts that are coming: their files cannot be read yet
COMING_ACCOUNTS: tuple[str, ...] = ("IAC", "RETRO", "ORBICO", "KARMA", "BR", "MODALUX")


def _key(value: object) -> str:
    """For comparing: no spaces, no upper case (' Liver pool' -> 'liverpool')."""
    return "".join(str(value).split()).casefold()


def parse_account(value: object = None) -> str:
    """The account id for ``value`` (an id or a name; case and spaces ignored). None or "" is the default
    account. Raises AccountError for an account that is still coming, and for an unknown one."""
    key = _key(value) if value is not None else ""
    if not key:
        return DEFAULT_ACCOUNT
    for account, name in ACCOUNTS.items():
        if key in (_key(account), _key(name)):
            return account
    usable = ", ".join(ACCOUNTS)
    coming = next((name for name in COMING_ACCOUNTS if _key(name) == key), None)
    if coming is not None:
        raise AccountError(f"Dockers {coming} files cannot be read yet (coming). Use: {usable}.")
    shown = " ".join(str(value).split())
    shown = shown if len(shown) <= 40 else shown[:40] + "…"
    raise AccountError(f"Unknown Dockers account '{shown}'. Use: {usable}.")
