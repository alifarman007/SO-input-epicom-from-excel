"""Settings, from the SO_PORTAL_* environment variables (or built in code, e.g. in tests)."""

from __future__ import annotations

import math
import os
import re
from dataclasses import dataclass, field
from pathlib import Path
from typing import Mapping
from urllib.parse import urlsplit

from so_builder.master import PROJECT_ROOT as AMAZON_PROJECT

MB = 1024 * 1024
DEFAULT_AMAZON_MASTER = AMAZON_PROJECT / "data" / "masters"
# CIMS: the buyer's active file numbers (POST {"buyer": "Amazon"}); the page assigns each order line to one
DEFAULT_FILE_API_URL = "https://data2.epicbd.com/CIMS_API/CIMSAPI/OrderMaster/GetBuyerWiseActiveFileList"
# Send to Epicoms: until the Epicoms APIs are given, what is sent is kept here (the test store, see epicoms.py)
DEFAULT_EPICOMS_STORE = Path(__file__).resolve().parents[2] / "data" / "epicoms-test"
# Kontoor: the styles whose colour is typed by hand, once the list was changed on the page (see kontoor.py)
DEFAULT_KONTOOR_EXCEPTIONS = Path(__file__).resolve().parents[2] / "data" / "kontoor-exceptions.json"
_CONTROL = re.compile(r"[\x00-\x1f\x7f]")


class ConfigError(ValueError):
    """A setting has a value that cannot be used; the message names the environment variable."""


@dataclass(frozen=True)
class Settings:
    """``max_upload_mb``: largest upload (1 MB = 1,048,576 bytes); ``amazon_master``: the ASIN master
    file or folder; ``max_jobs``: extractions running at the same time (other uploads wait).

    ``file_api_url``: the CIMS service that lists a buyer's active file numbers; ``file_api_auth``: what
    it needs to let the portal in, as in Postman: an Authorization value ("Basic …", "Bearer …") or a
    whole header line ("X-Api-Key: …"); never shown or logged. ``file_api_timeout``: seconds to wait.

    ``epicoms_store``: the folder of the Epicoms test store (what "Send to Epicoms" sent, until the Epicoms APIs
    are connected). ``kontoor_exceptions``: the file with Kontoor's exception styles (made when the list is changed).
    """

    max_upload_mb: float = 50.0
    amazon_master: Path = DEFAULT_AMAZON_MASTER
    max_jobs: int = 2
    file_api_url: str = DEFAULT_FILE_API_URL
    file_api_auth: str | None = field(default=None, repr=False)
    file_api_timeout: float = 20.0
    epicoms_store: Path = DEFAULT_EPICOMS_STORE
    kontoor_exceptions: Path = DEFAULT_KONTOOR_EXCEPTIONS

    def __post_init__(self) -> None:
        size = self.max_upload_mb
        if isinstance(size, bool) or not isinstance(size, (int, float)) or not math.isfinite(size) or size <= 0:
            raise ConfigError(f"SO_PORTAL_MAX_UPLOAD_MB must be a number of megabytes above 0 (got {size!r}).")
        jobs = self.max_jobs
        if isinstance(jobs, bool) or not isinstance(jobs, int) or jobs < 1:
            raise ConfigError(f"SO_PORTAL_MAX_JOBS must be a whole number of 1 or more (got {jobs!r}).")
        object.__setattr__(self, "amazon_master", Path(self.amazon_master))
        object.__setattr__(self, "epicoms_store", Path(self.epicoms_store))
        object.__setattr__(self, "kontoor_exceptions", Path(self.kontoor_exceptions))
        url = str(self.file_api_url or "").strip()
        parts = urlsplit(url)
        if parts.scheme not in ("http", "https") or not parts.netloc or _CONTROL.search(url) or " " in url:
            raise ConfigError(f"SO_PORTAL_FILE_API_URL must be an http:// or https:// address (got {url!r}).")
        object.__setattr__(self, "file_api_url", url)
        auth = (self.file_api_auth or "").strip() or None
        if auth is not None and _CONTROL.search(auth):   # the value is not shown: it is a secret
            raise ConfigError("SO_PORTAL_FILE_API_AUTH must be one line of text (it holds a line break or a "
                              "control character).")
        object.__setattr__(self, "file_api_auth", auth)
        wait = self.file_api_timeout
        if isinstance(wait, bool) or not isinstance(wait, (int, float)) or not math.isfinite(wait) or wait <= 0:
            raise ConfigError(f"The file list timeout must be a number of seconds above 0 (got {wait!r}).")

    @property
    def max_upload_bytes(self) -> int:
        return max(1, int(self.max_upload_mb * MB))

    @classmethod
    def from_env(cls, environ: Mapping[str, str] | None = None) -> Settings:
        """Settings from SO_PORTAL_MAX_UPLOAD_MB, SO_PORTAL_AMAZON_MASTER, SO_PORTAL_MAX_JOBS,
        SO_PORTAL_FILE_API_URL, SO_PORTAL_FILE_API_AUTH, SO_PORTAL_EPICOMS_STORE and
        SO_PORTAL_KONTOOR_EXCEPTIONS.

        A variable that is not set (or empty) keeps its default; a wrong value raises ConfigError.
        """
        env = os.environ if environ is None else environ
        values: dict[str, object] = {}
        raw = _value(env, "SO_PORTAL_MAX_UPLOAD_MB")
        if raw is not None:
            try:
                values["max_upload_mb"] = float(raw)
            except ValueError:
                values["max_upload_mb"] = raw   # refused below, with the variable's name
        raw = _value(env, "SO_PORTAL_MAX_JOBS")
        if raw is not None:
            try:
                values["max_jobs"] = int(raw)
            except ValueError:
                values["max_jobs"] = raw
        raw = _value(env, "SO_PORTAL_AMAZON_MASTER")
        if raw is not None:
            values["amazon_master"] = Path(raw).expanduser()
        raw = _value(env, "SO_PORTAL_FILE_API_URL")
        if raw is not None:
            values["file_api_url"] = raw
        raw = _value(env, "SO_PORTAL_FILE_API_AUTH")
        if raw is not None:
            values["file_api_auth"] = raw
        raw = _value(env, "SO_PORTAL_EPICOMS_STORE")
        if raw is not None:
            values["epicoms_store"] = Path(raw).expanduser()
        raw = _value(env, "SO_PORTAL_KONTOOR_EXCEPTIONS")
        if raw is not None:
            values["kontoor_exceptions"] = Path(raw).expanduser()
        return cls(**values)  # type: ignore[arg-type]


def _value(env: Mapping[str, str], name: str) -> str | None:
    value = env.get(name, "").strip()
    return value or None
