"""Settings, from the SO_PORTAL_* environment variables (or built in code, e.g. in tests)."""

from __future__ import annotations

import math
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Mapping

from so_builder.master import PROJECT_ROOT as AMAZON_PROJECT

MB = 1024 * 1024
DEFAULT_AMAZON_MASTER = AMAZON_PROJECT / "data" / "masters"


class ConfigError(ValueError):
    """A setting has a value that cannot be used; the message names the environment variable."""


@dataclass(frozen=True)
class Settings:
    """``max_upload_mb``: largest upload (1 MB = 1,048,576 bytes); ``amazon_master``: the ASIN master
    file or folder; ``max_jobs``: extractions running at the same time (other uploads wait)."""

    max_upload_mb: float = 50.0
    amazon_master: Path = DEFAULT_AMAZON_MASTER
    max_jobs: int = 2

    def __post_init__(self) -> None:
        size = self.max_upload_mb
        if isinstance(size, bool) or not isinstance(size, (int, float)) or not math.isfinite(size) or size <= 0:
            raise ConfigError(f"SO_PORTAL_MAX_UPLOAD_MB must be a number of megabytes above 0 (got {size!r}).")
        jobs = self.max_jobs
        if isinstance(jobs, bool) or not isinstance(jobs, int) or jobs < 1:
            raise ConfigError(f"SO_PORTAL_MAX_JOBS must be a whole number of 1 or more (got {jobs!r}).")
        object.__setattr__(self, "amazon_master", Path(self.amazon_master))

    @property
    def max_upload_bytes(self) -> int:
        return max(1, int(self.max_upload_mb * MB))

    @classmethod
    def from_env(cls, environ: Mapping[str, str] | None = None) -> Settings:
        """Settings from SO_PORTAL_MAX_UPLOAD_MB, SO_PORTAL_AMAZON_MASTER and SO_PORTAL_MAX_JOBS.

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
        return cls(**values)  # type: ignore[arg-type]


def _value(env: Mapping[str, str], name: str) -> str | None:
    value = env.get(name, "").strip()
    return value or None
