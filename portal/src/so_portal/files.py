"""Small JSON files on the server (the Epicoms test store, Kontoor's exception styles): read, and written whole or not at
all."""

from __future__ import annotations

import json
import os
import threading
import time
from pathlib import Path
from typing import Any

RETRIES = 20                                     # Windows: a file another program has open cannot be replaced at once


def _patiently(action: Any) -> Any:
    """``action()``, tried again for a moment when Windows refuses it because another program (a virus scanner, an
    editor) has the file open; the portal's own threads never collide, as they hold a lock."""
    for attempt in range(RETRIES):
        try:
            return action()
        except PermissionError:
            if attempt == RETRIES - 1:
                raise
            time.sleep(0.05)
    return None


def read_json(path: Path) -> Any:
    return json.loads(_patiently(lambda: path.read_text(encoding="utf-8")))


def write_json(path: Path, data: Any, *, indent: int | None = None) -> None:
    """Write the file whole or not at all (a temporary file next to it, then renamed)."""
    path.parent.mkdir(parents=True, exist_ok=True)
    temporary = path.with_name(f".{path.name}.{os.getpid()}.{threading.get_ident()}.tmp")
    text = json.dumps(data, ensure_ascii=False, allow_nan=False, indent=indent,
                      separators=None if indent else (",", ":"))
    try:
        temporary.write_text(text, encoding="utf-8")
        _patiently(lambda: os.replace(temporary, path))
    finally:
        if temporary.exists():
            temporary.unlink(missing_ok=True)
