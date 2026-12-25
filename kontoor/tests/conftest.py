"""Fixtures: the sample files (a test is skipped when one is missing)."""

from __future__ import annotations

import pytest

from helpers import MASTER_FILE, PO_2506, PO_2507


@pytest.fixture(scope="session")
def files():
    """(master file, PO file 2507, PO file 2506) as bytes."""
    for path in (MASTER_FILE, PO_2507, PO_2506):
        if not path.is_file():
            pytest.skip(f"sample file missing: {path}")
    return tuple(path.read_bytes() for path in (MASTER_FILE, PO_2507, PO_2506))
