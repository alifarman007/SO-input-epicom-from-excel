import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS))

PROJECT = TESTS.parent
AEX_FILE = PROJECT / "input" / "FL 3250-WN CORE DENIM SHORT - 10105330 - EPIC DESIGNERS LTD 10 27 2026 Final.xlsx"


@pytest.fixture(scope="session")
def aex_file() -> Path:
    """The real AEX file (read only; tests never write into input/ or output/)."""
    if not AEX_FILE.is_file():
        pytest.skip(f"sample file missing: {AEX_FILE}")
    return AEX_FILE
