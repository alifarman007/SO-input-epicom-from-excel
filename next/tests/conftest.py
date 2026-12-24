import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS))

PROJECT = TESTS.parent
SAMPLE = PROJECT / "D05273_NSL Bangladesh_NXTB1373244 1.xlsx"


@pytest.fixture(scope="session")
def sample():
    """The path of the user's real file (read only); skips when it is missing."""
    if not SAMPLE.is_file():
        pytest.skip(f"sample file missing: {SAMPLE}")
    return SAMPLE
