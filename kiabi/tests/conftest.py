import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS))

PROJECT = TESTS.parent
SAMPLES = {"FKS27SDBROD": PROJECT / "FKS27SDBROD@EA1601.xlsx", "FSW26PBAGGY": PROJECT / "FSW26PBAGGY.xlsx"}


@pytest.fixture(scope="session")
def sample():
    """sample(style) -> the path of the user's real file of that style (read only); skips when it is missing."""
    def find(style: str) -> Path:
        if not SAMPLES[style].is_file():
            pytest.skip(f"sample file missing: {SAMPLES[style]}")
        return SAMPLES[style]
    return find
