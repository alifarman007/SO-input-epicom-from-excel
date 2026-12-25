import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS))

PROJECT = TESTS.parent
SAMPLE = PROJECT / "EPIC GARMENTS DWC LLC_MAG W_F27_12-22-27 (to central team 12-23-26) 1_Stage1-Initial.xlsx"


@pytest.fixture(scope="session")
def sample_file() -> Path:
    """The real Academy Order Commit file; read only, never copied."""
    if not SAMPLE.is_file():
        pytest.skip(f"sample file missing: {SAMPLE}")
    return SAMPLE


@pytest.fixture(scope="session")
def report(sample_file):
    from academy_so import extract_orders

    return extract_orders(sample_file)
