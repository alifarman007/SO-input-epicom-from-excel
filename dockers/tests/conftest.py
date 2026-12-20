import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS))

PROJECT = TESTS.parent
SAMPLE = PROJECT / "liverpool" / "Liverpool Size Breakdown Qty rework for CIMS Update.xlsx"


@pytest.fixture(scope="session")
def sample_file() -> Path:
    """The real Liverpool Order Commit file (sheet EPIC); read only, never copied."""
    if not SAMPLE.is_file():
        pytest.skip(f"sample file missing: {SAMPLE}")
    return SAMPLE


@pytest.fixture(scope="session")
def report(sample_file):
    from dockers_so import extract_orders

    return extract_orders(sample_file)
