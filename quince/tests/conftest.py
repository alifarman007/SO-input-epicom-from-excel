import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS))

PROJECT = TESTS.parent
SAMPLE = PROJECT / "data" / "input" / "F1-- Forecast Epic 1202.xlsx"


@pytest.fixture(scope="session")
def sample_file() -> Path:
    """The real forecast export (Export Date 1/12/2026, units in May 27); read only."""
    if not SAMPLE.is_file():
        pytest.skip(f"sample file missing: {SAMPLE}")
    return SAMPLE


@pytest.fixture(scope="session")
def no_ratio_report(sample_file):
    """The sample without a size ratio (as uploaded, before the user types the percentages)."""
    from quince_so import extract_orders

    return extract_orders(sample_file)


@pytest.fixture(scope="session")
def image_report(sample_file):
    """The sample with the size ratio of the buyer's mail for every style."""
    from helpers import IMAGE_RATIO
    from quince_so import extract_orders

    return extract_orders(sample_file, size_ratios={"*": IMAGE_RATIO})
