import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS))

PROJECT = TESTS.parent
ORDER_FILE = PROJECT / "data" / "input" / "Dunnes_order_commit_file.xlsx"
BREAKDOWN_FILE = PROJECT / "data" / "reference" / "Size brackdown PANC-00119 (2517200 MILITARY TROUSER).xlsx"


@pytest.fixture
def order_file() -> Path:
    if not ORDER_FILE.is_file():
        pytest.skip(f"sample file missing: {ORDER_FILE}")
    return ORDER_FILE


@pytest.fixture
def breakdown_file() -> Path:
    if not BREAKDOWN_FILE.is_file():
        pytest.skip(f"reference file missing: {BREAKDOWN_FILE}")
    return BREAKDOWN_FILE
