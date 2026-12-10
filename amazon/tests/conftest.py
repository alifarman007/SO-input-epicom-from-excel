import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS))

PROJECT = TESTS.parent
ORDER_FILE = PROJECT / "data" / "input" / "EPJ56-Nov_25_2026_1_2_1.xlsx"
MASTERS_DIR = PROJECT / "data" / "masters"


@pytest.fixture(scope="session")
def real_files() -> tuple[Path, Path]:
    """The real commit file and masters folder (read only; tests never write into data/ or output/)."""
    if not ORDER_FILE.is_file():
        pytest.skip(f"sample file missing: {ORDER_FILE}")
    if not MASTERS_DIR.is_dir() or not any(MASTERS_DIR.glob("*.xls*")):
        pytest.skip(f"no master file in {MASTERS_DIR}")
    return ORDER_FILE, MASTERS_DIR
