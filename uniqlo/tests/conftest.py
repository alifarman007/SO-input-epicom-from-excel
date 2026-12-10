import sys
from pathlib import Path

import pytest

TESTS = Path(__file__).resolve().parent
sys.path.insert(0, str(TESTS))

PROJECT = TESTS.parent
INPUT = PROJECT / "data" / "input"
RM_FILE = INPUT / "RawMaterialOrderListReport - 2026-12-10T132345.195 1.xlsx"
FG_FILE = INPUT / "FinishedGoodsOrderList (97) 1.xls"


@pytest.fixture(scope="session")
def real_files() -> tuple[Path, Path]:
    """The real sample exports (read only; tests never write into data/ or output/)."""
    for path in (RM_FILE, FG_FILE):
        if not path.is_file():
            pytest.skip(f"sample file missing: {path}")
    return RM_FILE, FG_FILE


@pytest.fixture(scope="session")
def real_report(real_files):
    from uniqlo_so import extract_orders

    return extract_orders(*real_files)
