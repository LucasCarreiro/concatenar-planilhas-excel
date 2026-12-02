from __future__ import annotations

from pathlib import Path

import pytest

from helpers import FIXTURES


@pytest.fixture
def legacy_xls() -> Path:
    """A real .xls file (Excel 97-2003) with a "Sales" sheet and quantities 3 and 5."""
    return FIXTURES / "legacy.xls"
