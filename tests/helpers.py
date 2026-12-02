from __future__ import annotations

from pathlib import Path
from typing import Any

import pandas as pd

FIXTURES = Path(__file__).parent / "fixtures"


def write_xlsx(path: Path, sheets: dict[str, Any]) -> Path:
    """Write ``{sheet_name: data}`` to an .xlsx file and return its path."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, data in sheets.items():
            pd.DataFrame(data).to_excel(writer, sheet_name=name, index=False)
    return path


def sales(*quantities: int) -> dict[str, list[Any]]:
    """A tiny sales table with one row per quantity."""
    return {"product": [f"p{i}" for i in range(len(quantities))], "quantity": list(quantities)}
