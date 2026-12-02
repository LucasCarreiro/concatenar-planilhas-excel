"""Create a few fake daily sales spreadsheets to try the merge with.

Usage:
    python examples/generate_sample.py
    python merge_spreadsheets.py examples/sample_data --add-source
"""

from __future__ import annotations

import random
import sys
from datetime import date, timedelta
from pathlib import Path

import pandas as pd

OUTPUT_DIR = Path(__file__).with_name("sample_data")
STORES = ["Downtown", "Airport", "Mall"]
PRODUCTS = {"Coffee": 6.5, "Croissant": 8.0, "Juice": 7.25, "Sandwich": 14.9}
DAYS = [1, 2, 10]  # day 10 shows that files are merged in natural order


def build_day(day: int, rng: random.Random) -> pd.DataFrame:
    when = date(2026, 1, 1) + timedelta(days=day - 1)
    rows = [
        {
            "date": when,
            "store": rng.choice(STORES),
            "product": product,
            "quantity": rng.randint(1, 40),
            "unit_price": price,
        }
        for product, price in PRODUCTS.items()
    ]
    return pd.DataFrame(rows)


def main() -> int:
    output_dir = Path(sys.argv[1]) if len(sys.argv) > 1 else OUTPUT_DIR
    output_dir.mkdir(parents=True, exist_ok=True)
    rng = random.Random(42)

    for day in DAYS:
        path = output_dir / f"sales_day_{day}.xlsx"
        build_day(day, rng).to_excel(path, index=False, sheet_name="Sales")
        print(f"Created {path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
