"""Merge many Excel spreadsheets (.xlsx, .xlsm, .xls) into a single file.

Point it at files, folders or wildcard patterns and it stacks every table
into one spreadsheet, in natural file-name order (day_2 before day_10).

Usage:
    python merge_spreadsheets.py reports/ -o merged.xlsx
    python merge_spreadsheets.py jan.xlsx feb.xlsx --sheet Sales --add-source
    python merge_spreadsheets.py "exports/*.xls" -o merged.csv
"""

from __future__ import annotations

import argparse
import glob
import io
import logging
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Sequence

import pandas as pd

logger = logging.getLogger(__name__)

SUPPORTED_EXTENSIONS = {".xlsx", ".xlsm", ".xls"}

# Excel can't hold more rows than this in one sheet (header included).
EXCEL_MAX_ROWS = 1_048_576

SOURCE_FILE_COLUMN = "source_file"
SOURCE_SHEET_COLUMN = "source_sheet"


class SheetNotFoundError(ValueError):
    """The requested sheet doesn't exist in a workbook."""


@dataclass
class Table:
    """One sheet read from one file."""

    path: Path
    sheet: str
    data: pd.DataFrame


def natural_key(path: Path) -> list:
    """Sort key that puts "day_2.xlsx" before "day_10.xlsx"."""
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", str(path))]


def find_spreadsheets(
    inputs: Iterable[str | Path],
    recursive: bool = False,
    exclude: Iterable[str | Path] = (),
) -> list[Path]:
    """Expand files, folders and wildcard patterns into a list of spreadsheets.

    Folders are scanned for supported files (subfolders too when ``recursive``).
    Excel lock files (~$name.xlsx) and anything in ``exclude`` are skipped, and
    each file is listed only once.
    """
    excluded = {Path(path).resolve() for path in exclude}
    found: list[Path] = []
    seen: set[Path] = set()

    for item in inputs:
        path = Path(item)
        if path.is_dir():
            pattern = "**/*" if recursive else "*"
            candidates = sorted((p for p in path.glob(pattern) if p.is_file()), key=natural_key)
        elif path.is_file():
            if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
                raise ValueError(
                    f"{path} is not an Excel file "
                    f"(supported: {', '.join(sorted(SUPPORTED_EXTENSIONS))})"
                )
            candidates = [path]
        elif any(char in str(item) for char in "*?["):
            # Windows shells don't expand wildcards, so do it here.
            candidates = sorted(
                (Path(p) for p in glob.glob(str(item), recursive=True) if Path(p).is_file()),
                key=natural_key,
            )
        else:
            raise FileNotFoundError(f"Not found: {item}")

        for candidate in candidates:
            resolved = candidate.resolve()
            if (
                candidate.suffix.lower() in SUPPORTED_EXTENSIONS
                and not candidate.name.startswith("~$")
                and resolved not in excluded
                and resolved not in seen
            ):
                seen.add(resolved)
                found.append(candidate)

    return found


def read_spreadsheet(
    path: str | Path, sheet: str | None = None, all_sheets: bool = False
) -> list[Table]:
    """Read the first sheet of ``path``, the sheet named ``sheet``, or every sheet."""
    path = Path(path)
    with pd.ExcelFile(path) as workbook:
        if all_sheets:
            names = list(workbook.sheet_names)
        elif sheet is not None:
            if sheet not in workbook.sheet_names:
                raise SheetNotFoundError(
                    f'{path.name} has no sheet named "{sheet}". '
                    f"Sheets in this file: {', '.join(map(str, workbook.sheet_names))}"
                )
            names = [sheet]
        else:
            names = list(workbook.sheet_names[:1])
        return [Table(path, str(name), workbook.parse(name)) for name in names]


def merge_tables(tables: Sequence[Table], add_source: bool = False) -> pd.DataFrame:
    """Stack the tables into one DataFrame.

    Columns are matched by header name, so files may list them in a different
    order. A warning is logged when a file's headers differ from the first
    file's, because the missing cells will come out blank.
    """
    parts: list[pd.DataFrame] = []
    reference: Table | None = None

    for table in tables:
        if table.data.empty:
            logger.info("Skipping %s: no data rows.", _label(table))
            continue

        if reference is None:
            reference = table
        else:
            _warn_on_column_differences(reference, table)

        data = table.data
        if add_source:
            data = data.copy()
            data.insert(0, SOURCE_SHEET_COLUMN, table.sheet)
            data.insert(0, SOURCE_FILE_COLUMN, table.path.name)
        parts.append(data)

    if not parts:
        raise ValueError("Nothing to merge: every sheet was empty.")
    return pd.concat(parts, ignore_index=True, sort=False)


def write_output(data: pd.DataFrame, output: str | Path) -> Path:
    """Save ``data`` as .xlsx, or as .csv when ``output`` ends in .csv."""
    output = Path(output)
    if output.suffix.lower() == ".csv":
        # utf-8-sig lets Excel open accented characters (ç, ã, é) correctly.
        data.to_csv(output, index=False, encoding="utf-8-sig")
        return output

    if len(data) + 1 > EXCEL_MAX_ROWS:
        raise ValueError(
            f"The merged data has {len(data):,} rows, more than an Excel sheet can "
            f"hold ({EXCEL_MAX_ROWS - 1:,}). Save it as .csv instead, e.g. -o merged.csv"
        )

    # Build the workbook in memory first so a failure never leaves a
    # half-written file behind.
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        data.to_excel(writer, index=False, sheet_name="Merged")
        _format_sheet(writer.sheets["Merged"], data)
    output.write_bytes(buffer.getvalue())
    return output


def _label(table: Table) -> str:
    return f"{table.path.name} [{table.sheet}]"


def _warn_on_column_differences(reference: Table, table: Table) -> None:
    expected = [str(c) for c in reference.data.columns]
    actual = [str(c) for c in table.data.columns]
    missing = [c for c in expected if c not in actual]
    extra = [c for c in actual if c not in expected]
    if missing or extra:
        details = []
        if missing:
            details.append(f"missing {_short_list(missing)}")
        if extra:
            details.append(f"extra {_short_list(extra)}")
        logger.warning(
            "%s has different columns than %s: %s.",
            _label(table),
            _label(reference),
            "; ".join(details),
        )


def _short_list(items: list[str], limit: int = 5) -> str:
    shown = ", ".join(f'"{item}"' for item in items[:limit])
    return shown + (f" and {len(items) - limit} more" if len(items) > limit else "")


def _format_sheet(worksheet, data: pd.DataFrame, sample_rows: int = 1000) -> None:
    """Freeze the header row, add filters and size columns to their contents."""
    worksheet.freeze_panes = "A2"
    if len(data.columns):
        worksheet.auto_filter.ref = worksheet.dimensions
    sample = data.head(sample_rows)
    for position, column in enumerate(data.columns, start=1):
        longest = max([len(str(column))] + [len(str(value)) for value in sample[column]])
        letter = worksheet.cell(row=1, column=position).column_letter
        worksheet.column_dimensions[letter].width = min(longest + 2, 60)


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Merge Excel spreadsheets (.xlsx, .xlsm, .xls) into a single file.",
    )
    parser.add_argument(
        "inputs",
        nargs="*",
        default=["."],
        metavar="INPUT",
        help="files, folders or wildcard patterns to merge (default: current folder)",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=Path("merged.xlsx"),
        help="file to create, .xlsx or .csv (default: %(default)s)",
    )
    sheets = parser.add_mutually_exclusive_group()
    sheets.add_argument(
        "--sheet",
        metavar="NAME",
        help="read the sheet with this name from every file (default: first sheet)",
    )
    sheets.add_argument(
        "--all-sheets",
        action="store_true",
        help="read every sheet of every file",
    )
    parser.add_argument(
        "--add-source",
        action="store_true",
        help=f'add "{SOURCE_FILE_COLUMN}" and "{SOURCE_SHEET_COLUMN}" columns '
        "showing where each row came from",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="also look inside subfolders",
    )
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None) -> int:
    logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
    args = parse_args(argv)

    output = args.output
    if output.suffix.lower() not in {".xlsx", ".csv"}:
        output = output.with_name(output.name + ".xlsx")

    try:
        # Exclude the output so running the script twice doesn't merge
        # the previous result back in.
        files = find_spreadsheets(args.inputs, recursive=args.recursive, exclude=[output])
        if not files:
            raise ValueError(f"No Excel files found in: {', '.join(map(str, args.inputs))}")

        tables: list[Table] = []
        for path in files:
            try:
                read = read_spreadsheet(path, sheet=args.sheet, all_sheets=args.all_sheets)
            except SheetNotFoundError:
                raise
            except Exception as error:  # corrupted file, wrong format, etc.
                raise ValueError(f"Couldn't read {path}: {error}") from error
            for table in read:
                logger.info("Read %s: %d row(s)", _label(table), len(table.data))
            tables.extend(read)

        merged = merge_tables(tables, add_source=args.add_source)
        write_output(merged, output)
    except PermissionError:
        logger.error("Can't write %s. Is it open in Excel? Close it and try again.", output)
        return 1
    except (FileNotFoundError, ValueError) as error:
        logger.error("%s", error)
        return 1

    logger.info(
        "Merged %d sheet(s) from %d file(s): %d row(s) saved to %s",
        len(tables),
        len(files),
        len(merged),
        output,
    )
    return 0


if __name__ == "__main__":
    sys.exit(main())
