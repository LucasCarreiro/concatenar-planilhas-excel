"""Find, read, merge and save Excel spreadsheets."""

from __future__ import annotations

import glob
import io
import logging
import re
from collections.abc import Iterable, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd

logger = logging.getLogger(__name__)

SUPPORTED_EXTENSIONS = frozenset({".xlsx", ".xlsm", ".xls"})

#: Maximum number of rows in one Excel sheet, header row included.
EXCEL_MAX_ROWS = 1_048_576

SOURCE_FILE_COLUMN = "source_file"
SOURCE_SHEET_COLUMN = "source_sheet"

_WILDCARD_CHARS = frozenset("*?[")


class SheetNotFoundError(ValueError):
    """The requested sheet doesn't exist in a workbook."""


@dataclass(frozen=True)
class Table:
    """One sheet read from one workbook."""

    path: Path
    sheet: str
    data: pd.DataFrame

    @property
    def label(self) -> str:
        """Human-readable name, e.g. ``sales.xlsx [Jan]``."""
        return f"{self.path.name} [{self.sheet}]"


def natural_key(path: Path) -> list[Any]:
    """Sort key that puts ``day_2.xlsx`` before ``day_10.xlsx``."""
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", str(path))]


def find_spreadsheets(
    inputs: Iterable[str | Path],
    *,
    recursive: bool = False,
    exclude: Iterable[str | Path] = (),
) -> list[Path]:
    """Expand files, folders and wildcard patterns into a list of spreadsheets.

    Folders are scanned for supported files (subfolders too when ``recursive``
    is true). Excel lock files (``~$name.xlsx``) and paths in ``exclude`` are
    skipped, and each file is listed only once.

    Raises:
        FileNotFoundError: An input doesn't exist and isn't a wildcard pattern.
        ValueError: A file given explicitly isn't an Excel file.
    """
    excluded = {Path(path).resolve() for path in exclude}
    found: list[Path] = []
    seen: set[Path] = set()

    for item in inputs:
        for candidate in _expand(item, recursive=recursive):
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
    path: str | Path, *, sheet: str | None = None, all_sheets: bool = False
) -> list[Table]:
    """Read the first sheet of ``path``, the sheet named ``sheet``, or every sheet.

    Raises:
        SheetNotFoundError: ``sheet`` isn't in the workbook.
    """
    path = Path(path)
    with pd.ExcelFile(path, engine=_engine_for(path)) as workbook:
        sheet_names = [str(name) for name in workbook.sheet_names]
        if all_sheets:
            names = sheet_names
        elif sheet is not None:
            if sheet not in sheet_names:
                raise SheetNotFoundError(
                    f'{path.name} has no sheet named "{sheet}". '
                    f"Sheets in this file: {', '.join(sheet_names)}"
                )
            names = [sheet]
        else:
            names = sheet_names[:1]
        return [Table(path, name, pd.read_excel(workbook, sheet_name=name)) for name in names]


def merge_tables(tables: Sequence[Table], *, add_source: bool = False) -> pd.DataFrame:
    """Stack ``tables`` into one DataFrame.

    Columns are matched by header name, so workbooks may list them in a
    different order. A warning is logged when a table's headers differ from
    the first table's, because the missing cells will come out blank. Sheets
    without data rows are skipped.

    Raises:
        ValueError: Every table is empty.
    """
    parts: list[pd.DataFrame] = []
    reference: Table | None = None

    for table in tables:
        if table.data.empty:
            logger.info("Skipping %s: no data rows.", table.label)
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
    """Save ``data`` as .xlsx, or as .csv when ``output`` ends in ``.csv``.

    Raises:
        ValueError: The data has more rows than an Excel sheet can hold.
    """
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


def _engine_for(path: Path) -> str:
    """Pick the reader explicitly so results don't change with pandas' defaults."""
    # calamine reads legacy .xls files; openpyxl handles .xlsx and .xlsm.
    return "calamine" if path.suffix.lower() == ".xls" else "openpyxl"


def _expand(item: str | Path, *, recursive: bool) -> list[Path]:
    path = Path(item)
    if path.is_dir():
        pattern = "**/*" if recursive else "*"
        return sorted((p for p in path.glob(pattern) if p.is_file()), key=natural_key)
    if path.is_file():
        if path.suffix.lower() not in SUPPORTED_EXTENSIONS:
            raise ValueError(
                f"{path} is not an Excel file "
                f"(supported: {', '.join(sorted(SUPPORTED_EXTENSIONS))})"
            )
        return [path]
    if _WILDCARD_CHARS.intersection(str(item)):
        # Windows shells don't expand wildcards, so do it here. glob.glob (unlike
        # Path.glob) also accepts absolute patterns such as C:\reports\*.xlsx.
        matches = (Path(p) for p in glob.glob(str(item), recursive=True))  # noqa: PTH207
        return sorted((p for p in matches if p.is_file()), key=natural_key)
    raise FileNotFoundError(f"Not found: {item}")


def _warn_on_column_differences(reference: Table, table: Table) -> None:
    expected = [str(column) for column in reference.data.columns]
    actual = [str(column) for column in table.data.columns]
    missing = [column for column in expected if column not in actual]
    extra = [column for column in actual if column not in expected]
    if not (missing or extra):
        return
    details = []
    if missing:
        details.append(f"missing {_short_list(missing)}")
    if extra:
        details.append(f"extra {_short_list(extra)}")
    logger.warning(
        "%s has different columns than %s: %s.", table.label, reference.label, "; ".join(details)
    )


def _short_list(items: list[str], limit: int = 5) -> str:
    shown = ", ".join(f'"{item}"' for item in items[:limit])
    return shown + (f" and {len(items) - limit} more" if len(items) > limit else "")


def _format_sheet(worksheet: Any, data: pd.DataFrame, sample_rows: int = 1000) -> None:
    """Freeze the header row, turn on filters and size columns to their contents."""
    worksheet.freeze_panes = "A2"
    if len(data.columns):
        worksheet.auto_filter.ref = worksheet.dimensions
    sample = data.head(sample_rows)
    for position, column in enumerate(data.columns, start=1):
        longest = max([len(str(column))] + [len(str(value)) for value in sample[column]])
        letter = worksheet.cell(row=1, column=position).column_letter
        worksheet.column_dimensions[letter].width = min(longest + 2, 60)
