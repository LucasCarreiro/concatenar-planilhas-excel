"""Merge many Excel spreadsheets (.xlsx, .xlsm, .xls) into a single file."""

from excel_merge.core import (
    EXCEL_MAX_ROWS,
    SUPPORTED_EXTENSIONS,
    SheetNotFoundError,
    Table,
    find_spreadsheets,
    merge_tables,
    read_spreadsheet,
    write_output,
)

__version__ = "1.0.0"

__all__ = [
    "EXCEL_MAX_ROWS",
    "SUPPORTED_EXTENSIONS",
    "SheetNotFoundError",
    "Table",
    "__version__",
    "find_spreadsheets",
    "merge_tables",
    "read_spreadsheet",
    "write_output",
]
