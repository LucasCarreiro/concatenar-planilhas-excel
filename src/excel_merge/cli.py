"""Command-line interface: ``excel-merge INPUT ... -o OUTPUT``."""

from __future__ import annotations

import argparse
import logging
from collections.abc import Sequence
from pathlib import Path

from excel_merge import __version__
from excel_merge.core import (
    SOURCE_FILE_COLUMN,
    SOURCE_SHEET_COLUMN,
    SheetNotFoundError,
    Table,
    find_spreadsheets,
    merge_tables,
    read_spreadsheet,
    write_output,
)

logger = logging.getLogger("excel_merge")

OUTPUT_SUFFIXES = {".xlsx", ".csv"}


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="excel-merge",
        description="Merge Excel spreadsheets (.xlsx, .xlsm, .xls) into a single file.",
        epilog=(
            "examples:\n"
            "  excel-merge reports/ -o merged.xlsx\n"
            "  excel-merge jan.xlsx feb.xlsx --sheet Sales --add-source\n"
            '  excel-merge "exports/*.xls" --recursive -o merged.csv'
        ),
        formatter_class=argparse.RawDescriptionHelpFormatter,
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
        help=f"add {SOURCE_FILE_COLUMN!r} and {SOURCE_SHEET_COLUMN!r} columns "
        "showing where each row came from",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="also look inside subfolders",
    )
    verbosity = parser.add_mutually_exclusive_group()
    verbosity.add_argument(
        "-q", "--quiet", action="store_true", help="only print warnings and errors"
    )
    verbosity.add_argument("-v", "--verbose", action="store_true", help="print debugging details")
    parser.add_argument("--version", action="version", version=f"%(prog)s {__version__}")
    return parser


def main(argv: Sequence[str] | None = None) -> int:
    """Run the command line and return the exit code (0 on success)."""
    args = build_parser().parse_args(argv)

    handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter("%(levelname)s: %(message)s"))
    logger.addHandler(handler)
    logger.setLevel(
        logging.WARNING if args.quiet else logging.DEBUG if args.verbose else logging.INFO
    )
    try:
        return _run(args)
    finally:
        logger.removeHandler(handler)


def _run(args: argparse.Namespace) -> int:
    output: Path = args.output
    if output.suffix.lower() not in OUTPUT_SUFFIXES:
        output = output.with_name(output.name + ".xlsx")

    try:
        # Exclude the output so running the command twice doesn't merge
        # the previous result back in.
        files = find_spreadsheets(args.inputs, recursive=args.recursive, exclude=[output])
        if not files:
            raise ValueError(f"No Excel files found in: {', '.join(map(str, args.inputs))}")

        tables: list[Table] = []
        for path in files:
            tables.extend(_read(path, sheet=args.sheet, all_sheets=args.all_sheets))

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


def _read(path: Path, *, sheet: str | None, all_sheets: bool) -> list[Table]:
    try:
        tables = read_spreadsheet(path, sheet=sheet, all_sheets=all_sheets)
    except SheetNotFoundError:
        raise
    except Exception as error:  # corrupted file, wrong format, etc.
        raise ValueError(f"Couldn't read {path}: {error}") from error
    for table in tables:
        logger.info("Read %s: %d row(s)", table.label, len(table.data))
    return tables
