# Changelog

All notable changes to this project are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [1.0.0] - 2026-12-02

First packaged release. The tutorial script becomes an installable command-line
tool and Python library.

### Added

- `excel-merge` command (also available as `python -m excel_merge`).
- Inputs can be files, folders or wildcard patterns, including on Windows.
- Natural file order (`day_2` before `day_10`); Excel lock files (`~$...`) are skipped
  and the output file is never merged back in.
- `--sheet`, `--all-sheets`, `--recursive`, `--add-source`, `--quiet`, `--verbose`
  and `--version` options.
- Warning when a file's column headers differ from the first file's.
- `.xlsx` output with a frozen header row, filters and sized columns.
- `.csv` output (UTF-8 with BOM, so Excel shows accented characters correctly).
- Clear error when the data exceeds Excel's row limit.
- Support for legacy `.xls` workbooks (read with the fast `calamine` engine).
- Typed Python API: `find_spreadsheets`, `read_spreadsheet`, `merge_tables`, `write_output`.
- Test suite, type checking, linting and CI on Linux, Windows and macOS.

### Changed

- Project renamed to **excel-merge** and translated to English.
- The beginner, line-by-line walkthrough now lives in `examples/minimal_example.py`.

### Fixed

- A `sheat_name` typo made the second spreadsheet fail to load.

## [0.1.0] - 2022-10-24

### Added

- Tutorial script, commented line by line, that merges spreadsheets with pandas.

[Unreleased]: https://github.com/LucasCarreiro/excel-merge/compare/v1.0.0...HEAD
[1.0.0]: https://github.com/LucasCarreiro/excel-merge/releases/tag/v1.0.0
