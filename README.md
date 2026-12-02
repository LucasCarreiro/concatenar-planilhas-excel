# excel-merge

[![CI](https://github.com/LucasCarreiro/excel-merge/actions/workflows/ci.yml/badge.svg)](https://github.com/LucasCarreiro/excel-merge/actions/workflows/ci.yml)
[![Python](https://img.shields.io/badge/python-3.10%20%7C%203.11%20%7C%203.12%20%7C%203.13-blue)](pyproject.toml)
[![License: MIT](https://img.shields.io/badge/license-MIT-green)](LICENSE)
[![Code style: Ruff](https://img.shields.io/endpoint?url=https://raw.githubusercontent.com/astral-sh/ruff/main/assets/badge/v2.json)](https://github.com/astral-sh/ruff)
[![Checked with mypy](https://img.shields.io/badge/mypy-strict-2a6db2)](https://mypy-lang.org/)

**Merge dozens of Excel spreadsheets into one file with a single command.**

Daily reports, monthly exports, one workbook per store or per sales rep:
combining them by copy and paste is slow and error-prone. `excel-merge` finds
the files, reads them and stacks every row into one clean `.xlsx` or `.csv`.

```console
$ excel-merge reports/ --add-source
INFO: Read sales_day_1.xlsx [Sales]: 4 row(s)
INFO: Read sales_day_2.xlsx [Sales]: 4 row(s)
INFO: Read sales_day_10.xlsx [Sales]: 4 row(s)
INFO: Merged 3 sheet(s) from 3 file(s): 12 row(s) saved to merged.xlsx
```

## Features

- **Flexible input**: files, folders or wildcard patterns (`"exports/*.xlsx"`, also on Windows), with `.xlsx`, `.xlsm` and legacy `.xls` support.
- **Predictable order**: files are merged in natural order, so `day_2` comes before `day_10`.
- **Sheet selection**: the first sheet (default), a sheet by name, or every sheet of every file.
- **Traceability**: optional `source_file` and `source_sheet` columns show where each row came from.
- **Safe by default**: columns are matched by header name, mismatched headers trigger a warning, Excel lock files are skipped, and the output is never merged back in on a re-run.
- **Ready-to-use output**: `.xlsx` with a frozen header row, filters and sized columns, or `.csv` for data beyond Excel's 1,048,576-row limit.
- **Helpful errors**: missing sheets (listing the ones that exist), unreadable files (by name) and an output file left open in Excel.
- **Library too**: a small, fully typed Python API.

## Installation

Requires Python 3.10 or newer.

```bash
pipx install git+https://github.com/LucasCarreiro/excel-merge.git
```

or, with pip:

```bash
pip install git+https://github.com/LucasCarreiro/excel-merge.git
```

## Usage

```bash
# Every spreadsheet in a folder
excel-merge reports/ -o merged.xlsx

# Specific files, reading the "Sales" sheet of each one
excel-merge jan.xlsx feb.xlsx mar.xlsx --sheet Sales

# Every sheet of every file, including subfolders, saved as CSV
excel-merge reports/ --all-sheets --recursive -o merged.csv

# Wildcards (keep the quotes) and a column showing each row's origin
excel-merge "exports/*.xls" --add-source
```

Running `excel-merge` with no arguments merges every spreadsheet in the
current folder into `merged.xlsx`.

| Option | Default | Description |
|---|---|---|
| `INPUT ...` | current folder | Files, folders or wildcard patterns to merge |
| `-o`, `--output PATH` | `merged.xlsx` | File to create; use a `.csv` extension for CSV |
| `--sheet NAME` | first sheet | Read the sheet with this name from every file |
| `--all-sheets` | off | Read every sheet of every file |
| `--add-source` | off | Add `source_file` and `source_sheet` columns |
| `-r`, `--recursive` | off | Also look inside subfolders |
| `-q`, `--quiet` | off | Only print warnings and errors |
| `-v`, `--verbose` | off | Print debugging details |
| `--version` | | Show the version and exit |

The command exits with status `0` on success and `1` on error, so it can be
used in scripts and scheduled tasks.

### Example output

| source_file | source_sheet | date | store | product | quantity | unit_price |
|---|---|---|---|---|--:|--:|
| sales_day_1.xlsx | Sales | 2026-01-01 | Mall | Coffee | 8 | 6.50 |
| sales_day_1.xlsx | Sales | 2026-01-01 | Downtown | Croissant | 18 | 8.00 |
| … | | | | | | |
| sales_day_10.xlsx | Sales | 2026-01-10 | … | … | … | … |

> [!TIP]
> If one file has a column the others don't, its rows are still merged and the
> other files get blank cells in that column. `excel-merge` warns you when this
> happens, which usually points to a typo in a header.

## Python API

```python
from excel_merge import find_spreadsheets, merge_tables, read_spreadsheet, write_output

files = find_spreadsheets(["reports/"], recursive=True)
tables = [table for path in files for table in read_spreadsheet(path, sheet="Sales")]
merged = merge_tables(tables, add_source=True)  # a pandas DataFrame

write_output(merged, "merged.xlsx")
```

## How it works

1. **Find** the spreadsheets: folders are scanned, wildcards expanded, lock files and the output file skipped.
2. **Read** each workbook with `pandas.read_excel`, one DataFrame per sheet.
3. **Stack** the DataFrames with `pandas.concat`, matching columns by header name.
4. **Save** the result with `DataFrame.to_excel` (or `to_csv`).

New to Python or pandas? [`examples/minimal_example.py`](examples/minimal_example.py)
shows these same steps in a few lines, explained line by line.

## Try it with sample data

```bash
git clone https://github.com/LucasCarreiro/excel-merge.git
cd excel-merge
pip install .
python examples/generate_sample.py
excel-merge examples/sample_data --add-source
```

## Development

```bash
pip install -e ".[dev]"
pre-commit install

ruff check . && ruff format --check .   # lint and formatting
mypy                                    # strict type checking
pytest --cov                            # tests with coverage
```

See [CONTRIBUTING.md](CONTRIBUTING.md) for details.

### Project structure

```
excel-merge/
├── src/excel_merge/
│   ├── __init__.py          # public API and version
│   ├── __main__.py          # python -m excel_merge
│   ├── cli.py               # command-line interface
│   └── core.py              # find, read, merge and save
├── tests/                   # pytest suite, including a real .xls fixture
├── examples/
│   ├── minimal_example.py   # the core idea, explained line by line
│   └── generate_sample.py   # creates sample spreadsheets
├── .github/workflows/ci.yml # lint, type check, tests (Linux/Windows/macOS), build
├── CHANGELOG.md
├── CONTRIBUTING.md
├── LICENSE
└── pyproject.toml
```

## License

[MIT](LICENSE) © Lucas Carreiro
