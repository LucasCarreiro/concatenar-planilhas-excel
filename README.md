# Excel Spreadsheet Merger

[![Tests](https://github.com/LucasCarreiro/concatenar-planilhas-excel/actions/workflows/tests.yml/badge.svg)](https://github.com/LucasCarreiro/concatenar-planilhas-excel/actions/workflows/tests.yml)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)

Merge dozens of Excel files into a single spreadsheet with one command.

Daily reports, monthly exports, one file per store or per sales rep: copying
and pasting them into one sheet by hand is slow and easy to get wrong. This
Python script (built on pandas) finds the files, reads them and stacks every
row into one clean `.xlsx` or `.csv` file.

New to Python? [`examples/minimal_example.py`](examples/minimal_example.py)
shows the core idea in a few lines, explained line by line.

## Features

- Merge `.xlsx`, `.xlsm` and `.xls` files, given as files, folders or wildcard patterns (`"reports/*.xlsx"`)
- Files are merged in natural order: `day_2` comes before `day_10`
- Read the first sheet, a sheet by name, or every sheet in every file
- Optional `source_file` and `source_sheet` columns show where each row came from
- Columns are matched by header name, and you get a warning when a file's headers don't match the others
- Save as `.xlsx` (header row frozen, filters on, columns sized to fit) or `.csv` for data beyond Excel's 1,048,576-row limit
- Skips Excel's temporary lock files (`~$report.xlsx`) and never merges its own previous output back in
- Clear error messages: missing sheet (with the list of sheets that do exist), unreadable file, output file open in Excel

## Getting started

Requires Python 3.10 or newer.

```bash
git clone https://github.com/LucasCarreiro/concatenar-planilhas-excel.git
cd concatenar-planilhas-excel
pip install -r requirements.txt
```

Try it with sample data:

```bash
python examples/generate_sample.py
python merge_spreadsheets.py examples/sample_data --add-source
```

```
INFO: Read sales_day_1.xlsx [Sales]: 4 row(s)
INFO: Read sales_day_2.xlsx [Sales]: 4 row(s)
INFO: Read sales_day_10.xlsx [Sales]: 4 row(s)
INFO: Merged 3 sheet(s) from 3 file(s): 12 row(s) saved to merged.xlsx
```

| source_file | source_sheet | date | store | product | quantity | unit_price |
|---|---|---|---|---|--:|--:|
| sales_day_1.xlsx | Sales | 2026-01-01 | Mall | Coffee | 8 | 6.50 |
| sales_day_1.xlsx | Sales | 2026-01-01 | Downtown | Croissant | 18 | 8.00 |
| ... | | | | | | |
| sales_day_10.xlsx | Sales | 2026-01-10 | ... | ... | ... | ... |

## Usage

```bash
# Every spreadsheet in a folder
python merge_spreadsheets.py reports/ -o merged.xlsx

# Specific files, reading the "Sales" sheet of each one
python merge_spreadsheets.py jan.xlsx feb.xlsx mar.xlsx --sheet Sales

# Every sheet of every file, including subfolders, saved as CSV
python merge_spreadsheets.py reports/ --all-sheets --recursive -o merged.csv

# Wildcards work on Windows too (keep the quotes)
python merge_spreadsheets.py "exports/*.xls" --add-source
```

Run without arguments to merge every spreadsheet in the current folder into
`merged.xlsx`.

| Option | Default | Description |
|---|---|---|
| `INPUT ...` | current folder | Files, folders or wildcard patterns to merge |
| `-o`, `--output` | `merged.xlsx` | File to create; use `.csv` for CSV |
| `--sheet NAME` | first sheet | Read the sheet with this name from every file |
| `--all-sheets` | off | Read every sheet of every file |
| `--add-source` | off | Add `source_file` and `source_sheet` columns |
| `-r`, `--recursive` | off | Also look inside subfolders |

## How it works

1. **Find** the spreadsheets: folders are scanned, wildcards expanded, lock files and the output file skipped.
2. **Read** each file with `pandas.read_excel`, one table (DataFrame) per sheet.
3. **Stack** the tables with `pandas.concat`, matching columns by header name.
4. **Save** the result with `DataFrame.to_excel` (or `to_csv`).

The same four steps, with nothing else around them, are in
[`examples/minimal_example.py`](examples/minimal_example.py), commented line by line.

> **Tip:** if a file has a column that the others don't, its rows still get
> merged and the other files get blank cells in that column. The script
> warns you when this happens so you can check for typos in the headers.

## Running the tests

```bash
pip install -r requirements-dev.txt
pytest
```

## Project structure

```
├── merge_spreadsheets.py       # the tool: find, read, merge, save
├── examples/
│   ├── minimal_example.py      # the core idea in a few lines, explained line by line
│   └── generate_sample.py      # creates sample spreadsheets to try it with
├── tests/
│   ├── test_merge_spreadsheets.py
│   └── fixtures/legacy.xls     # small .xls file to test the old Excel format
├── requirements.txt
├── requirements-dev.txt
└── LICENSE
```

## License

Released under the [MIT License](LICENSE).
