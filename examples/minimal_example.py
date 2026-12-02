# The simplest possible version of the merge, explained line by line.
#
# Use this file to learn how it works. For real work, use the excel-merge
# command, which finds the files for you and handles the edge cases.
#
# How to run it (from the project folder):
#   pip install pandas openpyxl
#   python examples/generate_sample.py   <- creates the sample files used below
#   python examples/minimal_example.py

# pandas is the library that reads and writes spreadsheets.
import pandas as pd

# 1. The files you want to merge: name plus extension.
#    Add as many as you need, separated by commas.
files = [
    "examples/sample_data/sales_day_1.xlsx",
    "examples/sample_data/sales_day_2.xlsx",
]

# 2. Which sheet to read inside each file.
#    Use 0 for the first sheet, or write its name in quotes, e.g. "Sales".
sheet = 0

# 3. The name of the file that will be created.
output = "merged_minimal.xlsx"

# Read each file into a table (pandas calls it a DataFrame) and keep them in a list.
# engine="openpyxl" names the library that opens .xlsx files.
tables = []
for file in files:
    table = pd.read_excel(file, sheet_name=sheet, engine="openpyxl")
    tables.append(table)

# Stack the tables on top of each other. Columns are matched by their header,
# and ignore_index=True renumbers the rows 0, 1, 2... in the result.
merged = pd.concat(tables, ignore_index=True)

# Save the result. index=False stops pandas from writing the row numbers as a column.
merged.to_excel(output, index=False)

print(f"Merged {len(files)} files ({len(merged)} rows) into {output}")
