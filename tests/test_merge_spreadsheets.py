import logging
from pathlib import Path

import pandas as pd
import pytest

import merge_spreadsheets as ms

FIXTURES = Path(__file__).parent / "fixtures"


def write_xlsx(path, sheets):
    """Write {sheet_name: DataFrame or dict} to an .xlsx file."""
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, data in sheets.items():
            pd.DataFrame(data).to_excel(writer, sheet_name=name, index=False)
    return path


def sales(*quantities):
    return {"product": [f"p{i}" for i in range(len(quantities))], "quantity": list(quantities)}


# --- finding files -------------------------------------------------------

def test_folder_scan_skips_lock_files_other_types_and_uses_natural_order(tmp_path):
    for name in ["day_10.xlsx", "day_2.xlsx", "day_1.XLSX", "~$day_1.xlsx", "notes.txt"]:
        (tmp_path / name).write_bytes(b"")
    names = [p.name for p in ms.find_spreadsheets([tmp_path])]
    assert names == ["day_1.XLSX", "day_2.xlsx", "day_10.xlsx"]


def test_recursive_scan(tmp_path):
    (tmp_path / "a.xlsx").write_bytes(b"")
    (tmp_path / "sub").mkdir()
    (tmp_path / "sub" / "b.xls").write_bytes(b"")
    assert len(ms.find_spreadsheets([tmp_path])) == 1
    assert len(ms.find_spreadsheets([tmp_path], recursive=True)) == 2


def test_wildcard_pattern_and_duplicates(tmp_path):
    for name in ["jan.xlsx", "feb.xlsx", "summary.csv"]:
        (tmp_path / name).write_bytes(b"")
    files = ms.find_spreadsheets([str(tmp_path / "*.xlsx"), tmp_path / "jan.xlsx"])
    assert [p.name for p in files] == ["feb.xlsx", "jan.xlsx"]


def test_excluded_output_is_never_read(tmp_path):
    (tmp_path / "a.xlsx").write_bytes(b"")
    (tmp_path / "merged.xlsx").write_bytes(b"")
    files = ms.find_spreadsheets([tmp_path], exclude=[tmp_path / "merged.xlsx"])
    assert [p.name for p in files] == ["a.xlsx"]


def test_missing_path_raises(tmp_path):
    with pytest.raises(FileNotFoundError):
        ms.find_spreadsheets([tmp_path / "missing.xlsx"])


def test_explicit_non_excel_file_raises(tmp_path):
    (tmp_path / "data.csv").write_text("a,b\n1,2\n")
    with pytest.raises(ValueError, match="not an Excel file"):
        ms.find_spreadsheets([tmp_path / "data.csv"])


# --- reading -------------------------------------------------------------

@pytest.fixture
def workbook(tmp_path):
    return write_xlsx(tmp_path / "book.xlsx", {"First": sales(1), "Sales": sales(2, 3)})


def test_reads_first_sheet_by_default(workbook):
    [table] = ms.read_spreadsheet(workbook)
    assert table.sheet == "First"
    assert len(table.data) == 1


def test_reads_named_sheet(workbook):
    [table] = ms.read_spreadsheet(workbook, sheet="Sales")
    assert table.data["quantity"].tolist() == [2, 3]


def test_reads_all_sheets(workbook):
    tables = ms.read_spreadsheet(workbook, all_sheets=True)
    assert [t.sheet for t in tables] == ["First", "Sales"]


def test_missing_sheet_lists_available_sheets(workbook):
    with pytest.raises(ValueError, match="Sheets in this file: First, Sales"):
        ms.read_spreadsheet(workbook, sheet="Nope")


def test_reads_legacy_xls():
    [table] = ms.read_spreadsheet(FIXTURES / "legacy.xls")
    assert table.sheet == "Sales"
    assert table.data["quantity"].tolist() == [3, 5]


# --- merging -------------------------------------------------------------

def table(name, data, sheet="Sheet1"):
    return ms.Table(Path(name), sheet, pd.DataFrame(data))


def test_merge_stacks_rows_in_order():
    merged = ms.merge_tables([table("a.xlsx", sales(1, 2)), table("b.xlsx", sales(3))])
    assert merged["quantity"].tolist() == [1, 2, 3]
    assert merged.index.tolist() == [0, 1, 2]


def test_merge_matches_columns_by_name():
    first = table("a.xlsx", {"product": ["x"], "quantity": [1]})
    second = table("b.xlsx", {"quantity": [2], "product": ["y"]})
    merged = ms.merge_tables([first, second])
    assert merged.columns.tolist() == ["product", "quantity"]
    assert merged["product"].tolist() == ["x", "y"]


def test_add_source_columns():
    merged = ms.merge_tables(
        [table("a.xlsx", sales(1), "Jan"), table("b.xlsx", sales(2), "Feb")], add_source=True
    )
    assert merged.columns[:2].tolist() == ["source_file", "source_sheet"]
    assert merged["source_file"].tolist() == ["a.xlsx", "b.xlsx"]
    assert merged["source_sheet"].tolist() == ["Jan", "Feb"]


def test_warns_when_columns_differ(caplog):
    first = table("a.xlsx", {"product": ["x"], "quantity": [1]})
    second = table("b.xlsx", {"product": ["y"], "qty": [2]})
    with caplog.at_level(logging.WARNING):
        ms.merge_tables([first, second])
    assert 'missing "quantity"' in caplog.text
    assert 'extra "qty"' in caplog.text


def test_empty_sheets_are_skipped():
    merged = ms.merge_tables([table("a.xlsx", {}), table("b.xlsx", sales(5))])
    assert merged["quantity"].tolist() == [5]


def test_all_empty_raises():
    with pytest.raises(ValueError, match="Nothing to merge"):
        ms.merge_tables([table("a.xlsx", {})])


# --- writing -------------------------------------------------------------

def test_writes_csv_that_excel_reads_with_accents(tmp_path):
    output = ms.write_output(pd.DataFrame({"name": ["São Luís"]}), tmp_path / "out.csv")
    assert output.read_bytes().startswith(b"\xef\xbb\xbf")  # UTF-8 BOM
    assert pd.read_csv(output, encoding="utf-8-sig")["name"].tolist() == ["São Luís"]


def test_too_many_rows_for_excel(tmp_path, monkeypatch):
    monkeypatch.setattr(ms, "EXCEL_MAX_ROWS", 3)
    with pytest.raises(ValueError, match="Save it as .csv"):
        ms.write_output(pd.DataFrame(sales(1, 2, 3)), tmp_path / "out.xlsx")
    assert not (tmp_path / "out.xlsx").exists()


# --- command line --------------------------------------------------------

def test_main_merges_a_folder(tmp_path):
    folder = tmp_path / "reports"
    write_xlsx(folder / "day_2.xlsx", {"Sales": sales(2)})
    write_xlsx(folder / "day_1.xlsx", {"Sales": sales(1)})
    output = folder / "merged.xlsx"

    assert ms.main([str(folder), "-o", str(output), "--add-source"]) == 0
    merged = pd.read_excel(output)
    assert merged["source_file"].tolist() == ["day_1.xlsx", "day_2.xlsx"]

    # Running again must not merge the previous output back in.
    assert ms.main([str(folder), "-o", str(output)]) == 0
    assert len(pd.read_excel(output)) == 2


def test_main_mixes_xls_and_xlsx(tmp_path):
    new = write_xlsx(tmp_path / "new.xlsx", {"Sales": sales(9)})
    output = tmp_path / "out.csv"
    assert ms.main([str(FIXTURES / "legacy.xls"), str(new), "-o", str(output)]) == 0
    assert pd.read_csv(output)["quantity"].tolist() == [3, 5, 9]


def test_main_adds_xlsx_extension(tmp_path):
    source = write_xlsx(tmp_path / "a.xlsx", {"S": sales(1)})
    assert ms.main([str(source), "-o", str(tmp_path / "result")]) == 0
    assert (tmp_path / "result.xlsx").is_file()


@pytest.mark.parametrize(
    "make_args",
    [
        lambda tmp: [str(tmp / "missing.xlsx")],               # file not found
        lambda tmp: [str(tmp)],                                 # folder without spreadsheets
        lambda tmp: [str(write_xlsx(tmp / "a.xlsx", {"S": sales(1)})), "--sheet", "Nope"],
    ],
)
def test_main_fails_cleanly(tmp_path, make_args):
    args = make_args(tmp_path) + ["-o", str(tmp_path / "out.xlsx")]
    assert ms.main(args) == 1
    assert not (tmp_path / "out.xlsx").exists()


def test_main_reports_corrupted_file(tmp_path, caplog):
    broken = tmp_path / "broken.xlsx"
    broken.write_bytes(b"not really a spreadsheet")
    with caplog.at_level(logging.ERROR):
        assert ms.main([str(broken), "-o", str(tmp_path / "out.xlsx")]) == 1
    assert "broken.xlsx" in caplog.text
