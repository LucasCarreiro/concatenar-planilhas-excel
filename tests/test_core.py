from __future__ import annotations

import logging
from pathlib import Path
from typing import Any

import pandas as pd
import pytest

from excel_merge import core

from helpers import sales, write_xlsx


def table(name: str, data: dict[str, Any], sheet: str = "Sheet1") -> core.Table:
    return core.Table(Path(name), sheet, pd.DataFrame(data))


class TestFindSpreadsheets:
    def test_folder_scan_skips_lock_files_and_other_types(self, tmp_path: Path) -> None:
        for name in ["day_10.xlsx", "day_2.xlsx", "day_1.XLSX", "~$day_1.xlsx", "notes.txt"]:
            (tmp_path / name).touch()
        names = [p.name for p in core.find_spreadsheets([tmp_path])]
        assert names == ["day_1.XLSX", "day_2.xlsx", "day_10.xlsx"]

    def test_recursive(self, tmp_path: Path) -> None:
        (tmp_path / "a.xlsx").touch()
        (tmp_path / "sub").mkdir()
        (tmp_path / "sub" / "b.xls").touch()
        assert len(core.find_spreadsheets([tmp_path])) == 1
        assert len(core.find_spreadsheets([tmp_path], recursive=True)) == 2

    def test_wildcard_pattern_and_duplicates(self, tmp_path: Path) -> None:
        for name in ["jan.xlsx", "feb.xlsx", "summary.csv"]:
            (tmp_path / name).touch()
        files = core.find_spreadsheets([str(tmp_path / "*.xlsx"), tmp_path / "jan.xlsx"])
        assert [p.name for p in files] == ["feb.xlsx", "jan.xlsx"]

    def test_excluded_paths_are_skipped(self, tmp_path: Path) -> None:
        (tmp_path / "a.xlsx").touch()
        (tmp_path / "merged.xlsx").touch()
        files = core.find_spreadsheets([tmp_path], exclude=[tmp_path / "merged.xlsx"])
        assert [p.name for p in files] == ["a.xlsx"]

    def test_missing_path(self, tmp_path: Path) -> None:
        with pytest.raises(FileNotFoundError):
            core.find_spreadsheets([tmp_path / "missing.xlsx"])

    def test_explicit_non_excel_file(self, tmp_path: Path) -> None:
        (tmp_path / "data.csv").write_text("a,b\n1,2\n")
        with pytest.raises(ValueError, match="not an Excel file"):
            core.find_spreadsheets([tmp_path / "data.csv"])


class TestReadSpreadsheet:
    @pytest.fixture
    def workbook(self, tmp_path: Path) -> Path:
        return write_xlsx(tmp_path / "book.xlsx", {"First": sales(1), "Sales": sales(2, 3)})

    def test_first_sheet_by_default(self, workbook: Path) -> None:
        [result] = core.read_spreadsheet(workbook)
        assert result.sheet == "First"
        assert result.label == "book.xlsx [First]"
        assert len(result.data) == 1

    def test_named_sheet(self, workbook: Path) -> None:
        [result] = core.read_spreadsheet(workbook, sheet="Sales")
        assert result.data["quantity"].tolist() == [2, 3]

    def test_all_sheets(self, workbook: Path) -> None:
        results = core.read_spreadsheet(workbook, all_sheets=True)
        assert [r.sheet for r in results] == ["First", "Sales"]

    def test_missing_sheet_lists_available_sheets(self, workbook: Path) -> None:
        with pytest.raises(core.SheetNotFoundError, match="Sheets in this file: First, Sales"):
            core.read_spreadsheet(workbook, sheet="Nope")

    def test_legacy_xls(self, legacy_xls: Path) -> None:
        [result] = core.read_spreadsheet(legacy_xls)
        assert result.sheet == "Sales"
        assert result.data["quantity"].tolist() == [3, 5]


class TestMergeTables:
    def test_stacks_rows_in_order(self) -> None:
        merged = core.merge_tables([table("a.xlsx", sales(1, 2)), table("b.xlsx", sales(3))])
        assert merged["quantity"].tolist() == [1, 2, 3]
        assert merged.index.tolist() == [0, 1, 2]

    def test_matches_columns_by_name(self) -> None:
        first = table("a.xlsx", {"product": ["x"], "quantity": [1]})
        second = table("b.xlsx", {"quantity": [2], "product": ["y"]})
        merged = core.merge_tables([first, second])
        assert merged.columns.tolist() == ["product", "quantity"]
        assert merged["product"].tolist() == ["x", "y"]

    def test_add_source_columns(self) -> None:
        merged = core.merge_tables(
            [table("a.xlsx", sales(1), "Jan"), table("b.xlsx", sales(2), "Feb")],
            add_source=True,
        )
        assert merged.columns[:2].tolist() == ["source_file", "source_sheet"]
        assert merged["source_file"].tolist() == ["a.xlsx", "b.xlsx"]
        assert merged["source_sheet"].tolist() == ["Jan", "Feb"]

    def test_warns_when_columns_differ(self, caplog: pytest.LogCaptureFixture) -> None:
        first = table("a.xlsx", {"product": ["x"], "quantity": [1]})
        second = table("b.xlsx", {"product": ["y"], "qty": [2]})
        with caplog.at_level(logging.WARNING):
            core.merge_tables([first, second])
        assert 'missing "quantity"' in caplog.text
        assert 'extra "qty"' in caplog.text

    def test_long_column_lists_are_shortened(self, caplog: pytest.LogCaptureFixture) -> None:
        first = table("a.xlsx", {f"c{i}": [i] for i in range(8)})
        second = table("b.xlsx", {"other": [1]})
        with caplog.at_level(logging.WARNING):
            core.merge_tables([first, second])
        assert "and 3 more" in caplog.text

    def test_empty_sheets_are_skipped(self) -> None:
        merged = core.merge_tables([table("a.xlsx", {}), table("b.xlsx", sales(5))])
        assert merged["quantity"].tolist() == [5]

    def test_all_empty(self) -> None:
        with pytest.raises(ValueError, match="Nothing to merge"):
            core.merge_tables([table("a.xlsx", {})])


class TestWriteOutput:
    def test_xlsx_is_formatted(self, tmp_path: Path) -> None:
        from openpyxl import load_workbook

        output = core.write_output(pd.DataFrame(sales(1, 2)), tmp_path / "out.xlsx")
        sheet = load_workbook(output)["Merged"]
        assert sheet.freeze_panes == "A2"
        assert sheet.auto_filter.ref == "A1:B3"
        assert pd.read_excel(output, engine="openpyxl")["quantity"].tolist() == [1, 2]

    def test_csv_keeps_accents_readable_in_excel(self, tmp_path: Path) -> None:
        output = core.write_output(pd.DataFrame({"city": ["São Luís"]}), tmp_path / "out.csv")
        assert output.read_bytes().startswith(b"\xef\xbb\xbf")  # UTF-8 byte order mark
        assert pd.read_csv(output, encoding="utf-8-sig")["city"].tolist() == ["São Luís"]

    def test_too_many_rows_for_excel(self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
        monkeypatch.setattr(core, "EXCEL_MAX_ROWS", 3)
        with pytest.raises(ValueError, match=r"Save it as \.csv"):
            core.write_output(pd.DataFrame(sales(1, 2, 3)), tmp_path / "out.xlsx")
        assert not (tmp_path / "out.xlsx").exists()
