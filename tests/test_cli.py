from __future__ import annotations

import logging
import os
import subprocess
import sys
from collections.abc import Callable
from pathlib import Path

import pandas as pd
import pytest

from excel_merge import __version__
from excel_merge.cli import main

from helpers import sales, write_xlsx


def test_merges_a_folder_and_ignores_previous_output(tmp_path: Path) -> None:
    folder = tmp_path / "reports"
    write_xlsx(folder / "day_2.xlsx", {"Sales": sales(2)})
    write_xlsx(folder / "day_1.xlsx", {"Sales": sales(1)})
    output = folder / "merged.xlsx"

    assert main([str(folder), "-o", str(output), "--add-source"]) == 0
    merged = pd.read_excel(output, engine="openpyxl")
    assert merged["source_file"].tolist() == ["day_1.xlsx", "day_2.xlsx"]

    # Running again must not merge the previous output back in.
    assert main([str(folder), "-o", str(output)]) == 0
    assert len(pd.read_excel(output, engine="openpyxl")) == 2


def test_mixes_xls_and_xlsx_into_csv(tmp_path: Path, legacy_xls: Path) -> None:
    new = write_xlsx(tmp_path / "new.xlsx", {"Sales": sales(9)})
    output = tmp_path / "out.csv"
    assert main([str(legacy_xls), str(new), "-o", str(output)]) == 0
    assert pd.read_csv(output)["quantity"].tolist() == [3, 5, 9]


def test_reads_named_and_all_sheets(tmp_path: Path) -> None:
    source = write_xlsx(tmp_path / "book.xlsx", {"A": sales(1), "B": sales(2, 3)})
    output = tmp_path / "out.xlsx"

    assert main([str(source), "--sheet", "B", "-o", str(output)]) == 0
    assert len(pd.read_excel(output, engine="openpyxl")) == 2

    assert main([str(source), "--all-sheets", "-o", str(output)]) == 0
    assert len(pd.read_excel(output, engine="openpyxl")) == 3


def test_adds_xlsx_extension(tmp_path: Path) -> None:
    source = write_xlsx(tmp_path / "a.xlsx", {"S": sales(1)})
    assert main([str(source), "-o", str(tmp_path / "result")]) == 0
    assert (tmp_path / "result.xlsx").is_file()


def test_quiet_hides_progress(tmp_path: Path, caplog: pytest.LogCaptureFixture) -> None:
    source = write_xlsx(tmp_path / "a.xlsx", {"S": sales(1)})
    with caplog.at_level(logging.DEBUG):
        assert main([str(source), "-q", "-o", str(tmp_path / "out.xlsx")]) == 0
    assert "Merged" not in caplog.text


def test_version(capsys: pytest.CaptureFixture[str]) -> None:
    with pytest.raises(SystemExit) as exit_info:
        main(["--version"])
    assert exit_info.value.code == 0
    assert capsys.readouterr().out.strip() == f"excel-merge {__version__}"


@pytest.mark.parametrize(
    "make_args",
    [
        pytest.param(lambda tmp: [str(tmp / "missing.xlsx")], id="file-not-found"),
        pytest.param(lambda tmp: [str(tmp)], id="no-spreadsheets"),
        pytest.param(
            lambda tmp: [str(write_xlsx(tmp / "a.xlsx", {"S": sales(1)})), "--sheet", "Nope"],
            id="missing-sheet",
        ),
    ],
)
def test_fails_cleanly(tmp_path: Path, make_args: Callable[[Path], list[str]]) -> None:
    args = [*make_args(tmp_path), "-o", str(tmp_path / "out.xlsx")]
    assert main(args) == 1
    assert not (tmp_path / "out.xlsx").exists()


def test_reports_corrupted_file_by_name(tmp_path: Path, caplog: pytest.LogCaptureFixture) -> None:
    broken = tmp_path / "broken.xlsx"
    broken.write_bytes(b"not really a spreadsheet")
    with caplog.at_level(logging.ERROR):
        assert main([str(broken), "-o", str(tmp_path / "out.xlsx")]) == 1
    assert "broken.xlsx" in caplog.text


def test_reports_output_open_in_excel(
    tmp_path: Path, caplog: pytest.LogCaptureFixture, monkeypatch: pytest.MonkeyPatch
) -> None:
    source = write_xlsx(tmp_path / "a.xlsx", {"S": sales(1)})

    def locked(*args: object, **kwargs: object) -> None:
        raise PermissionError

    monkeypatch.setattr("excel_merge.cli.write_output", locked)
    with caplog.at_level(logging.ERROR):
        assert main([str(source), "-o", str(tmp_path / "out.xlsx")]) == 1
    assert "open in Excel" in caplog.text


def test_runs_as_module(tmp_path: Path) -> None:
    source = write_xlsx(tmp_path / "a.xlsx", {"S": sales(1)})
    output = tmp_path / "out.xlsx"
    result = subprocess.run(
        [sys.executable, "-m", "excel_merge", str(source), "-o", str(output)],
        capture_output=True,
        text=True,
        check=False,
        env={**os.environ, "PYTHONPATH": str(Path(__file__).parents[1] / "src")},
    )
    assert result.returncode == 0, result.stderr
    assert output.is_file()
