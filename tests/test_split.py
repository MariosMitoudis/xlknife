import pytest
from openpyxl import load_workbook

from xlknife.core.io import XlknifeError
from xlknife.core.split import SplitMode, SplitOptions, split_csv


@pytest.fixture
def big_csv(write_csv):
    lines = ["ID,Name"] + [f"{i:04d},name{i}" for i in range(25)]
    return write_csv("big.csv", "\n".join(lines) + "\n")


def test_split_into_files(big_csv, tmp_path):
    result = split_csv(big_csv, tmp_path / "out", SplitOptions(rows_per_part=10))
    assert result.parts == 3
    assert [p.name for p in result.outputs] == [
        "big_part001.xlsx",
        "big_part002.xlsx",
        "big_part003.xlsx",
    ]
    ws = load_workbook(result.outputs[0]).active
    rows = list(ws.iter_rows(values_only=True))
    assert rows[0] == ("ID", "Name")
    assert rows[1] == ("0000", "name0")  # leading zeros intact
    assert len(rows) == 11


def test_split_into_sheets(big_csv, tmp_path):
    result = split_csv(
        big_csv, tmp_path / "out", SplitOptions(rows_per_part=10, mode=SplitMode.SHEETS)
    )
    assert len(result.outputs) == 1
    wb = load_workbook(result.outputs[0])
    assert wb.sheetnames == ["Part 1", "Part 2", "Part 3"]
    assert wb["Part 3"].max_row == 6
    assert result.rows == 25


def test_rows_per_part_validated(big_csv, tmp_path):
    with pytest.raises(XlknifeError):
        split_csv(big_csv, tmp_path, SplitOptions(rows_per_part=0))
