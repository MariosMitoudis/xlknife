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


def test_header_only_csv_gives_one_empty_part(write_csv, tmp_path):
    result = split_csv(write_csv("h.csv", "A,B\n"), tmp_path / "out")
    assert (result.parts, result.rows) == (1, 0)
    assert list(load_workbook(result.outputs[0]).active.values) == [("A", "B")]


def test_empty_csv_rejected(write_csv, tmp_path):
    with pytest.raises(XlknifeError, match="empty"):
        split_csv(write_csv("e.csv", ""), tmp_path / "out")


def test_exact_multiple_does_not_create_empty_part(write_csv, tmp_path):
    csv = write_csv("x.csv", "A\n1\n2\n3\n4\n")
    assert split_csv(csv, tmp_path / "out", SplitOptions(rows_per_part=2)).parts == 2


def test_existing_outputs_are_not_overwritten(big_csv, tmp_path):
    opts = SplitOptions(rows_per_part=10, mode=SplitMode.SHEETS)
    first = split_csv(big_csv, tmp_path / "out", opts).outputs[0]
    second = split_csv(big_csv, tmp_path / "out", opts).outputs[0]
    assert first != second
    assert second.name == "big_split (2).xlsx"


def test_awkward_values_survive(write_csv, tmp_path):
    csv = write_csv("w.csv", "A,B\n=1+1,a\x01b\n")
    ws = load_workbook(split_csv(csv, tmp_path / "out").outputs[0]).active
    assert (ws["A2"].value, ws["A2"].data_type) == ("=1+1", "s")
    assert ws["B2"].value == "ab"
