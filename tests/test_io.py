import datetime as dt

import pytest

from xlknife.core.io import XlknifeError, cell_to_text, read_headers, read_table, unique_path


@pytest.mark.parametrize(
    ("value", "expected"),
    [
        (None, ""),
        (21, "21"),
        (21.0, "21"),
        (0.1 + 0.2, "0.3"),
        (True, "TRUE"),
        ("021", "021"),
        (dt.datetime(2024, 1, 5), "2024-01-05"),
        (dt.datetime(2024, 1, 5, 13, 30), "2024-01-05 13:30:00"),
    ],
)
def test_cell_to_text(value, expected):
    assert cell_to_text(value) == expected


def test_excel_leading_zeros_preserved(write_xlsx):
    path = write_xlsx("a.xlsx", [["Code", "Qty"], ["021", 5], ["007", 10]])
    df = read_table(path)
    assert df["Code"].tolist() == ["021", "007"]
    assert df["Qty"].tolist() == ["5", "10"]


def test_csv_leading_zeros_and_blanks_preserved(write_csv):
    path = write_csv("a.csv", "Code,Name\n021,Ann\n,Bob\nNA,Cy\n")
    df = read_table(path)
    assert df["Code"].tolist() == ["021", "", "NA"]  # "NA" must not become NaN


def test_csv_semicolon_and_cp1252(write_csv):
    path = write_csv("b.csv", "Name;City\nJosé;Málaga\n", encoding="cp1252")
    df = read_table(path)
    assert df.columns.tolist() == ["Name", "City"]
    assert df.iloc[0].tolist() == ["José", "Málaga"]


def test_duplicate_and_blank_headers(write_xlsx):
    path = write_xlsx("h.xlsx", [["Name", None, "Name"], ["a", "b", "c"]])
    assert read_headers(path) == ["Name", "Column 2", "Name (2)"]


def test_blank_rows_skipped(write_xlsx):
    path = write_xlsx("b.xlsx", [["A"], ["x"], [None], ["y"]])
    assert read_table(path)["A"].tolist() == ["x", "y"]


def test_unsupported_and_missing(tmp_path):
    with pytest.raises(XlknifeError):
        read_table(tmp_path / "nope.xlsx")
    bad = tmp_path / "x.pdf"
    bad.write_text("x")
    with pytest.raises(XlknifeError):
        read_table(bad)


def test_unique_path(tmp_path):
    p = tmp_path / "out.xlsx"
    assert unique_path(p) == p
    p.write_text("")
    assert unique_path(p).name == "out (2).xlsx"
