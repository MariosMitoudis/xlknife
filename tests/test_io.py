import datetime as dt

import pytest

from xlknife.core.io import (
    XlknifeError,
    cell_to_text,
    check_output,
    list_sheets,
    read_headers,
    read_table,
    unique_path,
)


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


def test_ragged_csv_keeps_every_value(write_csv):
    # pandas would silently turn the first value into the row index
    path = write_csv("r.csv", "A,B\n1,2,3\n4\n")
    df = read_table(path)
    assert df.columns.tolist() == ["A", "B", "Column 3"]
    assert df.values.tolist() == [["1", "2", "3"], ["4", "", ""]]


def test_tsv_and_quoted_newlines(write_csv):
    path = write_csv("t.tsv", 'A\tB\n"line1\nline2"\tx\n')
    assert read_table(path).values.tolist() == [["line1\nline2", "x"]]


def test_utf8_multibyte_char_at_sample_boundary(write_csv, tmp_path):
    from xlknife.core.io import detect_encoding

    path = tmp_path / "u.csv"
    path.write_bytes(b"A\n" + "\u00e9".encode() * 10)
    # cut the sample in the middle of a 2-byte character
    assert detect_encoding(path, sample_bytes=4) == "utf-8-sig"


def test_empty_files(write_csv, write_xlsx):
    assert read_table(write_csv("e.csv", "")).empty
    assert read_table(write_xlsx("e.xlsx", [])).empty


def test_corrupt_excel_is_a_friendly_error(tmp_path):
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a zip")
    with pytest.raises(XlknifeError, match="not a valid Excel file"):
        read_table(bad)
    with pytest.raises(XlknifeError):
        list_sheets(bad)


def test_missing_sheet(write_xlsx):
    path = write_xlsx("s.xlsx", [["A"]])
    with pytest.raises(XlknifeError, match="Sheet 'Nope' not found"):
        read_table(path, "Nope")
    assert read_table(path, "Sheet1").columns.tolist() == ["A"]


def test_csv_headers(write_csv):
    assert read_headers(write_csv("h.csv", "A;B;A\n1;2;3\n")) == ["A", "B", "A (2)"]


def test_check_output_refuses_inputs(tmp_path):
    a = tmp_path / "a.xlsx"
    with pytest.raises(XlknifeError, match="overwrite"):
        check_output(tmp_path / "." / "a.xlsx", [a])
    check_output(tmp_path / "b.xlsx", [a])  # fine
