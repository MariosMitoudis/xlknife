import datetime as dt

import pandas as pd
import pytest

from xlknife.core.clean import ColumnType, clean_frame, clean_text, guess_type, infer_column


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("  hello  ", "hello"),
        ("a\u00a0 b", "a b"),
        ("tab\there", "tab here"),
        ("bell\x07char", "bellchar"),
        ("", ""),
    ],
)
def test_clean_text(raw, expected):
    assert clean_text(raw) == expected


@pytest.mark.parametrize(
    ("value", "kind"),
    [
        ("21", ColumnType.INTEGER),
        ("021", ColumnType.TEXT),
        ("-5", ColumnType.INTEGER),
        ("1.5", ColumnType.DECIMAL),
        ("1.50", ColumnType.TEXT),
        ("1E5", ColumnType.TEXT),
        ("1234567890123456", ColumnType.TEXT),  # > 15 digits
        ("2024-01-05", ColumnType.DATE),
        ("2024-13-05", ColumnType.TEXT),
        ("2024-01-05 10:00:00", ColumnType.DATETIME),
        ("true", ColumnType.BOOLEAN),
        ("hello", ColumnType.TEXT),
    ],
)
def test_guess_type(value, kind):
    assert guess_type(value) is kind


def test_infer_integer_column():
    values, report = infer_column(pd.Series(["1", "2", "", "30"]), "n")
    assert values == [1, 2, "", 30]
    assert report.applied is ColumnType.INTEGER


def test_leading_zero_anywhere_keeps_text():
    original = ["10", "20", "021"]
    values, report = infer_column(pd.Series(original), "code")
    assert values == original
    assert report.applied is ColumnType.TEXT
    assert "021" in report.reason


def test_integer_first_promotes_to_decimal():
    values, report = infer_column(pd.Series(["3", "3.5"]), "x")
    assert values == [3, 3.5]
    assert report.applied is ColumnType.DECIMAL


def test_date_column():
    values, report = infer_column(pd.Series(["2024-01-05", "2024-02-01"]), "d")
    assert values == [dt.date(2024, 1, 5), dt.date(2024, 2, 1)]
    assert report.applied is ColumnType.DATE


def test_clean_frame_counts_changes():
    df = pd.DataFrame({" Name ": [" a", "b"]})
    cleaned, changed = clean_frame(df)
    assert cleaned.columns.tolist() == ["Name"]
    assert cleaned["Name"].tolist() == ["a", "b"]
    assert changed == 1
