import pandas as pd
import pytest
from openpyxl import load_workbook

from xlknife.core.diff import INFO_COLUMN, DiffOptions, RowStatus, compare_frames, diff_files
from xlknife.core.io import XlknifeError


def df(rows):
    return pd.DataFrame(rows[1:], columns=rows[0], dtype=str)


OLD = df([["ID", "Name", "Price"], ["1", "Apple", "10"], ["2", "Pear", "5"], ["3", "Fig", "7"]])
NEW = df([["ID", "Name", "Price"], ["2", "Pear", "6"], ["1", "Apple", "10"], ["4", "Kiwi", "3"]])


def test_key_based_diff():
    result = compare_frames(OLD, NEW, DiffOptions(key_column="ID"))
    by_key = {r.key: r for r in result.rows}
    assert by_key["1"].status is RowStatus.UNCHANGED  # reordering is not a change
    assert by_key["2"].status is RowStatus.CHANGED
    assert by_key["2"].changes[0].column == "Price"
    assert by_key["4"].status is RowStatus.ADDED
    assert by_key["3"].status is RowStatus.REMOVED
    assert "Price: '5' -> '6'" in by_key["2"].describe()


def test_positional_diff():
    result = compare_frames(OLD, NEW, DiffOptions())
    assert result.count(RowStatus.CHANGED) == 3
    assert result.count(RowStatus.ADDED) == 0


def test_column_changes():
    new = NEW.rename(columns={"Price": "Cost"})
    result = compare_frames(OLD, new, DiffOptions(key_column="ID"))
    assert result.added_columns == ["Cost"]
    assert result.removed_columns == ["Price"]


def test_ignore_case_and_whitespace():
    new = OLD.copy()
    new.loc[0, "Name"] = "  APPLE "
    assert compare_frames(OLD, new, DiffOptions()).cells_changed == 1
    opts = DiffOptions(ignore_case=True, ignore_whitespace=True)
    assert compare_frames(OLD, new, opts).cells_changed == 0


def test_duplicate_keys_rejected():
    dup = df([["ID", "X"], ["1", "a"], ["1", "b"]])
    with pytest.raises(XlknifeError, match="repeated"):
        compare_frames(dup, dup, DiffOptions(key_column="ID"))


def test_report_is_colored(tmp_path, write_xlsx):
    old = write_xlsx("old.xlsx", [["ID", "V"], ["1", "a"], ["2", "b"]])
    new = write_xlsx("new.xlsx", [["ID", "V"], ["1", "a"], ["2", "B"], ["3", "c"]])
    out = tmp_path / "diff.xlsx"
    diff_files(old, new, out, DiffOptions(key_column="ID"))
    ws = load_workbook(out)["Changes"]
    assert ws.cell(1, 3).value == INFO_COLUMN
    assert ws.cell(3, 2).fill.fgColor.rgb.endswith("FFF2CC")  # changed cell
    assert ws.cell(3, 2).comment.text == "Old value: b"
    assert ws.cell(4, 1).fill.fgColor.rgb.endswith("D9EAD3")  # added row
    assert ws.cell(4, 3).value == "Added row"


def test_empty_or_case_clashing_keys_rejected():
    blank = df([["ID", "X"], ["", "a"], ["", "b"]])
    with pytest.raises(XlknifeError, match="repeated or empty"):
        compare_frames(blank, blank, DiffOptions(key_column="ID"))
    cased = df([["ID", "X"], ["a", "1"], ["A", "2"]])
    compare_frames(cased, cased, DiffOptions(key_column="ID"))  # distinct when case matters
    with pytest.raises(XlknifeError):
        compare_frames(cased, cased, DiffOptions(key_column="ID", ignore_case=True))


def test_missing_key_column():
    with pytest.raises(XlknifeError, match="not found in the old sheet"):
        compare_frames(OLD.drop(columns="ID"), NEW, DiffOptions(key_column="ID"))


def test_positional_added_and_removed():
    longer = df([["ID"], ["1"], ["2"]])
    shorter = df([["ID"], ["1"]])
    assert compare_frames(shorter, longer, DiffOptions()).count(RowStatus.ADDED) == 1
    assert compare_frames(longer, shorter, DiffOptions()).count(RowStatus.REMOVED) == 1


def test_removed_column_values_shown_from_old_row():
    new = NEW.drop(columns="Price")
    result = compare_frames(OLD, new, DiffOptions(key_column="ID"))
    row = next(r for r in result.rows if r.key == "1")
    assert row.values[result.columns.index("Price")] == "10"


def test_summary_lines():
    lines = compare_frames(OLD, NEW, DiffOptions(key_column="ID")).summary_lines()
    assert lines[:4] == [
        "1 changed rows (1 cells)",
        "1 added rows",
        "1 removed rows",
        "1 unchanged rows",
    ]


def test_report_only_changes_and_removed_last(tmp_path, write_xlsx):
    old = write_xlsx("old.xlsx", [["ID", "V"], ["1", "a"], ["2", "b"], ["3", "c"]])
    new = write_xlsx("new.xlsx", [["ID", "V"], ["1", "a"], ["2", "B"]])
    out = tmp_path / "diff.xlsx"
    diff_files(old, new, out, DiffOptions(key_column="ID", only_changes=True))
    ws = load_workbook(out)["Changes"]
    assert [r[0] for r in ws.iter_rows(min_row=2, values_only=True)] == ["2", "3"]
    assert ws.cell(3, 1).font.strike  # removed row struck through
    assert load_workbook(out)["Summary"]["B9"].value == "ID"


def test_report_refuses_to_overwrite_input(write_xlsx):
    old = write_xlsx("old.xlsx", [["A"], ["1"]])
    new = write_xlsx("new.xlsx", [["A"], ["2"]])
    with pytest.raises(XlknifeError, match="overwrite"):
        diff_files(old, new, new)


def test_report_marks_added_and_removed_columns(tmp_path, write_xlsx):
    old = write_xlsx("old.xlsx", [["ID", "Gone"], ["1", "x"]])
    new = write_xlsx("new.xlsx", [["ID", "Fresh"], ["1", "y"]])
    out = tmp_path / "diff.xlsx"
    diff_files(old, new, out, DiffOptions(key_column="ID"))
    ws = load_workbook(out)["Changes"]
    assert [c.value for c in ws[1]] == ["ID", "Fresh", "Gone", INFO_COLUMN]
    assert ws.cell(1, 2).fill.fgColor.rgb.endswith("D9EAD3")
    assert ws.cell(1, 3).font.strike
