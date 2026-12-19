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
    with pytest.raises(XlknifeError, match="duplicate"):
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
