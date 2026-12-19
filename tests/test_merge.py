import pytest
from openpyxl import load_workbook

from xlknife.core.io import XlknifeError
from xlknife.core.merge import SOURCE_COLUMN, MergeOptions, find_input_files, merge_folder


def _rows(path):
    ws = load_workbook(path).active
    return [list(r) for r in ws.iter_rows(values_only=True)]


@pytest.fixture
def folder(tmp_path, write_xlsx, write_csv):
    write_xlsx("in/a.xlsx", [["ID", "Name"], ["001", " Ann "], ["002", "Bob"]])
    write_xlsx("in/b.xlsx", [["Name", "ID", "City"], ["Bob", "002", "Rome"], ["Cy", "003", "Oslo"]])
    write_csv("in/c.csv", "ID,Name\n001, Ann\n")
    (tmp_path / "in" / "~$a.xlsx").write_text("lock file")
    return tmp_path / "in"


def test_find_input_files_ignores_lock_files(folder):
    assert [p.name for p in find_input_files(folder)] == ["a.xlsx", "b.xlsx", "c.csv"]


def test_merge_aligns_columns_by_name(folder, tmp_path):
    out = tmp_path / "out.xlsx"
    result = merge_folder(folder, out)
    rows = _rows(out)
    assert rows[0] == [SOURCE_COLUMN, "ID", "Name", "City"]
    assert rows[3] == ["b.xlsx", "002", "Bob", "Rome"]
    assert rows[1][1] == "001"  # leading zeros intact
    assert result.rows_written == 5


def test_merge_clean_and_dedupe(folder, tmp_path):
    out = tmp_path / "out.xlsx"
    result = merge_folder(folder, out, MergeOptions(clean=True, deduplicate=True))
    rows = _rows(out)
    # " Ann " / " Ann" clean to "Ann", so 001 appears once; 002/Bob appears with
    # and without City so those are not duplicates.
    ids = [r[1] for r in rows[1:]]
    assert ids.count("001") == 1
    assert result.duplicates_removed == 1
    # ID column has leading zeros -> must stay text
    assert all(isinstance(i, str) for i in ids)


def test_merge_without_source_column(folder, tmp_path):
    out = tmp_path / "out.xlsx"
    merge_folder(folder, out, MergeOptions(add_source_column=False))
    assert _rows(out)[0] == ["ID", "Name", "City"]


def test_merge_all_sheets(tmp_path, write_xlsx):
    write_xlsx("in/a.xlsx", [["X"], ["1"]], extra_sheets={"Other": [["X"], ["2"]]})
    out = tmp_path / "out.xlsx"
    merge_folder(tmp_path / "in", out, MergeOptions(all_sheets=True))
    rows = _rows(out)
    assert rows[0] == [SOURCE_COLUMN, "Source Sheet", "X"]
    assert [r[1] for r in rows[1:]] == ["Sheet1", "Other"]


def test_merge_empty_folder(tmp_path):
    (tmp_path / "empty").mkdir()
    with pytest.raises(XlknifeError):
        merge_folder(tmp_path / "empty", tmp_path / "o.xlsx")


def test_merge_refuses_to_overwrite_an_input(folder):
    with pytest.raises(XlknifeError, match="overwrite"):
        merge_folder(folder, folder / "a.xlsx")


def test_merge_skips_unreadable_files_and_reports_them(tmp_path, write_xlsx):
    write_xlsx("in/good.xlsx", [["A"], ["1"]])
    (tmp_path / "in" / "bad.xlsx").write_text("not a zip")
    result = merge_folder(tmp_path / "in", tmp_path / "out.xlsx")
    assert result.files_merged == 1
    assert [p.name for p, _ in result.skipped] == ["bad.xlsx"]
    assert any("Skipped bad.xlsx" in line for line in result.summary_lines())


def test_merge_keeps_existing_source_column(tmp_path, write_csv):
    (tmp_path / "in").mkdir()
    write_csv("in/a.csv", "Source File,X\nmine,1\n")
    merge_folder(tmp_path / "in", tmp_path / "out.xlsx")
    assert _rows(tmp_path / "out.xlsx") == [["Source File", "X"], ["mine", "1"]]


def test_merge_recursive_labels_with_relative_path(tmp_path, write_xlsx):
    write_xlsx("in/sub/a.xlsx", [["A"], ["1"]])
    assert find_input_files(tmp_path / "in") == []
    merge_folder(tmp_path / "in", tmp_path / "out.xlsx", MergeOptions(recursive=True))
    assert _rows(tmp_path / "out.xlsx")[1][0].replace("\\", "/") == "sub/a.xlsx"


def test_merge_clean_writes_real_types(tmp_path, write_csv):
    (tmp_path / "in").mkdir()
    write_csv("in/a.csv", "Phone,Price,Code,Formula\n306912345678,1.5,007,=1+1\n")
    out = tmp_path / "out.xlsx"
    result = merge_folder(tmp_path / "in", out, MergeOptions(clean=True, add_source_column=False))
    ws = load_workbook(out).active
    assert (ws["A2"].value, ws["A2"].number_format) == (306912345678, "0")  # no 3.07E+11
    assert ws["B2"].value == 1.5
    assert ws["C2"].value == "007"
    assert (ws["D2"].value, ws["D2"].data_type) == ("=1+1", "s")  # text, not a formula
    assert result.clean_report is not None


def test_merge_over_excel_limit(folder, tmp_path, monkeypatch):
    monkeypatch.setattr("xlknife.core.merge.EXCEL_MAX_ROWS", 3)
    with pytest.raises(XlknifeError, match="limit"):
        merge_folder(folder, tmp_path / "out.xlsx")


def test_merge_not_a_folder(tmp_path):
    with pytest.raises(XlknifeError, match="Not a folder"):
        merge_folder(tmp_path / "missing", tmp_path / "o.xlsx")
