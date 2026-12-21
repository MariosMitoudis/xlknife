import csv

import pytest
from openpyxl import load_workbook

from xlknife.core import unpivot as unpivot_module
from xlknife.core.io import XlknifeError
from xlknife.core.unpivot import (
    Layout,
    UnpivotOptions,
    guess_header,
    read_grid,
    unpivot,
    unpivot_rows,
)

WIDE = [
    ["SKU", "Name", "Jan", "Feb", "Mar"],
    ["021", "Pen", "5", "7", "2"],
    ["034", "Ink", "1", "", "3"],
]
KEEP_SKU_NAME = Layout(ids=(0, 1))
NAMES = ("SKU", "Name", "Month", "Amount")


def rows_of(path):
    return list(load_workbook(path)["Unpivoted"].iter_rows(values_only=True))


def run(path, tmp_path, name="out.xlsx", **kwargs):
    options = UnpivotOptions(
        layout=kwargs.pop("layout", KEEP_SKU_NAME), names=kwargs.pop("names", NAMES), **kwargs
    )
    return unpivot(path, tmp_path / name, options)


# -- the transform ------------------------------------------------------------
def test_rows_come_item_by_item_and_empty_cells_stay_empty():
    assert list(unpivot_rows(WIDE, KEEP_SKU_NAME)) == [
        ["021", "Pen", "Jan", "5"],
        ["021", "Pen", "Feb", "7"],
        ["021", "Pen", "Mar", "2"],
        ["034", "Ink", "Jan", "1"],
        ["034", "Ink", "Feb", ""],
        ["034", "Ink", "Mar", "3"],
    ]


def test_skip_empty_drops_only_empty_cells():
    rows = [["ID", "A", "B"], ["1", "", " "], ["2", "0", "NA"]]
    out = list(unpivot_rows(rows, Layout(ids=(0,)), skip_empty=True))
    assert out == [["1", "B", " "], ["2", "A", "0"], ["2", "B", "NA"]]  # spaces are data


def test_duplicate_headers_are_written_as_they_are():
    rows = [["ID", "Jan", "Jan"], ["1", "5", "6"]]
    assert list(unpivot_rows(rows, Layout(ids=(0,)))) == [["1", "Jan", "5"], ["1", "Jan", "6"]]


def test_left_out_columns_are_not_in_the_output():
    rows = [["ID", "Jan", "Feb", "Total"], ["1", "5", "6", "11"]]
    out = list(unpivot_rows(rows, Layout(ids=(0,), left_out=(3,))))
    assert out == [["1", "Jan", "5"], ["1", "Feb", "6"]]


def test_header_below_title_rows():
    rows = [["Sales Report 2026"], ["Printed 20/12/2026"], [], *WIDE]
    assert guess_header(rows) == 3
    out = list(unpivot_rows(rows, Layout(header=3, ids=(0, 1))))
    assert out[0] == ["021", "Pen", "Jan", "5"]


def test_guess_header_defaults_to_the_first_row():
    assert guess_header(WIDE) == 0
    assert guess_header([]) == 0


def test_transposed_sheet_headers_down_a_column():
    rows = [["Month", "Jan", "Feb"], ["021", "5", "7"], ["034", "1", "3"]]
    transposed = [list(c) for c in zip(*rows, strict=True)]  # Month down column A
    layout = Layout(header=0, transposed=True, ids=(0,))
    assert list(unpivot_rows(transposed, layout)) == list(unpivot_rows(rows, Layout(ids=(0,))))


def test_fully_empty_rows_and_columns_are_ignored():
    rows = [["ID", "", "Jan"], ["1", "", "5"], ["", "", ""], ["2", "", "6"]]
    out = list(unpivot_rows(rows, Layout(ids=(0,))))
    assert out == [["1", "Jan", "5"], ["2", "Jan", "6"]]


def test_ragged_rows_are_padded():
    rows = [["ID", "Jan", "Feb"], ["1", "5"]]
    assert list(unpivot_rows(rows, Layout(ids=(0,)))) == [["1", "Jan", "5"], ["1", "Feb", ""]]


# -- reading --------------------------------------------------------------------
def test_read_grid_keeps_blank_rows_and_reads_chunks(write_xlsx):
    path = write_xlsx("w.xlsx", [["Title"], [None], ["SKU", "Jan"], ["021", 5]])
    assert read_grid(path) == [["Title", ""], ["", ""], ["SKU", "Jan"], ["021", "5"]]
    assert read_grid(path, start=2, count=1) == [["SKU", "Jan"]]


def test_read_grid_closes_the_file(write_xlsx):
    path = write_xlsx("w.xlsx", WIDE)
    read_grid(path, count=1)
    path.rename(path.with_name("moved.xlsx"))  # fails on Windows if still open


# -- the tool -------------------------------------------------------------------
TRICKY = ["021", "1.50", "1E5", "NA", "12345678901234567", "=SUM(A1)", "  ", "Ä é ñ ß"]


def test_values_survive_exactly(write_csv, tmp_path):
    header = ",".join(["ID", *[f"C{i}" for i in range(len(TRICKY))]])
    path = write_csv("w.csv", header + "\nx," + ",".join(TRICKY) + "\n")
    result = run(path, tmp_path, layout=Layout(ids=(0,)), names=("ID", "Col", "Val"))
    rows = rows_of(result.output)
    assert rows[0] == ("ID", "Col", "Val")
    assert [r[2] for r in rows[1:]] == TRICKY
    cell = load_workbook(result.output)["Unpivoted"]["C7"]
    assert cell.data_type == "s"  # "=SUM(A1)" is text, not a formula


def test_excel_numbers_and_formulas_come_out_as_the_file_stores_them(write_xlsx, tmp_path):
    path = write_xlsx("w.xlsx", [["ID", "A", "B", "C"], ["x", 1.5, 12345678901234567, "=1+1"]])
    rows = rows_of(run(path, tmp_path, layout=Layout(ids=(0,)), names=("ID", "C", "V")).output)
    # Excel stored 1.5 and a rounded 17-digit number; the formula was never calculated.
    assert [r[2] for r in rows[1:]] == ["1.5", "1.23456789012346e+16", None]


def test_empty_cells_stay_empty_in_excel(write_xlsx, tmp_path):
    result = run(write_xlsx("w.xlsx", WIDE), tmp_path)
    assert rows_of(result.output)[5] == ("034", "Ink", "Feb", None)
    assert (result.rows_written, result.cells_read, result.empty_skipped) == (6, 6, 0)


def test_summary_adds_up_when_skipping(write_xlsx, tmp_path):
    result = run(write_xlsx("w.xlsx", WIDE), tmp_path, skip_empty=True)
    assert (result.rows_written, result.cells_read, result.empty_skipped) == (5, 6, 1)
    assert "6 cells read = 5 rows written + 1 empty cells skipped" in result.summary_lines()


def test_csv_in_and_out(write_csv, tmp_path):
    path = write_csv("w.csv", "SKU;Name;Jan\n021;Pén;1.50\n")
    result = run(path, tmp_path, "out.csv", names=("SKU", "Name", "Month", "Amount"))
    raw = result.output.read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")  # BOM, so Excel shows the accent
    with result.output.open(encoding="utf-8-sig", newline="") as fh:
        assert list(csv.reader(fh)) == [list(NAMES), ["021", "Pén", "Jan", "1.50"]]


def test_clean_trims_and_converts_losslessly(write_xlsx, tmp_path):
    path = write_xlsx("w.xlsx", [["ID", " Jan ", "Feb"], [" 021 ", "5", "7"]])
    result = run(path, tmp_path, layout=Layout(ids=(0,)), names=("ID", "Month", "N"), clean=True)
    assert rows_of(result.output)[1:] == [("021", "Jan", 5), ("021", "Feb", 7)]
    assert (
        result.clean_report is not None and result.clean_report.cells_trimmed == 3
    )  # ID on two rows


def test_clean_on_csv_only_trims(write_csv, tmp_path):
    path = write_csv("w.csv", "ID,Jan\n 021 ,5\n")
    result = run(
        path, tmp_path, "o.csv", layout=Layout(ids=(0,)), names=("ID", "M", "V"), clean=True
    )
    assert result.output.read_text(encoding="utf-8-sig").splitlines()[1] == "021,Jan,5"


def test_left_out_columns_are_listed(write_xlsx, tmp_path):
    path = write_xlsx("w.xlsx", [["ID", "Jan", "Total"], ["1", "5", "5"]])
    result = run(path, tmp_path, layout=Layout(ids=(0,), left_out=(2,)), names=("ID", "M", "V"))
    assert result.left_out == ["Total"]
    assert "Left out: Total" in result.summary_lines()


def test_too_many_rows_for_excel_suggests_csv(write_xlsx, tmp_path, monkeypatch):
    monkeypatch.setattr(unpivot_module, "MAX_EXCEL_ROWS", 5)
    path = write_xlsx("w.xlsx", WIDE)
    with pytest.raises(XlknifeError, match=r"6 rows.*\.csv"):
        run(path, tmp_path)
    assert run(path, tmp_path, "out.csv").rows_written == 6  # CSV has no limit


@pytest.mark.parametrize(
    ("layout", "names", "message"),
    [
        (Layout(), ("A", "B"), "ID column"),
        (Layout(ids=(0, 1), left_out=(2, 3, 4)), NAMES, "at least one column"),
        (Layout(ids=(0, 9)), NAMES, "outside"),
        (Layout(ids=(0,), left_out=(0,)), ("A", "B", "C"), "twice"),
        (KEEP_SKU_NAME, ("SKU", "Name", "Month"), "Name every"),
        (KEEP_SKU_NAME, ("SKU", "Name", " ", "Amount"), "needs a name"),
        (KEEP_SKU_NAME, ("SKU", "Name", "sku", "Amount"), "called 'sku'"),
        (Layout(header=7, ids=(0,)), ("A", "B", "C"), "no row 8"),
    ],
)
def test_bad_choices_are_refused(write_xlsx, tmp_path, layout, names, message):
    with pytest.raises(XlknifeError, match=message):
        run(write_xlsx("w.xlsx", WIDE), tmp_path, layout=layout, names=names)


def test_bad_output_and_empty_input_are_refused(write_xlsx, write_csv, tmp_path):
    path = write_xlsx("w.xlsx", WIDE)
    with pytest.raises(XlknifeError, match=r"\.xlsx or \.csv"):
        run(path, tmp_path, "out.txt")
    with pytest.raises(XlknifeError, match="overwrite"):
        unpivot(path, path.with_suffix(".xlsx"), UnpivotOptions(layout=KEEP_SKU_NAME, names=NAMES))
    with pytest.raises(XlknifeError, match="no data"):
        run(write_csv("e.csv", ""), tmp_path)
