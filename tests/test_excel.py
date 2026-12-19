from openpyxl import Workbook, load_workbook

from xlknife.core.excel import autofit_columns, write_cell, write_only_row


def test_write_cell_keeps_formula_like_text_and_strips_control_chars(tmp_path):
    path = tmp_path / "t.xlsx"
    wb = Workbook()
    write_cell(wb.active, 1, 1, "=SUM(A1)")
    write_cell(wb.active, 1, 2, "a\x01b", "@")
    write_cell(wb.active, 1, 3, 5)
    wb.save(path)
    ws = load_workbook(path).active
    assert (ws["A1"].value, ws["A1"].data_type) == ("=SUM(A1)", "s")
    assert (ws["B1"].value, ws["B1"].number_format) == ("ab", "@")
    assert ws["C1"].value == 5


def test_write_only_row(tmp_path):
    path = tmp_path / "t.xlsx"
    wb = Workbook(write_only=True)
    ws = wb.create_sheet()
    ws.append(write_only_row(ws, ["=x", "ok\x02", "021"]))
    wb.save(path)
    row = next(load_workbook(path).active.iter_rows())
    assert [(c.value, c.data_type) for c in row] == [("=x", "s"), ("ok", "s"), ("021", "s")]


def test_autofit_columns_clamps_widths():
    ws = Workbook().active
    autofit_columns(ws, [["a", "x" * 200, None]])
    assert ws.column_dimensions["A"].width == 8
    assert ws.column_dimensions["B"].width == 60
