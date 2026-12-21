"""Smoke tests for the Qt layer. Run headless via QT_QPA_PLATFORM=offscreen."""

import os
import time

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

pytest.importorskip("pytestqt")

from xlknife.core.io import XlknifeError
from xlknife.ui.main_window import MainWindow
from xlknife.ui.pages import PAGES
from xlknife.ui.widgets import PathPicker, PickMode


@pytest.fixture
def window(qtbot):
    w = MainWindow()
    qtbot.addWidget(w)
    return w


def page_of(window, cls_name):
    return next(p for p in window.pages if type(p).__name__ == cls_name)


def run_and_wait(qtbot, page, expected="Done"):
    page.run_panel.run_button.click()
    qtbot.waitUntil(lambda: page.run_panel.run_button.isEnabled(), timeout=10_000)
    assert page.run_panel.status.text() == expected, page.run_panel.log.toPlainText()


def test_every_registered_page_is_complete(window):
    assert [type(p) for p in window.pages] == PAGES
    for page in window.pages:
        assert page.title and page.subtitle and page.run_label
    window.nav.button(2).click()
    assert window.stack.currentIndex() == 2


@pytest.mark.parametrize("cls_name", [c.__name__ for c in PAGES])
def test_running_with_empty_form_shows_a_hint(window, cls_name):
    page = page_of(window, cls_name)
    page.run_panel.run_button.click()
    assert page.run_panel.status.text().startswith("Choose")
    assert page.run_panel.run_button.isEnabled()


def test_suggested_output_never_replaces_a_users_choice(qtbot):
    picker = PathPicker(PickMode.SAVE_FILE)
    qtbot.addWidget(picker)
    picker.suggest("a.xlsx")
    picker.suggest("b.xlsx")
    assert picker.edit.text() == "b.xlsx"  # still ours, so it follows the inputs
    picker.set_path("mine.xlsx")
    picker.suggest("c.xlsx")
    assert picker.edit.text() == "mine.xlsx"


def test_diff_page_end_to_end(qtbot, window, write_xlsx, tmp_path):
    page = page_of(window, "DiffPage")
    page.old_file.set_path(write_xlsx("old.xlsx", [["ID", "V", "OldOnly"], ["1", "a", "x"]]))
    page.new_file.set_path(write_xlsx("new.xlsx", [["ID", "V"], ["1", "b"]]))
    keys = [page.key.itemText(i) for i in range(page.key.count())]
    assert keys == ["Row position (no key)", "ID", "V"]  # only columns in both files
    page.key.setCurrentText("ID")
    assert page.output.path() == tmp_path / "new_vs_old_diff.xlsx"
    run_and_wait(qtbot, page)
    assert "1 changed rows" in page.run_panel.log.toPlainText()
    assert page.run_panel.open_button.isVisibleTo(page)


def test_merge_page_end_to_end(qtbot, window, write_xlsx, tmp_path):
    page = page_of(window, "MergePage")
    write_xlsx("in/a.xlsx", [["A"], ["1"]])
    write_xlsx("in/b.xlsx", [["A"], ["1"]])
    page.folder.set_path(tmp_path / "in")
    assert page.found.text() == "2 spreadsheet file(s) found"
    page.dedupe.setChecked(True)
    page.source_col.setChecked(False)
    run_and_wait(qtbot, page)
    assert (tmp_path / "in" / "in_merged.xlsx").exists()
    assert "1 duplicate rows removed" in page.run_panel.log.toPlainText()


def test_split_page_end_to_end(qtbot, window, write_csv, tmp_path):
    page = page_of(window, "SplitPage")
    page.csv.set_path(write_csv("big.csv", "A\n1\n2\n3\n"))
    assert page.out_dir.path() == tmp_path
    page.rows.setValue(2)
    page.as_sheets.setChecked(True)
    run_and_wait(qtbot, page)
    assert (tmp_path / "big_split.xlsx").exists()
    assert "3 rows split into 2 part(s)" in page.run_panel.log.toPlainText()


def test_match_page_end_to_end(qtbot, window, write_xlsx, tmp_path):
    page = page_of(window, "MatchPage")
    page.left_file.set_path(write_xlsx("l.xlsx", [["Company"], ["Acme Corp"]]))
    page.right_file.set_path(write_xlsx("r.xlsx", [["Name", "ID"], ["Acme Corporation", "7"]]))
    assert page.left_col.currentText() == "Company"
    assert page.copy_cols.count() == 2
    page.copy_cols.item(1).setCheckState(page.copy_cols.item(1).checkState().Checked)
    page.scorer.setCurrentIndex(2)
    assert "extra words" in page.scorer_hint.text()
    run_and_wait(qtbot, page)
    assert (tmp_path / "l_matched.xlsx").exists()


def test_match_page_rejects_bad_thresholds(window, write_xlsx):
    page = page_of(window, "MatchPage")
    page.left_file.set_path(write_xlsx("l.xlsx", [["A"], ["x"]]))
    page.right_file.set_path(write_xlsx("r.xlsx", [["B"], ["x"]]))
    page.review.setValue(95)
    page.run_panel.run_button.click()
    assert "Thresholds" in page.run_panel.status.text()


def test_pdf_page_end_to_end(qtbot, window, write_pdf, tmp_path):
    from openpyxl import load_workbook

    from xlknife.core.pdf import PdfMode

    page = page_of(window, "PdfPage")
    write_pdf("in/a.pdf", ["Invoice No: 0021"])
    page.folder.set_path(tmp_path / "in")
    assert page.found.text() == "1 PDF file(s) found"
    assert [m for m, box in page.modes.items() if box.isChecked()] == [PdfMode.TABLES]
    page.modes[PdfMode.TABLES].setChecked(False)
    run_and_wait(qtbot, page, expected="Choose at least one thing to read.")
    page.modes[PdfMode.FIELDS].setChecked(True)
    page.modes[PdfMode.TEXT].setChecked(True)
    run_and_wait(qtbot, page)
    wb = load_workbook(tmp_path / "in" / "in_pdf.xlsx")
    assert wb.sheetnames == ["PDFs", "Text"]
    assert "0021" in next(wb["PDFs"].iter_rows(min_row=2, values_only=True))


def test_cancel_stops_a_running_job(qtbot, window, monkeypatch):
    page = page_of(window, "PdfPage")

    def endless_job():
        def job(progress):
            end = time.monotonic() + 5  # bounded, so a broken cancel fails instead of hanging
            while time.monotonic() < end:
                progress(1, "Working")
                time.sleep(0.01)

        return job

    monkeypatch.setattr(page, "make_job", endless_job)
    page.run_panel.run_button.click()
    assert not page.run_panel.cancel_button.isHidden()
    qtbot.waitUntil(lambda: page.run_panel.status.text() == "Working", timeout=5_000)
    page.run_panel.cancel_button.click()
    qtbot.waitUntil(lambda: page.run_panel.run_button.isEnabled(), timeout=5_000)
    assert page.run_panel.status.text().startswith("Cancelled")
    assert page.run_panel.cancel_button.isHidden()


def test_job_errors_are_shown_not_raised(qtbot, window, monkeypatch):
    page = page_of(window, "SplitPage")

    def failing_job():
        def job(progress):
            raise XlknifeError("Nice message")

        return job

    monkeypatch.setattr(page, "make_job", failing_job)
    run_and_wait(qtbot, page, expected="Nice message")

    def crashing_job():
        return lambda progress: 1 / 0

    monkeypatch.setattr(page, "make_job", crashing_job)
    run_and_wait(qtbot, page, expected="Unexpected error: division by zero")
    assert "ZeroDivisionError" in page.run_panel.log.toPlainText()  # traceback for bug reports


def test_version_flag(capsys):
    from xlknife import __version__
    from xlknife.app import main

    assert main(["xlknife", "--version"]) == 0
    assert capsys.readouterr().out.strip() == f"xlknife {__version__}"


def test_theme_applies(qapp):
    from xlknife.ui.theme import P, apply_theme

    apply_theme(qapp)
    assert P.accent in qapp.styleSheet()


# -- PDF template picker ------------------------------------------------------- #
def drag(view, box):
    """Draw a box (PDF points) on the page view with real mouse events."""
    from PyQt6.QtCore import QEvent, QPointF, Qt
    from PyQt6.QtGui import QMouseEvent
    from PyQt6.QtWidgets import QApplication

    from xlknife.ui.template_picker import SCALE

    x0, top, x1, bottom = box
    view.centerOn(QPointF((x0 + x1) / 2 * SCALE, (top + bottom) / 2 * SCALE))
    start = view.mapFromScene(QPointF(x0 * SCALE, top * SCALE))
    end = view.mapFromScene(QPointF(x1 * SCALE, bottom * SCALE))
    left, none = Qt.MouseButton.LeftButton, Qt.MouseButton.NoButton
    for kind, point, buttons in (
        (QEvent.Type.MouseButtonPress, start, left),
        (QEvent.Type.MouseMove, end, left),
        (QEvent.Type.MouseButtonRelease, end, none),
    ):
        event = QMouseEvent(
            kind, QPointF(point), QPointF(point), left, buttons, Qt.KeyboardModifier.NoModifier
        )
        QApplication.sendEvent(view.viewport(), event)


def test_template_picker_draws_names_and_deletes_fields(qtbot, write_invoice):
    from conftest import INVOICE_BOXES
    from xlknife.ui.template_picker import NAME, TemplatePicker

    path = write_invoice("a.pdf", "0021", "$93.50", notes="Deliver Monday")
    picker = TemplatePicker(path)
    qtbot.addWidget(picker)
    picker.show()
    drag(picker.view, INVOICE_BOXES["Invoice No"])
    drag(picker.view, INVOICE_BOXES["Customer"])
    drag(picker.view, (300, 500, 301, 501))  # a click, not a box: ignored
    assert [d.reads for d in picker.drawn] == [
        "0021",
        "Test Business\n123 Somewhere St\nMelbourne 3000",
    ]
    picker.table.item(0, NAME).setText("Invoice No")
    picker.next_button.click()
    assert picker.page_label.text() == "Page 2 of 2"
    drag(picker.view, INVOICE_BOXES["Notes"])
    tpl = picker.template()
    assert [(f.name, f.page) for f in tpl.fields] == [
        ("Invoice No", 1),
        ("Field 2", 1),
        ("Field 3", 2),
    ]
    assert picker.drawn[2].reads == "Deliver Monday"
    picker.table.selectRow(1)  # jumps back to page 1
    assert picker.page == 1
    picker.delete_button.click()
    assert [f.name for f in picker.template().fields] == ["Invoice No", "Field 3"]
    picker.use_button.click()
    assert picker.result() == picker.DialogCode.Accepted


def test_template_picker_refuses_duplicate_names(qtbot, write_invoice, monkeypatch):
    from conftest import INVOICE_BOXES
    from xlknife.ui import template_picker
    from xlknife.ui.template_picker import NAME, TemplatePicker

    warnings = []
    monkeypatch.setattr(template_picker.QMessageBox, "warning", lambda *a: warnings.append(a[2]))
    picker = TemplatePicker(write_invoice("a.pdf", "1", "2"))
    qtbot.addWidget(picker)
    picker.show()
    drag(picker.view, INVOICE_BOXES["Invoice No"])
    drag(picker.view, INVOICE_BOXES["Total"])
    picker.table.item(1, NAME).setText("Field 1")
    picker.use_button.click()
    assert "Two fields" in warnings[0] and picker.result() != picker.DialogCode.Accepted


def test_pdf_page_ticking_template_opens_the_picker(
    qtbot, window, write_invoice, tmp_path, monkeypatch
):
    from openpyxl import load_workbook

    from conftest import INVOICE_BOXES
    from xlknife.core.pdf import PdfMode
    from xlknife.core.template import Field, Template
    from xlknife.ui.pages import pdf_page

    page = page_of(window, "PdfPage")
    template = page.modes[PdfMode.TEMPLATE]
    told = []
    monkeypatch.setattr(pdf_page.QMessageBox, "information", lambda *a: told.append(a[2]))
    template.setChecked(True)  # no folder yet: says so and unticks
    assert told == ["Choose a folder with PDFs first."] and not template.isChecked()

    answer = {"accept": False}
    opened = []

    class FakePicker:
        def __init__(self, pdf, *_):
            opened.append(pdf.name)

        def exec(self):
            return (
                pdf_page.QDialog.DialogCode.Accepted
                if answer["accept"]
                else pdf_page.QDialog.DialogCode.Rejected
            )

        def template(self):
            return Template((Field("Total", 1, INVOICE_BOXES["Total"]),))

    monkeypatch.setattr(pdf_page, "TemplatePicker", FakePicker)
    write_invoice("in/a.pdf", "0021", "$93.50")
    page.folder.set_path(tmp_path / "in")
    template.setChecked(True)  # cancelled: unticks
    assert opened == ["a.pdf"] and not template.isChecked() and page.template_card.isHidden()
    answer["accept"] = True
    template.setChecked(True)
    assert template.isChecked() and not page.template_card.isHidden()
    assert page.template_status.text() == "1 field(s): Total"
    run_and_wait(qtbot, page)  # Tables and Template together
    header, row = load_workbook(tmp_path / "in" / "in_pdf.xlsx")["PDFs"].iter_rows(values_only=True)
    assert dict(zip(header, row, strict=True))["Total"] == "$93.50"
    template.setChecked(False)
    template.setChecked(True)  # already has fields: no picker this time
    assert opened == ["a.pdf", "a.pdf"]


def test_template_picker_loads_a_template(qtbot, write_invoice, tmp_path, monkeypatch):
    from conftest import INVOICE_BOXES
    from xlknife.core.template import Field, Template
    from xlknife.ui import template_picker
    from xlknife.ui.template_picker import TemplatePicker

    Template((Field("Total", 1, INVOICE_BOXES["Total"]),)).save(tmp_path / "t.json")
    monkeypatch.setattr(
        template_picker.QFileDialog,
        "getOpenFileName",
        lambda *a: (str(tmp_path / "t.json"), ""),
    )
    picker = TemplatePicker(write_invoice("a.pdf", "1", "$7.00"))
    qtbot.addWidget(picker)
    drag(picker.view, INVOICE_BOXES["Invoice No"])
    picker.load_button.click()
    assert [(d.field.name, d.reads) for d in picker.drawn] == [("Total", "$7.00")]
    assert picker.table.rowCount() == 1


def test_template_picker_zoom_keeps_boxes_in_pdf_points(qtbot, write_invoice):
    from conftest import INVOICE_BOXES
    from xlknife.ui.template_picker import MAX_ZOOM, MIN_ZOOM, TemplatePicker

    picker = TemplatePicker(write_invoice("a.pdf", "0021", "$93.50"))
    qtbot.addWidget(picker)
    picker.show()
    picker.zoom_in_button.click()
    picker.zoom_in_button.click()
    assert picker.zoom_label.text() == "156%"
    drag(picker.view, INVOICE_BOXES["Total"])
    assert picker.drawn[0].reads == "$93.50"
    box = picker.drawn[0].field.box
    assert all(abs(a - b) < 1 for a, b in zip(box, INVOICE_BOXES["Total"], strict=True))
    for _ in range(20):
        picker.zoom_in_button.click()
    assert picker.view.zoom == MAX_ZOOM
    for _ in range(20):
        picker.zoom_out_button.click()
    assert picker.view.zoom == MIN_ZOOM
    picker.fit_button.click()
    assert MIN_ZOOM < picker.view.zoom < MAX_ZOOM


# -- unpivot picker ---------------------------------------------------------------
REPORT = [["Sales 2026"], [None], ["SKU", "Name", "Jan", "Feb", "Total"], ["021", "Pen", 5, 7, 12]]


def unpivot_picker(qtbot, path, **kwargs):
    from xlknife.ui.unpivot_picker import UnpivotPicker

    picker = UnpivotPicker(path, **kwargs)
    qtbot.addWidget(picker)
    return picker


def click_cell(picker, row, column):
    picker.source_view.clicked.emit(picker.source.index(row, column))


def name_column(picker, column, name):
    picker.result_model.setData(picker.result_model.index(0, column), name)


def test_unpivot_picker_roles_preview_and_names(qtbot, write_xlsx):
    from xlknife.core.unpivot import Layout

    picker = unpivot_picker(qtbot, write_xlsx("r.xlsx", REPORT))
    assert picker.source.header == 2  # guessed below the title
    assert not picker.use_button.isEnabled()
    click_cell(picker, 2, 0)  # SKU -> ID
    click_cell(picker, 3, 1)  # a data cell: nothing happens
    for _ in range(2):
        click_cell(picker, 2, 4)  # Total -> ID -> left out
    assert picker.chosen_layout() == Layout(header=2, ids=(0,), left_out=(4,))
    model = picker.result_model
    assert model.names == ["SKU", "", ""]
    assert [model.data(model.index(r, c)) for r in (1, 2, 3) for c in (1, 2)] == [
        "Name",
        "Pen",
        "Jan",
        "5",
        "Feb",
        "7",
    ]
    assert "needs a name" in picker.status.text()
    name_column(picker, 1, "Month")
    name_column(picker, 2, " month ")
    assert "called 'month'" in picker.status.text()
    name_column(picker, 2, "Amount")
    assert picker.use_button.isEnabled()
    assert picker.names() == ("SKU", "Month", "Amount")


def test_unpivot_picker_header_click_starts_over(qtbot, write_xlsx):
    picker = unpivot_picker(qtbot, write_xlsx("r.xlsx", REPORT))
    click_cell(picker, 2, 0)
    picker.source_view.horizontalHeader().sectionClicked.emit(0)  # headers down column A
    layout = picker.chosen_layout()
    assert (layout.header, layout.transposed, layout.ids) == (0, True, ())
    click_cell(picker, 2, 0)  # row 3 of column A ("SKU") is now a header cell
    assert picker.chosen_layout().ids == (2,)
    picker.source_view.verticalHeader().sectionClicked.emit(2)
    assert picker.chosen_layout().transposed is False


def test_unpivot_picker_restores_earlier_choices(qtbot, write_xlsx):
    from xlknife.core.unpivot import Layout

    layout = Layout(header=2, ids=(0, 1), left_out=(4,))
    picker = unpivot_picker(
        qtbot, write_xlsx("r.xlsx", REPORT), layout=layout, names=("Code", "Item", "Month", "Qty")
    )
    assert picker.chosen_layout() == layout
    assert picker.names() == ("Code", "Item", "Month", "Qty")
    assert picker.use_button.isEnabled()


def test_unpivot_picker_reads_more_rows_as_it_scrolls(qtbot, write_csv, monkeypatch):
    from xlknife.ui import unpivot_picker as module

    monkeypatch.setattr(module, "CHUNK", 3)
    path = write_csv("long.csv", "ID,Jan\n" + "".join(f"{i},{i}\n" for i in range(7)))
    picker = unpivot_picker(qtbot, path)
    source = picker.source
    source.rows = source.rows[:3]  # as if only the first chunk had been read
    source.complete = False
    while source.canFetchMore():
        source.fetchMore()
    assert len(source.rows) == 8
    path.rename(path.with_name("moved.csv"))  # the file is not held open


def test_unpivot_picker_zoom(qtbot, write_xlsx):
    from xlknife.ui.unpivot_picker import MAX_ZOOM, MIN_ZOOM

    view = unpivot_picker(qtbot, write_xlsx("r.xlsx", REPORT)).source_view
    view.set_zoom(100)
    assert view.zoom == MAX_ZOOM
    view.set_zoom(0)
    assert view.zoom == MIN_ZOOM
    assert view.horizontalHeader().sectionSize(0) == round(110 * MIN_ZOOM)


def test_unpivot_page_end_to_end(qtbot, window, write_xlsx, tmp_path, monkeypatch):
    from openpyxl import load_workbook

    from xlknife.core.unpivot import Layout
    from xlknife.ui.pages import unpivot_page

    page = page_of(window, "UnpivotPage")
    page.file.set_path(write_xlsx("r.xlsx", REPORT))
    assert page.output.path().name.startswith("r_unpivoted_")
    assert page.output.path().suffix == ".xlsx"
    page.run_panel.run_button.click()
    assert page.run_panel.status.text() == "Choose the columns first."

    opened = []

    class FakePicker:
        def __init__(self, path, sheet, layout, names, skip_empty, parent):
            opened.append((path.name, sheet, layout, names, skip_empty))

        def exec(self):
            return unpivot_page.QDialog.DialogCode.Accepted

        def chosen_layout(self):
            return Layout(header=2, ids=(0, 1), left_out=(4,))

        def names(self):
            return ("SKU", "Name", "Month", "Amount")

        def summary(self):
            return "Keeps SKU, Name"

    monkeypatch.setattr(unpivot_page, "UnpivotPicker", FakePicker)
    page.choose_button.click()
    assert opened == [("r.xlsx", "Sheet1", None, (), False)]
    assert page.columns_status.text() == "Keeps SKU, Name"
    page.choose_button.click()  # reopens with the earlier choices
    assert opened[1][2] == Layout(header=2, ids=(0, 1), left_out=(4,))

    page.format.setCurrentIndex(1)
    assert page.output.path().suffix == ".csv"
    page.format.setCurrentIndex(0)
    page.output.set_path(tmp_path / "out.xlsx")
    run_and_wait(qtbot, page)
    rows = list(load_workbook(tmp_path / "out.xlsx")["Unpivoted"].iter_rows(values_only=True))
    assert rows == [
        ("SKU", "Name", "Month", "Amount"),
        ("021", "Pen", "Jan", "5"),
        ("021", "Pen", "Feb", "7"),
    ]

    page.sheet.currentIndexChanged.emit(0)  # another sheet: choices start over
    assert page.layout_choice is None


def test_unpivot_page_needs_a_file_before_choosing(window, monkeypatch):
    from xlknife.ui.pages import unpivot_page

    told = []
    monkeypatch.setattr(unpivot_page.QMessageBox, "information", lambda *a: told.append(a[2]))
    page_of(window, "UnpivotPage").choose_button.click()
    assert told == ["Choose the source file first."]
