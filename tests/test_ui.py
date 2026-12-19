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
    from xlknife.core.pdf import PdfMode

    page = page_of(window, "PdfPage")
    write_pdf("in/a.pdf", ["Invoice No: 0021"])
    page.folder.set_path(tmp_path / "in")
    assert page.found.text() == "1 PDF file(s) found"
    page.mode.setCurrentIndex(page.mode.findData(PdfMode.FIELDS))
    assert "One row per PDF" in page.mode_hint.text()
    run_and_wait(qtbot, page)
    assert (tmp_path / "in" / "in_pdf.xlsx").exists()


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
