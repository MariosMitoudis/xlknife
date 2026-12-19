"""Smoke tests for the Qt layer. Run headless via QT_QPA_PLATFORM=offscreen."""

import os

import pytest

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

pytest.importorskip("pytestqt")

from xlknife.ui.main_window import MainWindow
from xlknife.ui.pages.diff_page import DiffPage


@pytest.fixture
def window(qtbot):
    w = MainWindow()
    qtbot.addWidget(w)
    return w


def test_navigation(window):
    assert [p.title for p in window.pages] == ["Compare", "Merge", "Split CSV", "Match"]
    window.nav.button(2).click()
    assert window.stack.currentIndex() == 2


def test_missing_input_shows_error(window):
    page = window.pages[0]
    page.run_panel.run_button.click()
    assert "Choose the old version" in page.run_panel.status.text()


def test_diff_page_end_to_end(qtbot, window, write_xlsx, tmp_path):
    page = window.pages[0]
    assert isinstance(page, DiffPage)
    old = write_xlsx("old.xlsx", [["ID", "V"], ["1", "a"]])
    new = write_xlsx("new.xlsx", [["ID", "V"], ["1", "b"]])
    page.old_file.set_path(old)
    page.new_file.set_path(new)
    # key picker is populated from headers shared by both files
    assert [page.key.itemText(i) for i in range(page.key.count())][1:] == ["ID", "V"]
    page.key.setCurrentText("ID")
    assert page.output.path() == tmp_path / "new_vs_old_diff.xlsx"

    page.run_panel.run_button.click()
    qtbot.waitUntil(lambda: page.run_panel.status.text() == "Done", timeout=10_000)
    assert (tmp_path / "new_vs_old_diff.xlsx").exists()
    assert "1 changed rows" in page.run_panel.log.toPlainText()
