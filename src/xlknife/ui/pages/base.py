"""Common layout and run-lifecycle for every tool page.

A concrete page only has to:

1. build its option cards in :meth:`build_form`
2. turn the form into a job in :meth:`make_job` (raise ``XlknifeError`` for
   invalid input)

The job must return a result with ``summary_lines()`` and ``outputs``, which
every tool in :mod:`xlknife.core` does.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QComboBox, QLabel, QScrollArea, QVBoxLayout, QWidget

from xlknife.core.io import XlknifeError, list_sheets, read_headers
from xlknife.ui.widgets import RunPanel
from xlknife.ui.worker import Job, JobThread

CONTENT_MAX_WIDTH = 820


class ToolPage(QScrollArea):
    title = ""
    subtitle = ""
    run_label = "Run"

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setWidgetResizable(True)
        self.setFrameShape(QScrollArea.Shape.NoFrame)
        self._thread: JobThread | None = None

        inner = QWidget()
        inner.setObjectName("Content")
        column = QVBoxLayout(inner)
        column.setContentsMargins(48, 40, 48, 40)
        column.setAlignment(Qt.AlignmentFlag.AlignTop | Qt.AlignmentFlag.AlignHCenter)

        body = QWidget()
        body.setMaximumWidth(CONTENT_MAX_WIDTH)
        self.body = QVBoxLayout(body)
        self.body.setContentsMargins(0, 0, 0, 0)
        self.body.setSpacing(16)
        column.addWidget(body)

        title = QLabel(self.title)
        title.setObjectName("PageTitle")
        subtitle = QLabel(self.subtitle)
        subtitle.setObjectName("PageSubtitle")
        subtitle.setWordWrap(True)
        self.body.addWidget(title)
        self.body.addWidget(subtitle)
        self.body.addSpacing(10)

        self.build_form()

        self.run_panel = RunPanel(self.run_label)
        self.run_panel.run_clicked.connect(self._run)
        self.run_panel.cancel_clicked.connect(self.cancel)
        self.body.addWidget(self.run_panel)
        self.body.addStretch(1)
        self.setWidget(inner)

    # -- to implement ----------------------------------------------------------
    def build_form(self) -> None:
        raise NotImplementedError

    def make_job(self) -> Job:
        raise NotImplementedError

    # -- lifecycle -------------------------------------------------------------
    @property
    def is_running(self) -> bool:
        return self._thread is not None and self._thread.isRunning()

    def _run(self) -> None:
        if self.is_running:
            return
        try:
            job = self.make_job()
        except XlknifeError as exc:
            self.run_panel.fail(str(exc))
            return
        self.run_panel.start()
        self._thread = JobThread(job, self)
        self._thread.progress.connect(self.run_panel.update_progress)
        self._thread.succeeded.connect(self._on_success)
        self._thread.failed.connect(self.run_panel.fail)
        self._thread.start()

    def cancel(self) -> None:
        if self._thread is not None:
            self._thread.cancel()

    def _on_success(self, result: Any) -> None:
        saved = [f"Saved {p}" for p in result.outputs]
        self.run_panel.succeed([*result.summary_lines(), "", *saved], result.outputs)


# --------------------------------------------------------------------------- #
# Helpers shared by pages
# --------------------------------------------------------------------------- #
def require_file(path: Path | None, label: str) -> Path:
    if path is None:
        raise XlknifeError(f"Choose the {label}.")
    if not path.is_file():
        raise XlknifeError(f"The {label} does not exist: {path}")
    return path


def require_output(path: Path | None) -> Path:
    if path is None:
        raise XlknifeError("Choose where to save the result.")
    if path.suffix.lower() != ".xlsx":
        path = path.with_suffix(".xlsx")
    return path


def fill_sheets(combo: QComboBox, path: Path | None) -> None:
    """Populate a sheet picker; hide it for CSVs."""
    combo.blockSignals(True)
    combo.clear()
    sheets: list[str] = []
    if path and path.is_file():
        try:
            sheets = list_sheets(path)
        except Exception:
            sheets = []
    combo.addItems(sheets)
    combo.setEnabled(bool(sheets))
    if not sheets:
        combo.addItem("(single table)")
    combo.blockSignals(False)


def selected_sheet(combo: QComboBox) -> str | int:
    return combo.currentText() if combo.isEnabled() and combo.currentText() else 0


def headers_of(path: Path | None, sheet: str | int) -> list[str]:
    """Header row of a file, or ``[]`` if it is missing or unreadable."""
    if not path or not path.is_file():
        return []
    try:
        return read_headers(path, sheet)
    except Exception:  # half-typed paths and locked files are normal while editing
        return []


def fill_columns(
    combo: QComboBox, path: Path | None, sheet: str | int, empty_label: str | None = None
) -> list[str]:
    """Populate a column picker from a file's header row, keeping the selection."""
    previous = combo.currentText()
    combo.blockSignals(True)
    combo.clear()
    headers = headers_of(path, sheet)
    if empty_label is not None:
        combo.addItem(empty_label, None)
    for h in headers:
        combo.addItem(h, h)
    idx = combo.findText(previous)
    if idx >= 0:
        combo.setCurrentIndex(idx)
    combo.blockSignals(False)
    return headers
