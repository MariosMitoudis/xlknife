"""Small, reusable building blocks shared by every tool page."""

from __future__ import annotations

from enum import Enum
from pathlib import Path

from PyQt6.QtCore import Qt, QUrl, pyqtSignal
from PyQt6.QtGui import QDesktopServices, QDragEnterEvent, QDragLeaveEvent, QDropEvent, QFont
from PyQt6.QtWidgets import (
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPlainTextEdit,
    QProgressBar,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from xlknife.ui.theme import mono_family

SPREADSHEET_FILTER = "Spreadsheets (*.xlsx *.xlsm *.csv *.tsv *.txt);;All files (*)"
EXCEL_FILTER = "Excel workbook (*.xlsx)"
CSV_FILTER = "CSV files (*.csv *.tsv *.txt);;All files (*)"


class PickMode(Enum):
    OPEN_FILE = "open"
    SAVE_FILE = "save"
    FOLDER = "folder"


def _repolish(widget: QWidget) -> None:
    style = widget.style()
    if style is not None:
        style.unpolish(widget)
        style.polish(widget)


class PathPicker(QWidget):
    """A path field with a Browse button that also accepts drag-and-drop."""

    path_changed = pyqtSignal(str)

    def __init__(
        self,
        mode: PickMode,
        file_filter: str = SPREADSHEET_FILTER,
        placeholder: str = "",
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.mode, self.file_filter = mode, file_filter
        self._suggested = ""
        self.edit = QLineEdit()
        self.edit.setPlaceholderText(placeholder or self._default_placeholder())
        self.edit.setAcceptDrops(False)  # the container handles drops
        self.edit.textChanged.connect(self.path_changed)
        browse = QPushButton("Browse")
        browse.setCursor(Qt.CursorShape.PointingHandCursor)
        browse.clicked.connect(self._browse)

        row = QHBoxLayout(self)
        row.setContentsMargins(0, 0, 0, 0)
        row.setSpacing(8)
        row.addWidget(self.edit, 1)
        row.addWidget(browse)
        self.setAcceptDrops(mode is not PickMode.SAVE_FILE)

    def _default_placeholder(self) -> str:
        return {
            PickMode.OPEN_FILE: "Drop a file here or browse",
            PickMode.SAVE_FILE: "Where to save the result",
            PickMode.FOLDER: "Drop a folder here or browse",
        }[self.mode]

    # -- public API ------------------------------------------------------------
    def path(self) -> Path | None:
        text = self.edit.text().strip().strip('"')
        return Path(text) if text else None

    def set_path(self, path: Path | str) -> None:
        self.edit.setText(str(path))

    def suggest(self, path: Path) -> None:
        """Fill in a default path, unless the user has chosen their own."""
        current = self.edit.text()
        if not current or current == self._suggested:
            self._suggested = str(path)
            self.edit.setText(self._suggested)

    # -- internals -------------------------------------------------------------
    def _browse(self) -> None:
        start = str(self.path() or "")
        if self.mode is PickMode.OPEN_FILE:
            chosen, _ = QFileDialog.getOpenFileName(self, "Choose file", start, self.file_filter)
        elif self.mode is PickMode.SAVE_FILE:
            chosen, _ = QFileDialog.getSaveFileName(self, "Save as", start, self.file_filter)
        else:
            chosen = QFileDialog.getExistingDirectory(self, "Choose folder", start)
        if chosen:
            self.set_path(chosen)

    def _dropped_path(self, event: QDragEnterEvent | QDropEvent) -> Path | None:
        mime = event.mimeData()
        if mime is None or not mime.hasUrls():
            return None
        path = Path(mime.urls()[0].toLocalFile())
        wants_dir = self.mode is PickMode.FOLDER
        return path if path.is_dir() == wants_dir else None

    def _set_drop_active(self, active: bool) -> None:
        self.edit.setProperty("dropActive", active)
        _repolish(self.edit)

    def dragEnterEvent(self, event: QDragEnterEvent | None) -> None:
        if event is not None and self._dropped_path(event):
            event.acceptProposedAction()
            self._set_drop_active(True)

    def dragLeaveEvent(self, event: QDragLeaveEvent | None) -> None:
        self._set_drop_active(False)

    def dropEvent(self, event: QDropEvent | None) -> None:
        self._set_drop_active(False)
        if event is not None and (path := self._dropped_path(event)):
            self.set_path(path)
            event.acceptProposedAction()


class Card(QFrame):
    """A titled section. Add rows with :meth:`add_field` or :meth:`add_widget`."""

    def __init__(self, title: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.setObjectName("Card")
        outer = QVBoxLayout(self)
        outer.setContentsMargins(20, 16, 20, 20)
        outer.setSpacing(14)
        label = QLabel(title.upper())
        label.setObjectName("CardTitle")
        outer.addWidget(label)
        self.grid = QGridLayout()
        self.grid.setHorizontalSpacing(16)
        self.grid.setVerticalSpacing(12)
        self.grid.setColumnMinimumWidth(0, 120)
        self.grid.setColumnStretch(1, 1)
        outer.addLayout(self.grid)

    def add_field(self, label: str, widget: QWidget, hint: str = "") -> QLabel | None:
        """Add a labelled row. Returns the hint label so pages can update it."""
        row = self.grid.rowCount()
        lbl = QLabel(label)
        lbl.setObjectName("FieldLabel")
        self.grid.addWidget(lbl, row, 0, Qt.AlignmentFlag.AlignVCenter)
        self.grid.addWidget(self._expanding(widget), row, 1)
        if not hint:
            return None
        h = QLabel(hint)
        h.setObjectName("Hint")
        h.setWordWrap(True)
        self.grid.addWidget(h, row + 1, 1)
        return h

    @staticmethod
    def _expanding(widget: QWidget) -> QWidget:
        """Left-align fixed-width widgets inside a container that fills the cell.

        Without this, a column whose widgets all have a maximum width collapses
        and the grid hands the space to the label column instead.
        """
        if widget.maximumWidth() >= 16_777_215:  # QWIDGETSIZE_MAX
            return widget
        holder = QWidget()
        row = QHBoxLayout(holder)
        row.setContentsMargins(0, 0, 0, 0)
        row.addWidget(widget)
        row.addStretch(1)
        return holder

    def add_widget(self, widget: QWidget, hint: str = "") -> None:
        row = self.grid.rowCount()
        self.grid.addWidget(widget, row, 0, 1, 2)
        if hint:
            h = QLabel(hint)
            h.setObjectName("Hint")
            h.setWordWrap(True)
            h.setContentsMargins(25, 0, 0, 0)  # align under checkbox text
            self.grid.addWidget(h, row + 1, 0, 1, 2)


class RunPanel(QWidget):
    """Run button, progress bar, status line, result log and output actions."""

    run_clicked = pyqtSignal()
    cancel_clicked = pyqtSignal()

    def __init__(self, run_label: str, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self._outputs: list[Path] = []

        self.run_button = QPushButton(run_label)
        self.run_button.setObjectName("Primary")
        self.run_button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.run_button.clicked.connect(self.run_clicked)

        self.cancel_button = QPushButton("Cancel")
        self.cancel_button.setCursor(Qt.CursorShape.PointingHandCursor)
        self.cancel_button.setVisible(False)
        self.cancel_button.clicked.connect(self._cancel)

        self.open_button = QPushButton("Open result")
        self.folder_button = QPushButton("Show in folder")
        for b in (self.open_button, self.folder_button):
            b.setCursor(Qt.CursorShape.PointingHandCursor)
            b.setVisible(False)
        self.open_button.clicked.connect(self._open_output)
        self.folder_button.clicked.connect(self._open_folder)

        self.progress = QProgressBar()
        self.progress.setTextVisible(False)
        self.progress.setRange(0, 100)
        self.progress.setVisible(False)

        self.status = QLabel("")
        self.status.setObjectName("Status")

        self.log = QPlainTextEdit()
        self.log.setObjectName("Log")
        self.log.setReadOnly(True)
        self.log.setFont(QFont(mono_family(), 9))
        self.log.setMaximumHeight(170)
        self.log.setVisible(False)

        buttons = QHBoxLayout()
        buttons.setSpacing(8)
        buttons.addWidget(self.run_button)
        buttons.addWidget(self.cancel_button)
        buttons.addSpacing(8)
        buttons.addWidget(self.status, 1)
        buttons.addWidget(self.open_button)
        buttons.addWidget(self.folder_button)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 4, 0, 0)
        layout.setSpacing(12)
        layout.addLayout(buttons)
        layout.addWidget(self.progress)
        layout.addWidget(self.log)

    def _set_status(self, text: str, state: str = "") -> None:
        self.status.setText(text)
        self.status.setProperty("state", state)
        _repolish(self.status)

    def start(self) -> None:
        self.run_button.setEnabled(False)
        self.open_button.setVisible(False)
        self.folder_button.setVisible(False)
        self.progress.setValue(0)
        self.progress.setVisible(True)
        self.log.clear()
        self.log.setVisible(False)
        self.cancel_button.setEnabled(True)
        self.cancel_button.setVisible(True)
        self._set_status("Starting...")

    def _cancel(self) -> None:
        self.cancel_button.setEnabled(False)
        self._set_status("Cancelling...")
        self.cancel_clicked.emit()

    def _stop(self) -> None:
        self.run_button.setEnabled(True)
        self.cancel_button.setVisible(False)
        self.progress.setVisible(False)

    def update_progress(self, pct: int, message: str) -> None:
        self.progress.setValue(pct)
        if self.cancel_button.isEnabled():  # keep "Cancelling..." visible once clicked
            self._set_status(message)

    def succeed(self, lines: list[str], outputs: list[Path]) -> None:
        self._stop()
        self._outputs = outputs
        self._set_status("Done", "ok")
        self.log.setPlainText("\n".join(lines))
        self.log.setVisible(True)
        self.open_button.setVisible(len(outputs) == 1)
        self.folder_button.setVisible(bool(outputs))

    def fail(self, message: str, details: str = "") -> None:
        self._stop()
        self._set_status(message, "error")
        if details:
            self.log.setPlainText(details)
            self.log.setVisible(True)

    def _open_output(self) -> None:
        if self._outputs:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self._outputs[0])))

    def _open_folder(self) -> None:
        if self._outputs:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(self._outputs[0].parent)))
