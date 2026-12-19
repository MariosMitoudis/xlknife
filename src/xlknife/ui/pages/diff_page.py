from __future__ import annotations

from PyQt6.QtWidgets import QCheckBox, QComboBox

from xlknife.core.diff import DiffOptions, diff_files
from xlknife.ui.pages.base import (
    ToolPage,
    fill_sheets,
    headers_of,
    require_file,
    require_output,
    selected_sheet,
)
from xlknife.ui.widgets import EXCEL_FILTER, Card, PathPicker, PickMode
from xlknife.ui.worker import Job

ROW_POSITION = "Row position (no key)"


class DiffPage(ToolPage):
    title = "Compare"
    subtitle = (
        "Compare an old and a new version of a sheet. Changed cells are highlighted, "
        "added and removed rows are marked, and a Change Info column explains every edit."
    )
    run_label = "Compare"

    def build_form(self) -> None:
        files = Card("Files")
        self.old_file = PathPicker(PickMode.OPEN_FILE)
        self.old_sheet = QComboBox()
        self.new_file = PathPicker(PickMode.OPEN_FILE)
        self.new_sheet = QComboBox()
        files.add_field("Old version", self.old_file)
        files.add_field("Sheet", self.old_sheet)
        files.add_field("New version", self.new_file)
        files.add_field("Sheet", self.new_sheet)
        for combo in (self.old_sheet, self.new_sheet):
            fill_sheets(combo, None)

        match = Card("Matching")
        self.key = QComboBox()
        self.key.addItem(ROW_POSITION, None)
        match.add_field(
            "Match rows by",
            self.key,
            "Pick a column that uniquely identifies each row (an ID) so sorted, inserted "
            "or deleted rows are paired correctly. Without one, row 2 is compared to row 2.",
        )
        self.ignore_case = QCheckBox("Ignore upper/lower case")
        self.ignore_ws = QCheckBox("Ignore extra whitespace")
        self.only_changes = QCheckBox("Only include rows that changed")
        for cb in (self.ignore_case, self.ignore_ws, self.only_changes):
            match.add_widget(cb)

        out = Card("Output")
        self.output = PathPicker(PickMode.SAVE_FILE, EXCEL_FILTER)
        out.add_field("Save report as", self.output)

        for w in (files, match, out):
            self.body.addWidget(w)

        self.old_file.path_changed.connect(
            lambda _: self._file_changed(self.old_file, self.old_sheet)
        )
        self.new_file.path_changed.connect(
            lambda _: self._file_changed(self.new_file, self.new_sheet)
        )
        self.old_sheet.currentIndexChanged.connect(self._refresh_keys)
        self.new_sheet.currentIndexChanged.connect(self._refresh_keys)

    def _file_changed(self, picker: PathPicker, sheet: QComboBox) -> None:
        fill_sheets(sheet, picker.path())
        self._refresh_keys()
        old, new = self.old_file.path(), self.new_file.path()
        if old and new and new.is_file():
            self.output.suggest(new.with_name(f"{new.stem}_vs_{old.stem}_diff.xlsx"))

    def _refresh_keys(self) -> None:
        old_cols = headers_of(self.old_file.path(), selected_sheet(self.old_sheet))
        previous = self.key.currentText()
        self.key.blockSignals(True)
        self.key.clear()
        self.key.addItem(ROW_POSITION, None)
        for col in headers_of(self.new_file.path(), selected_sheet(self.new_sheet)):
            if not old_cols or col in old_cols:  # a key must exist in both files
                self.key.addItem(col, col)
        self.key.setCurrentIndex(max(self.key.findText(previous), 0))
        self.key.blockSignals(False)

    def make_job(self) -> Job:
        old = require_file(self.old_file.path(), "old version")
        new = require_file(self.new_file.path(), "new version")
        output = require_output(self.output.path())
        options = DiffOptions(
            key_column=self.key.currentData(),
            ignore_case=self.ignore_case.isChecked(),
            ignore_whitespace=self.ignore_ws.isChecked(),
            only_changes=self.only_changes.isChecked(),
        )
        old_sheet, new_sheet = selected_sheet(self.old_sheet), selected_sheet(self.new_sheet)
        return lambda progress: diff_files(
            old, new, output, options, old_sheet, new_sheet, progress
        )
