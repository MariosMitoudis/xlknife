from __future__ import annotations

from pathlib import Path

from PyQt6.QtWidgets import QCheckBox, QLabel

from xlknife.core.io import XlknifeError
from xlknife.core.merge import MergeOptions, MergeResult, find_input_files, merge_folder
from xlknife.ui.pages._output import OutputSuggester
from xlknife.ui.pages.base import ToolPage, require_output
from xlknife.ui.widgets import EXCEL_FILTER, Card, PathPicker, PickMode
from xlknife.ui.worker import Job


class MergePage(ToolPage):
    title = "Merge"
    subtitle = (
        "Combine every spreadsheet in a folder into one workbook. Columns are lined up "
        "by header name, so files with different column orders merge correctly."
    )
    run_label = "Merge files"

    def build_form(self) -> None:
        src = Card("Source")
        self.folder = PathPicker(PickMode.FOLDER)
        self.found = QLabel("")
        self.found.setObjectName("Hint")
        src.add_field("Folder", self.folder)
        src.add_field("", self.found)
        self.recursive = QCheckBox("Include subfolders")
        self.all_sheets = QCheckBox("Read every sheet, not just the first")
        self.source_col = QCheckBox("Add a Source File column")
        self.source_col.setChecked(True)
        for cb in (self.recursive, self.all_sheets, self.source_col):
            src.add_widget(cb)

        clean = Card("Cleaning")
        self.clean = QCheckBox("Clean text and detect column types")
        clean.add_widget(
            self.clean,
            "Trims spaces and strips invisible characters, then reads the first value of "
            "each column to pick a type (number, date, true/false). A column is only "
            "converted if every value converts exactly, so 021 stays 021 and 1.50 stays 1.50.",
        )
        self.dedupe = QCheckBox("Remove duplicate rows")
        clean.add_widget(
            self.dedupe,
            "Keeps the first occurrence. The Source File column is ignored when comparing.",
        )

        out = Card("Output")
        self.output = PathPicker(PickMode.SAVE_FILE, EXCEL_FILTER)
        self._suggest = OutputSuggester(self.output)
        out.add_field("Save as", self.output)

        for w in (src, clean, out):
            self.body.addWidget(w)
        self.folder.path_changed.connect(self._folder_changed)
        self.recursive.toggled.connect(self._folder_changed)

    def _folder_changed(self, *_: object) -> None:
        folder = self.folder.path()
        if not folder or not folder.is_dir():
            self.found.setText("")
            return
        try:
            files = find_input_files(folder, self.recursive.isChecked())
        except XlknifeError:
            files = []
        self.found.setText(
            f"{len(files)} spreadsheet file(s) found" if files else "No spreadsheets found"
        )
        self._suggest.suggest(folder / f"{folder.name}_merged.xlsx")

    def make_job(self) -> Job:
        folder = self.folder.path()
        if folder is None or not folder.is_dir():
            raise XlknifeError("Choose a folder containing the files to merge.")
        output = require_output(self.output.path())
        options = MergeOptions(
            recursive=self.recursive.isChecked(),
            all_sheets=self.all_sheets.isChecked(),
            add_source_column=self.source_col.isChecked(),
            clean=self.clean.isChecked(),
            deduplicate=self.dedupe.isChecked(),
        )
        return lambda progress: merge_folder(folder, output, options, progress)

    def describe_result(self, result: MergeResult) -> tuple[list[str], list[Path]]:
        return [*result.summary_lines(), "", f"Saved to {result.output}"], [result.output]
