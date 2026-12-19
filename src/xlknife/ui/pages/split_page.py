from __future__ import annotations

from pathlib import Path

from PyQt6.QtWidgets import QButtonGroup, QRadioButton, QSpinBox

from xlknife.core.io import XlknifeError
from xlknife.core.split import MAX_ROWS_PER_PART, SplitMode, SplitOptions, SplitResult, split_csv
from xlknife.ui.pages._output import OutputSuggester
from xlknife.ui.pages.base import ToolPage, require_file
from xlknife.ui.widgets import CSV_FILTER, Card, PathPicker, PickMode
from xlknife.ui.worker import Job


class SplitPage(ToolPage):
    title = "Split CSV"
    subtitle = (
        "Break a CSV that is too large for Excel into pieces of up to 1,048,575 rows. "
        "The file is streamed, so even multi-gigabyte inputs use little memory."
    )
    run_label = "Split file"

    def build_form(self) -> None:
        src = Card("Source")
        self.csv = PathPicker(PickMode.OPEN_FILE, CSV_FILTER)
        src.add_field("CSV file", self.csv)

        opts = Card("Split")
        self.rows = QSpinBox()
        self.rows.setRange(1, MAX_ROWS_PER_PART)
        self.rows.setValue(MAX_ROWS_PER_PART)
        self.rows.setGroupSeparatorShown(True)
        self.rows.setMaximumWidth(180)
        opts.add_field("Rows per part", self.rows, "The header row is repeated in every part.")
        self.as_files = QRadioButton("Separate Excel files")
        self.as_sheets = QRadioButton("One Excel file, one worksheet per part")
        self.as_files.setChecked(True)
        group = QButtonGroup(self)
        group.addButton(self.as_files)
        group.addButton(self.as_sheets)
        opts.add_widget(self.as_files)
        opts.add_widget(self.as_sheets)

        out = Card("Output")
        self.out_dir = PathPicker(PickMode.FOLDER)
        self._suggest = OutputSuggester(self.out_dir)
        out.add_field("Output folder", self.out_dir)

        for w in (src, opts, out):
            self.body.addWidget(w)
        self.csv.path_changed.connect(self._csv_changed)

    def _csv_changed(self, *_: object) -> None:
        path = self.csv.path()
        if path and path.is_file():
            self._suggest.suggest(path.parent)

    def make_job(self) -> Job:
        src = require_file(self.csv.path(), "CSV file")
        out_dir = self.out_dir.path()
        if out_dir is None:
            raise XlknifeError("Choose an output folder.")
        options = SplitOptions(
            rows_per_part=self.rows.value(),
            mode=SplitMode.SHEETS if self.as_sheets.isChecked() else SplitMode.FILES,
        )
        return lambda progress: split_csv(src, out_dir, options, progress)

    def describe_result(self, result: SplitResult) -> tuple[list[str], list[Path]]:
        lines = [*result.summary_lines(), ""] + [f"  {p.name}" for p in result.outputs]
        return lines, result.outputs
