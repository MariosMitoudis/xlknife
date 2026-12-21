from __future__ import annotations

from datetime import datetime

from PyQt6.QtWidgets import QCheckBox, QComboBox, QDialog, QMessageBox, QPushButton

from xlknife.core.io import XlknifeError
from xlknife.core.unpivot import Layout, UnpivotOptions, unpivot
from xlknife.ui.pages.base import ToolPage, fill_sheets, require_file, selected_sheet
from xlknife.ui.unpivot_picker import UnpivotPicker
from xlknife.ui.widgets import Card, PathPicker, PickMode
from xlknife.ui.worker import Job

OUTPUT_FILTER = "Excel workbook (*.xlsx);;CSV (*.csv)"
FORMATS = {"Excel workbook (.xlsx)": ".xlsx", "CSV (.csv)": ".csv"}

SKIP_EMPTY_HINT = (
    "Off: every cell gives a row, and an empty cell gives a row with an empty value. "
    "On: empty cells give no row. A cell holding only spaces is not empty. "
    "No value is ever changed either way."
)
CLEAN_HINT = (
    "Off: every value is written exactly as it was read. "
    "On: in every cell and header, removes invisible control characters, turns "
    "non-breaking spaces into normal spaces, trims spaces from both ends and shortens runs "
    "of spaces inside to one. Then, in an Excel file only, a column becomes numbers, dates "
    "or TRUE/FALSE if every value in it converts without changing how it reads: one 021, "
    "1.50 or 1E5 keeps the whole column as text. A CSV file gets the trimming only."
)
FORMAT_HINT = (
    "Excel holds up to 1,048,575 rows; a bigger result is refused before anything is "
    "written. CSV has no limit, but Excel turns 021 into 21 when it opens a CSV."
)


class UnpivotPage(ToolPage):
    title = "Unpivot"
    subtitle = (
        "Turn a wide sheet, with one column per month, region or metric, into long rows "
        "(Month, Value) for charts, pivot tables and databases. Every value is kept as it is."
    )
    run_label = "Unpivot"

    def build_form(self) -> None:
        src = Card("Source")
        self.file = PathPicker(PickMode.OPEN_FILE)
        self.sheet = QComboBox()
        fill_sheets(self.sheet, None)
        src.add_field("File", self.file)
        src.add_field("Sheet", self.sheet)

        cols = Card("Columns")
        self.choose_button = QPushButton("Choose columns...")
        self.choose_button.clicked.connect(self._choose)
        self.columns_status = cols.add_field(
            "Columns", self.choose_button, "Pick where the headers are and which columns to keep."
        )
        self.layout_choice: Layout | None = None
        self.names: tuple[str, ...] = ()

        opts = Card("Options")
        self.skip_empty = QCheckBox("Skip empty cells")
        self.clean = QCheckBox("Clean text and detect column types")
        opts.add_widget(self.skip_empty, SKIP_EMPTY_HINT)
        opts.add_widget(self.clean, CLEAN_HINT)

        out = Card("Output")
        self.format = QComboBox()
        self.format.addItems(list(FORMATS))
        self.output = PathPicker(PickMode.SAVE_FILE, OUTPUT_FILTER)
        out.add_field("Format", self.format, FORMAT_HINT)
        out.add_field("Save as", self.output)

        for w in (src, cols, opts, out):
            self.body.addWidget(w)
        self.file.path_changed.connect(self._file_changed)
        self.sheet.currentIndexChanged.connect(self._forget)
        self.format.currentIndexChanged.connect(self._format_changed)

    # -- reacting to the form ------------------------------------------------------
    def _file_changed(self, *_: object) -> None:
        path = self.file.path()
        fill_sheets(self.sheet, path)
        self._forget()
        if path and path.is_file():
            stamp = datetime.now().strftime("%Y-%m-%d_%H%M")
            suffix = FORMATS[self.format.currentText()]
            self.output.suggest(path.with_name(f"{path.stem}_unpivoted_{stamp}{suffix}"))

    def _forget(self, *_: object) -> None:
        """A new file or sheet means new columns: earlier choices no longer apply."""
        self.layout_choice, self.names = None, ()
        if self.columns_status is not None:
            self.columns_status.setText("Pick where the headers are and which columns to keep.")

    def _format_changed(self, *_: object) -> None:
        path = self.output.path()
        if path is not None:
            self.output.suggest(path.with_suffix(FORMATS[self.format.currentText()]))

    def _choose(self) -> None:
        path = self.file.path()
        if path is None or not path.is_file():
            QMessageBox.information(self, "Choose columns", "Choose the source file first.")
            return
        try:
            picker = UnpivotPicker(
                path,
                selected_sheet(self.sheet),
                self.layout_choice,
                self.names,
                self.skip_empty.isChecked(),
                self,
            )
        except XlknifeError as exc:
            QMessageBox.warning(self, "Choose columns", str(exc))
            return
        if picker.exec() == QDialog.DialogCode.Accepted:
            self.layout_choice, self.names = picker.chosen_layout(), picker.names()
            if self.columns_status is not None:
                self.columns_status.setText(picker.summary())

    # -- running -----------------------------------------------------------------
    def make_job(self) -> Job:
        src = require_file(self.file.path(), "source file")
        if self.layout_choice is None:
            raise XlknifeError("Choose the columns first.")
        output = self.output.path()
        if output is None:
            raise XlknifeError("Choose where to save the result.")
        suffix = FORMATS[self.format.currentText()]
        if output.suffix.lower() != suffix:
            output = output.with_suffix(suffix)
        options = UnpivotOptions(
            sheet=selected_sheet(self.sheet),
            layout=self.layout_choice,
            names=self.names,
            skip_empty=self.skip_empty.isChecked(),
            clean=self.clean.isChecked(),
        )
        return lambda progress: unpivot(src, output, options, progress)
