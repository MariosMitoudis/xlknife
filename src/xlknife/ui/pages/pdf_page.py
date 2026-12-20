from __future__ import annotations

from pathlib import Path

from PyQt6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QFileDialog,
    QHBoxLayout,
    QLabel,
    QMessageBox,
    QPushButton,
    QVBoxLayout,
    QWidget,
)

from xlknife.core.io import XlknifeError, find_files
from xlknife.core.ocr import OcrLanguage, ocr_available
from xlknife.core.pdf import PdfMode, PdfOptions, pdf_to_excel
from xlknife.core.template import Template
from xlknife.ui.pages.base import ToolPage, require_output
from xlknife.ui.template_picker import TEMPLATE_FILTER, TemplatePicker
from xlknife.ui.widgets import EXCEL_FILTER, Card, PathPicker, PickMode
from xlknife.ui.worker import Job

MODE_HINTS = {
    PdfMode.TABLES: "Each kind of table gets its own sheet, linked to its PDF by PDF ID. "
    "For reports, statements and price lists.",
    PdfMode.FIELDS: "One column per 'Label: value' pair on each PDF's row. For invoices, "
    "forms and certificates.",
    PdfMode.TEXT: "Every line of text on a Text sheet, linked by PDF ID. Works on anything.",
    PdfMode.TEMPLATE: "Draw boxes on the first PDF; each box becomes a column. For PDFs that "
    "all share one layout, such as one supplier's invoices.",
}
MODE_LABELS = {
    PdfMode.TABLES: "Tables",
    PdfMode.FIELDS: "Labels and values",
    PdfMode.TEXT: "All text",
    PdfMode.TEMPLATE: "Template boxes",
}


class PdfPage(ToolPage):
    title = "PDF to Excel"
    subtitle = (
        "Read a folder of PDFs of the same kind into one workbook: one row per PDF, with "
        "its signatures, plus its tables. Scanned pages are read with OCR."
    )
    run_label = "Extract"

    def build_form(self) -> None:
        src = Card("Source")
        self.folder = PathPicker(PickMode.FOLDER)
        self.found = QLabel("")
        self.found.setObjectName("Hint")
        src.add_field("Folder", self.folder)
        src.add_field("", self.found)
        self.recursive = QCheckBox("Include subfolders")
        src.add_widget(self.recursive)

        read = Card("Reading")
        choices = QWidget()
        column = QVBoxLayout(choices)
        column.setContentsMargins(0, 0, 0, 0)
        self.modes: dict[PdfMode, QCheckBox] = {}
        for mode in PdfMode:
            box = self.modes[mode] = QCheckBox(MODE_LABELS[mode])
            hint = QLabel(MODE_HINTS[mode])
            hint.setObjectName("Hint")
            hint.setWordWrap(True)
            hint.setContentsMargins(26, 0, 0, 4)  # under the box's text, not its tick
            column.addWidget(box)
            column.addWidget(hint)
        self.modes[PdfMode.TABLES].setChecked(True)
        read.add_field(
            "Read",
            choices,
            "Page count and signatures are always read. Each PDF "
            "is read once, however many boxes are ticked.",
        )
        self.language = QComboBox()
        for language in OcrLanguage:
            self.language.addItem(language.value, language)
        read.add_field(
            "Scan language",
            self.language,
            "Used only for scanned pages."
            if ocr_available()
            else "OCR is not installed, so scanned pages will be skipped. "
            "Install it with: pip install xlknife[ocr]",
        )

        self.template: Template | None = None
        self.template_card = Card("Template")
        buttons = QWidget()
        row = QHBoxLayout(buttons)
        row.setContentsMargins(0, 0, 0, 0)
        self.pick_button = QPushButton("Pick fields...")
        self.load_button = QPushButton("Load template...")
        row.addWidget(self.pick_button)
        row.addWidget(self.load_button)
        row.addStretch(1)
        self.template_status = self.template_card.add_field("Fields", buttons, "No fields yet.")
        self.pick_button.clicked.connect(self._pick)
        self.load_button.clicked.connect(self._load)

        out = Card("Output")
        self.output = PathPicker(PickMode.SAVE_FILE, EXCEL_FILTER)
        out.add_field("Save as", self.output)

        for w in (src, read, self.template_card, out):
            self.body.addWidget(w)
        self.template_card.setVisible(False)
        self.folder.path_changed.connect(self._folder_changed)
        self.recursive.toggled.connect(self._folder_changed)
        self.modes[PdfMode.TEMPLATE].toggled.connect(self._template_toggled)

    def _template_toggled(self, on: bool) -> None:
        if on and self.template is None:
            self._pick()
            if self.template is None:  # cancelled: nothing to read, so untick it
                self.modes[PdfMode.TEMPLATE].setChecked(False)
                return
        self.template_card.setVisible(on)

    def _pick(self) -> None:
        folder = self.folder.path()
        files = find_files(folder, {".pdf"}, self.recursive.isChecked()) if folder else []
        if not files:
            QMessageBox.information(self, "Pick fields", "Choose a folder with PDFs first.")
            return
        picker = TemplatePicker(files[0], self.language.currentData(), self.template, self)
        if picker.exec() == QDialog.DialogCode.Accepted:
            self.set_template(picker.template())

    def _load(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Load template", "", TEMPLATE_FILTER)
        if not path:
            return
        try:
            self.set_template(Template.load(Path(path)))
        except XlknifeError as exc:
            QMessageBox.warning(self, "Load template", str(exc))

    def set_template(self, template: Template) -> None:
        self.template = template
        if self.template_status is not None:
            names = ", ".join(f.name for f in template.fields)
            self.template_status.setText(f"{len(template.fields)} field(s): {names}")

    def _folder_changed(self, *_: object) -> None:
        folder = self.folder.path()
        if not folder or not folder.is_dir():
            self.found.setText("")
            return
        files = find_files(folder, {".pdf"}, self.recursive.isChecked())
        self.found.setText(f"{len(files)} PDF file(s) found" if files else "No PDFs found")
        self.output.suggest(folder / f"{folder.name}_pdf.xlsx")

    def make_job(self) -> Job:
        folder = self.folder.path()
        if folder is None or not folder.is_dir():
            raise XlknifeError("Choose a folder containing the PDFs.")
        output = require_output(self.output.path())
        options = PdfOptions(
            modes=tuple(mode for mode, box in self.modes.items() if box.isChecked()),
            recursive=self.recursive.isChecked(),
            ocr_language=self.language.currentData(),
            template=self.template,
        )
        return lambda progress: pdf_to_excel(folder, output, options, progress)
