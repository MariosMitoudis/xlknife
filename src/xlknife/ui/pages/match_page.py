from __future__ import annotations

from pathlib import Path

from PyQt6.QtCore import Qt
from PyQt6.QtWidgets import QCheckBox, QComboBox, QDoubleSpinBox, QListWidget, QListWidgetItem

from xlknife.core.io import XlknifeError
from xlknife.core.match import MatchOptions, MatchResult, Scorer, match_files
from xlknife.ui.pages._output import OutputSuggester
from xlknife.ui.pages.base import (
    ToolPage,
    fill_columns,
    fill_sheets,
    require_file,
    require_output,
    selected_sheet,
)
from xlknife.ui.widgets import EXCEL_FILTER, Card, PathPicker, PickMode
from xlknife.ui.worker import Job

SCORER_HINTS = {
    Scorer.WRATIO: "Good default. Blends several strategies and handles most real-world names.",
    Scorer.TOKEN_SORT: "Ignores word order: 'Smith John' = 'John Smith'.",
    Scorer.TOKEN_SET: "Ignores word order and extra words: 'Acme' ~ 'Acme Holdings Ltd'.",
    Scorer.PARTIAL: "Finds the best matching substring. Useful when one side is abbreviated.",
    Scorer.SIMPLE: "Plain edit distance. Strict; best for codes and short identifiers.",
}


def _score_spin(value: float) -> QDoubleSpinBox:
    spin = QDoubleSpinBox()
    spin.setRange(0, 100)
    spin.setDecimals(0)
    spin.setValue(value)
    spin.setMaximumWidth(110)
    return spin


class MatchPage(ToolPage):
    title = "Match"
    subtitle = (
        "Find the closest record in a second dataset for every row of the first, using "
        "fuzzy matching. Each match gets a confidence score and a status telling you "
        "which ones to trust and which ones need a human look."
    )
    run_label = "Find matches"

    def build_form(self) -> None:
        left = Card("Left dataset - rows to match")
        self.left_file = PathPicker(PickMode.OPEN_FILE)
        self.left_sheet = QComboBox()
        self.left_col = QComboBox()
        left.add_field("File", self.left_file)
        left.add_field("Sheet", self.left_sheet)
        left.add_field("Match on", self.left_col)

        right = Card("Right dataset - lookup")
        self.right_file = PathPicker(PickMode.OPEN_FILE)
        self.right_sheet = QComboBox()
        self.right_col = QComboBox()
        self.copy_cols = QListWidget()
        self.copy_cols.setMaximumHeight(110)
        right.add_field("File", self.right_file)
        right.add_field("Sheet", self.right_sheet)
        right.add_field("Match on", self.right_col)
        right.add_field(
            "Bring back", self.copy_cols, "Tick columns to copy from the matched right row."
        )
        for combo in (self.left_sheet, self.right_sheet):
            fill_sheets(combo, None)

        scoring = Card("Scoring")
        self.scorer = QComboBox()
        for s in Scorer:
            self.scorer.addItem(s.value, s)
        self.scorer_hint = scoring.add_field("Method", self.scorer, SCORER_HINTS[Scorer.WRATIO])
        self.accept = _score_spin(90)
        self.review = _score_spin(70)
        self.margin = _score_spin(3)
        scoring.add_field("Accept at", self.accept, "Scores at or above this are Matched.")
        scoring.add_field(
            "Review from", self.review, "Scores between this and Accept are flagged for Review."
        )
        scoring.add_field(
            "Ambiguity gap",
            self.margin,
            "If the second-best candidate is within this many points, flag for Review.",
        )
        self.normalise = QCheckBox("Ignore case, punctuation and extra spaces")
        self.normalise.setChecked(True)
        scoring.add_widget(self.normalise)

        out = Card("Output")
        self.output = PathPicker(PickMode.SAVE_FILE, EXCEL_FILTER)
        self._suggest = OutputSuggester(self.output)
        out.add_field("Save report as", self.output)

        for w in (left, right, scoring, out):
            self.body.addWidget(w)

        self.left_file.path_changed.connect(lambda _: self._left_changed(reload_sheets=True))
        self.left_sheet.currentIndexChanged.connect(lambda _: self._left_changed(False))
        self.right_file.path_changed.connect(lambda _: self._right_changed(reload_sheets=True))
        self.right_sheet.currentIndexChanged.connect(lambda _: self._right_changed(False))
        self.scorer.currentIndexChanged.connect(self._update_scorer_hint)

    def _update_scorer_hint(self) -> None:
        if self.scorer_hint is not None:
            self.scorer_hint.setText(SCORER_HINTS[self.scorer.currentData()])

    def _left_changed(self, reload_sheets: bool) -> None:
        path = self.left_file.path()
        if reload_sheets:
            fill_sheets(self.left_sheet, path)
        fill_columns(self.left_col, path, selected_sheet(self.left_sheet))
        if path and path.is_file():
            self._suggest.suggest(path.with_name(f"{path.stem}_matched.xlsx"))

    def _right_changed(self, reload_sheets: bool) -> None:
        path = self.right_file.path()
        if reload_sheets:
            fill_sheets(self.right_sheet, path)
        headers = fill_columns(self.right_col, path, selected_sheet(self.right_sheet))
        self.copy_cols.clear()
        for h in headers:
            item = QListWidgetItem(h)
            item.setFlags(item.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            item.setCheckState(Qt.CheckState.Unchecked)
            self.copy_cols.addItem(item)

    def _checked_copy_cols(self) -> tuple[str, ...]:
        items = (self.copy_cols.item(i) for i in range(self.copy_cols.count()))
        return tuple(
            it.text() for it in items if it is not None and it.checkState() == Qt.CheckState.Checked
        )

    def make_job(self) -> Job:
        left = require_file(self.left_file.path(), "left dataset")
        right = require_file(self.right_file.path(), "right dataset")
        if not self.left_col.currentText() or not self.right_col.currentText():
            raise XlknifeError("Choose the column to match on in both datasets.")
        output = require_output(self.output.path())
        options = MatchOptions(
            left_column=self.left_col.currentText(),
            right_column=self.right_col.currentText(),
            scorer=self.scorer.currentData(),
            accept_threshold=self.accept.value(),
            review_threshold=self.review.value(),
            ambiguity_margin=self.margin.value(),
            normalise=self.normalise.isChecked(),
            right_columns_to_copy=self._checked_copy_cols(),
        )
        options.validate()
        ls, rs = selected_sheet(self.left_sheet), selected_sheet(self.right_sheet)
        return lambda progress: match_files(left, right, output, options, ls, rs, progress)

    def describe_result(self, result: MatchResult) -> tuple[list[str], list[Path]]:
        assert result.output is not None
        return [*result.summary_lines(), "", f"Saved to {result.output}"], [result.output]
