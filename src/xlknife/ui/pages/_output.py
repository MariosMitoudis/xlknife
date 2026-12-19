"""Auto-suggest an output path until the user picks one themselves."""

from __future__ import annotations

from pathlib import Path

from xlknife.ui.widgets import PathPicker


class OutputSuggester:
    def __init__(self, picker: PathPicker) -> None:
        self.picker = picker
        self._last_suggestion = ""

    def suggest(self, path: Path | None) -> None:
        current = self.picker.edit.text()
        if current and current != self._last_suggestion:
            return  # the user typed or browsed their own path; leave it alone
        self._last_suggestion = str(path) if path else ""
        self.picker.edit.setText(self._last_suggestion)
