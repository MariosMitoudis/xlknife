"""Run core tools off the UI thread so the window never freezes."""

from __future__ import annotations

import traceback
from collections.abc import Callable
from typing import Any

from PyQt6.QtCore import QObject, QThread, pyqtSignal

from xlknife.core.io import ProgressFn, XlknifeError

Job = Callable[[ProgressFn], Any]
"""A tool invocation that accepts a progress callback and returns a result."""


class _Runner(QObject):
    progress = pyqtSignal(int, str)
    finished = pyqtSignal(object)
    failed = pyqtSignal(str, str)  # (user message, technical details)

    def __init__(self, job: Job) -> None:
        super().__init__()
        self._job = job

    def run(self) -> None:
        try:
            result = self._job(lambda pct, msg: self.progress.emit(pct, msg))
        except XlknifeError as exc:
            self.failed.emit(str(exc), "")
        except PermissionError as exc:
            self.failed.emit(
                f"Permission denied: {exc.filename}. Is the file open in Excel?",
                traceback.format_exc(),
            )
        except Exception as exc:  # surface anything unexpected instead of crashing
            self.failed.emit(f"Unexpected error: {exc}", traceback.format_exc())
        else:
            self.finished.emit(result)


class JobThread(QThread):
    """Owns a runner; signals are re-emitted on the GUI thread."""

    progress = pyqtSignal(int, str)
    succeeded = pyqtSignal(object)
    failed = pyqtSignal(str, str)

    def __init__(self, job: Job, parent: QObject | None = None) -> None:
        super().__init__(parent)
        self._runner = _Runner(job)
        self._runner.progress.connect(self.progress)
        self._runner.finished.connect(self.succeeded)
        self._runner.failed.connect(self.failed)

    def run(self) -> None:
        self._runner.run()
