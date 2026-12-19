"""Application entry point: ``xlknife`` or ``python -m xlknife``."""

from __future__ import annotations

import sys

from PyQt6.QtWidgets import QApplication

from xlknife import __version__
from xlknife.ui.main_window import MainWindow
from xlknife.ui.theme import apply_theme


def main(argv: list[str] | None = None) -> int:
    argv = sys.argv if argv is None else argv
    if "--version" in argv:
        print(f"xlknife {__version__}")
        return 0
    app = QApplication(argv)
    app.setApplicationName("xlknife")
    app.setApplicationVersion(__version__)
    app.setOrganizationName("xlknife")
    apply_theme(app)
    window = MainWindow()
    window.show()
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
