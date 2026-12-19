from __future__ import annotations

from PyQt6.QtCore import Qt
from PyQt6.QtGui import QCloseEvent, QIcon, QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QButtonGroup,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from xlknife import __version__
from xlknife.ui.pages.base import ToolPage
from xlknife.ui.pages.diff_page import DiffPage
from xlknife.ui.pages.match_page import MatchPage
from xlknife.ui.pages.merge_page import MergePage
from xlknife.ui.pages.split_page import SplitPage
from xlknife.ui.theme import ASSETS

PAGES: tuple[type[ToolPage], ...] = (DiffPage, MergePage, SplitPage, MatchPage)


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("xlknife")
        self.setWindowIcon(QIcon(str(ASSETS / "icon.svg")))
        self.resize(1120, 780)
        self.setMinimumSize(860, 600)

        self.stack = QStackedWidget()
        self.pages: list[ToolPage] = [cls() for cls in PAGES]
        for page in self.pages:
            self.stack.addWidget(page)

        root = QWidget()
        layout = QHBoxLayout(root)
        layout.setContentsMargins(0, 0, 0, 0)
        layout.setSpacing(0)
        layout.addWidget(self._build_sidebar())
        layout.addWidget(self.stack, 1)
        self.setCentralWidget(root)

    def _build_sidebar(self) -> QFrame:
        bar = QFrame()
        bar.setObjectName("Sidebar")
        bar.setFixedWidth(220)
        col = QVBoxLayout(bar)
        col.setContentsMargins(14, 22, 14, 16)
        col.setSpacing(2)

        brand = QHBoxLayout()
        brand.setContentsMargins(10, 0, 0, 0)
        wordmark = QLabel("xlknife")
        wordmark.setObjectName("Wordmark")
        version = QLabel(f"v{__version__}")
        version.setObjectName("Version")
        brand.addWidget(wordmark)
        brand.addWidget(version, 0, Qt.AlignmentFlag.AlignBottom)
        brand.addStretch(1)
        col.addLayout(brand)
        col.addSpacing(22)

        self.nav = QButtonGroup(self)
        self.nav.setExclusive(True)
        for i, page in enumerate(self.pages):
            btn = QPushButton(page.title)
            btn.setObjectName("NavButton")
            btn.setCheckable(True)
            btn.setCursor(Qt.CursorShape.PointingHandCursor)
            btn.setToolTip(f"{page.subtitle}\n\nShortcut: Ctrl+{i + 1}")
            self.nav.addButton(btn, i)
            col.addWidget(btn)
            QShortcut(QKeySequence(f"Ctrl+{i + 1}"), self).activated.connect(btn.click)
        self.nav.idClicked.connect(self.stack.setCurrentIndex)
        first = self.nav.button(0)
        if first is not None:
            first.setChecked(True)

        col.addStretch(1)
        footer = QLabel("Offline. Your files never\nleave this computer.")
        footer.setObjectName("SidebarFooter")
        footer.setContentsMargins(10, 0, 0, 0)
        col.addWidget(footer)
        return bar

    def closeEvent(self, event: QCloseEvent | None) -> None:
        if event is None:
            return
        if any(p.is_running for p in self.pages):
            answer = QMessageBox.question(
                self,
                "A task is still running",
                "Closing now will stop it and may leave an incomplete output file. Close anyway?",
            )
            if answer != QMessageBox.StandardButton.Yes:
                event.ignore()
                return
        event.accept()
