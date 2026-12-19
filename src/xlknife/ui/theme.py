"""Visual design tokens and the application stylesheet.

One neutral dark palette, one accent colour, an 4/8 px spacing grid and no
decorative effects. Every colour used in the UI is defined here.
"""

from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path

from PyQt6.QtGui import QColor, QFont, QFontDatabase, QPalette
from PyQt6.QtWidgets import QApplication


@dataclass(frozen=True)
class Palette:
    bg: str = "#141518"  # window
    sidebar: str = "#101113"
    surface: str = "#1b1d21"  # cards
    surface_alt: str = "#22252a"  # inputs
    border: str = "#2b2f35"
    border_strong: str = "#3a3f47"
    text: str = "#e7e8ea"
    text_muted: str = "#9097a1"
    text_faint: str = "#646b75"
    accent: str = "#4fb286"  # spreadsheet green, desaturated
    accent_hover: str = "#5cc395"
    accent_text: str = "#0d1f17"
    danger: str = "#e5636b"
    warning: str = "#e0a85a"


P = Palette()

ASSETS = Path(__file__).parent / "assets"
_CHECK_ICON = (ASSETS / "check.svg").as_posix()
_CHEVRON_ICON = (ASSETS / "chevron.svg").as_posix()

_FONT_CANDIDATES = ("Segoe UI Variable Text", "Segoe UI", "Inter", "SF Pro Text", "Cantarell")
_MONO_CANDIDATES = ("Cascadia Mono", "JetBrains Mono", "Consolas", "Menlo", "DejaVu Sans Mono")


def _first_available(candidates: tuple[str, ...]) -> str:
    families = set(QFontDatabase.families())
    return next((f for f in candidates if f in families), "")


def mono_family() -> str:
    return _first_available(_MONO_CANDIDATES) or "monospace"


STYLESHEET = f"""
* {{
    color: {P.text};
    font-size: 10pt;
    outline: none;
}}
QMainWindow, QWidget#Content {{ background: {P.bg}; }}
QScrollArea, QScrollArea > QWidget > QWidget {{ background: transparent; border: none; }}

/* ---------------- Sidebar ---------------- */
QFrame#Sidebar {{
    background: {P.sidebar};
    border-right: 1px solid {P.border};
}}
QLabel#Wordmark {{ font-size: 15pt; font-weight: 600; letter-spacing: -0.3px; }}
QLabel#Version {{ color: {P.text_faint}; font-size: 9pt; }}
QLabel#SidebarFooter {{ color: {P.text_faint}; font-size: 8.5pt; }}

QPushButton#NavButton {{
    text-align: left;
    padding: 9px 12px;
    border: none;
    border-radius: 6px;
    background: transparent;
    color: {P.text_muted};
    font-size: 10pt;
}}
QPushButton#NavButton:hover {{ background: {P.surface}; color: {P.text}; }}
QPushButton#NavButton:checked {{
    background: {P.surface_alt};
    color: {P.text};
    font-weight: 600;
}}

/* ---------------- Page header ---------------- */
QLabel#PageTitle {{ font-size: 18pt; font-weight: 600; letter-spacing: -0.4px; }}
QLabel#PageSubtitle {{ color: {P.text_muted}; font-size: 10.5pt; }}

/* ---------------- Cards ---------------- */
QFrame#Card {{
    background: {P.surface};
    border: 1px solid {P.border};
    border-radius: 8px;
}}
QLabel#CardTitle {{
    color: {P.text_muted};
    font-size: 8.5pt;
    font-weight: 600;
    letter-spacing: 0.8px;
}}
QLabel#FieldLabel {{ color: {P.text_muted}; }}
QLabel#Hint {{ color: {P.text_faint}; font-size: 9pt; }}

/* ---------------- Inputs ---------------- */
QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox {{
    background: {P.surface_alt};
    border: 1px solid {P.border};
    border-radius: 6px;
    padding: 6px 9px;
    min-height: 20px;
    selection-background-color: {P.accent};
    selection-color: {P.accent_text};
}}
QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus {{
    border-color: {P.accent};
}}
QLineEdit[dropActive="true"] {{ border: 1px dashed {P.accent}; }}
QLineEdit:read-only {{ color: {P.text_muted}; }}
QComboBox::drop-down {{ border: none; width: 22px; }}
QComboBox::down-arrow {{ image: url({_CHEVRON_ICON}); width: 12px; height: 12px; }}
QComboBox QAbstractItemView {{
    background: {P.surface_alt};
    border: 1px solid {P.border_strong};
    selection-background-color: {P.border_strong};
    padding: 4px;
}}
QSpinBox::up-button, QSpinBox::down-button,
QDoubleSpinBox::up-button, QDoubleSpinBox::down-button {{ width: 0; border: none; }}

QCheckBox {{ spacing: 9px; }}
QListWidget {{
    background: {P.surface_alt};
    border: 1px solid {P.border};
    border-radius: 6px;
    padding: 4px;
}}
QListWidget::item {{ padding: 3px 4px; border-radius: 4px; }}
QListWidget::item:hover {{ background: {P.border}; }}
QListWidget::item:selected {{ background: {P.border}; color: {P.text}; }}
QCheckBox::indicator, QListWidget::indicator {{
    width: 16px; height: 16px;
    border: 1px solid {P.border_strong};
    border-radius: 4px;
    background: {P.surface_alt};
}}
QCheckBox::indicator:hover {{ border-color: {P.text_muted}; }}
QCheckBox::indicator:checked, QListWidget::indicator:checked {{
    background: {P.accent};
    border-color: {P.accent};
    image: url({_CHECK_ICON});
}}
QRadioButton {{ spacing: 9px; }}
QRadioButton::indicator {{
    width: 14px; height: 14px;
    border: 1px solid {P.border_strong};
    border-radius: 8px;
    background: {P.surface_alt};
}}
QRadioButton::indicator:checked {{
    background: {P.accent};
    border: 1px solid {P.accent};
}}

/* ---------------- Buttons ---------------- */
QPushButton {{
    background: {P.surface_alt};
    border: 1px solid {P.border_strong};
    border-radius: 6px;
    padding: 7px 14px;
}}
QPushButton:hover {{ background: {P.border}; }}
QPushButton:pressed {{ background: {P.border_strong}; }}
QPushButton:disabled {{ color: {P.text_faint}; border-color: {P.border}; }}

QPushButton#Primary {{
    background: {P.accent};
    border: 1px solid {P.accent};
    color: {P.accent_text};
    font-weight: 600;
    padding: 8px 20px;
}}
QPushButton#Primary:hover {{ background: {P.accent_hover}; border-color: {P.accent_hover}; }}
QPushButton#Primary:disabled {{
    background: {P.surface_alt};
    border-color: {P.border};
    color: {P.text_faint};
}}

/* ---------------- Progress / log ---------------- */
QProgressBar {{
    background: {P.surface_alt};
    border: none;
    border-radius: 2px;
    max-height: 4px;
    min-height: 4px;
}}
QProgressBar::chunk {{ background: {P.accent}; border-radius: 2px; }}
QLabel#Status {{ color: {P.text_muted}; }}
QLabel#Status[state="error"] {{ color: {P.danger}; }}
QLabel#Status[state="ok"] {{ color: {P.accent}; }}
QPlainTextEdit#Log {{
    background: {P.sidebar};
    border: 1px solid {P.border};
    border-radius: 6px;
    padding: 8px;
    color: {P.text_muted};
}}

QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar::handle:vertical {{
    background: {P.border_strong};
    border-radius: 3px;
    min-height: 30px;
}}
QScrollBar::add-line, QScrollBar::sub-line {{ height: 0; }}
QScrollBar::add-page, QScrollBar::sub-page {{ background: transparent; }}
QToolTip {{
    background: {P.surface_alt};
    color: {P.text};
    border: 1px solid {P.border_strong};
    padding: 5px 8px;
}}
"""


def apply_theme(app: QApplication) -> None:
    app.setStyle("Fusion")
    family = _first_available(_FONT_CANDIDATES)
    if family:
        font = QFont(family, 10)
        font.setHintingPreference(QFont.HintingPreference.PreferNoHinting)
        app.setFont(font)

    pal = QPalette()
    for role, colour in (
        (QPalette.ColorRole.Window, P.bg),
        (QPalette.ColorRole.Base, P.surface_alt),
        (QPalette.ColorRole.AlternateBase, P.surface),
        (QPalette.ColorRole.Text, P.text),
        (QPalette.ColorRole.WindowText, P.text),
        (QPalette.ColorRole.ButtonText, P.text),
        (QPalette.ColorRole.Button, P.surface_alt),
        (QPalette.ColorRole.Highlight, P.accent),
        (QPalette.ColorRole.HighlightedText, P.accent_text),
        (QPalette.ColorRole.PlaceholderText, P.text_faint),
    ):
        pal.setColor(role, QColor(colour))
    app.setPalette(pal)
    app.setStyleSheet(STYLESHEET)
