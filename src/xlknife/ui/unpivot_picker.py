"""Window for choosing what to unpivot: the source on the left, the result on the right.

Left: click a row number (or column letter) to say where the headers are, then click
header cells to cycle each column through unpivoted -> ID -> left out. Right: the
result of those choices, made by ``core.unpivot.unpivot_rows``, with an editable name
row on top. Both panes zoom by changing the text size; the data never changes.
"""

from __future__ import annotations

from enum import Enum
from itertools import islice
from pathlib import Path

from openpyxl.utils import get_column_letter
from PyQt6.QtCore import QAbstractTableModel, QModelIndex, QPersistentModelIndex, Qt, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QKeySequence, QShortcut, QWheelEvent
from PyQt6.QtWidgets import (
    QDialog,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QTableView,
    QVBoxLayout,
    QWidget,
)

from xlknife.core.io import XlknifeError
from xlknife.core.unpivot import (
    Layout,
    check,
    guess_header,
    read_grid,
    unpivot_rows,
    unpivoted_positions,
)
from xlknife.ui.theme import P

CHUNK = 200  # source rows read per batch
PREVIEW_LIMIT = 100_000  # result rows shown; the preview stays quick even for wide sheets
BASE_FONT_PT = 10.0
BASE_COLUMN, BASE_ROW = 110, 26  # pixels at 100%
MIN_ZOOM, MAX_ZOOM, ZOOM_STEP = 0.4, 3.0, 1.2

Index = QModelIndex | QPersistentModelIndex
ROOT = QModelIndex()  # "no parent": every row is top-level
DISPLAY, EDIT = Qt.ItemDataRole.DisplayRole, Qt.ItemDataRole.EditRole


class Role(Enum):
    UNPIVOT = "Unpivoted"
    ID = "ID (kept on every row)"
    LEFT_OUT = "Left out"

    def next(self) -> Role:
        order = list(Role)
        return order[(order.index(self) + 1) % len(order)]


TINT_ID = QColor(P.accent)
TINT_ID.setAlpha(70)
TINT_HEADER = QColor(P.border_strong)


class SourceModel(QAbstractTableModel):
    """The sheet as text, read ``CHUNK`` rows at a time as the view scrolls."""

    def __init__(self, path: Path, sheet: str | int) -> None:
        super().__init__()
        self.path, self.sheet = path, sheet
        self.rows = read_grid(path, sheet, 0, CHUNK)
        self.complete = len(self.rows) < CHUNK
        self.width = max((len(r) for r in self.rows), default=0)
        self.header = guess_header(self.rows)
        self.transposed = False
        self.roles: dict[int, Role] = {}

    # -- what a cell is --------------------------------------------------------
    def place(self, row: int, column: int) -> tuple[int, int]:
        """(distance from the header line, position along it) of a cell."""
        if self.transposed:
            return column - self.header, row
        return row - self.header, column

    def role(self, position: int) -> Role:
        return self.roles.get(position, Role.UNPIVOT)

    # -- Qt model --------------------------------------------------------------
    def rowCount(self, parent: Index = ROOT) -> int:
        return 0 if parent.isValid() else len(self.rows)

    def columnCount(self, parent: Index = ROOT) -> int:
        return 0 if parent.isValid() else self.width

    def data(self, index: Index, role: int = DISPLAY) -> object:
        if not index.isValid():
            return None
        row, column = index.row(), index.column()
        distance, position = self.place(row, column)
        kind = self.role(position)
        if role == DISPLAY:
            cells = self.rows[row]
            return cells[column] if column < len(cells) else ""
        if role == Qt.ItemDataRole.BackgroundRole:
            if distance == 0:
                return TINT_ID if kind is Role.ID else TINT_HEADER
            if distance > 0 and kind is Role.ID:
                return TINT_ID
        if role == Qt.ItemDataRole.ForegroundRole and (distance < 0 or kind is Role.LEFT_OUT):
            return QColor(P.text_faint)
        if role == Qt.ItemDataRole.FontRole and (distance == 0 or kind is Role.LEFT_OUT):
            font = QFont()
            font.setBold(distance == 0)
            font.setStrikeOut(distance >= 0 and kind is Role.LEFT_OUT)
            return font
        if role == Qt.ItemDataRole.ToolTipRole and distance == 0:
            return f"{kind.value}. Click to make it: {kind.next().value}."
        return None

    def headerData(self, section: int, orientation: Qt.Orientation, role: int = DISPLAY) -> object:
        if role == DISPLAY:
            if orientation == Qt.Orientation.Horizontal:
                return get_column_letter(section + 1)
            return str(section + 1)
        if role == Qt.ItemDataRole.ToolTipRole:
            what = "column" if orientation == Qt.Orientation.Horizontal else "row"
            return f"Click: the headers are in this {what}"
        return None

    def canFetchMore(self, parent: Index = ROOT) -> bool:
        return not parent.isValid() and not self.complete

    def fetchMore(self, parent: Index = ROOT) -> None:
        more = read_grid(self.path, self.sheet, len(self.rows), CHUNK)
        self.complete = len(more) < CHUNK
        if not more:
            return
        width = max(self.width, *(len(r) for r in more))
        if width > self.width:
            self.beginInsertColumns(QModelIndex(), self.width, width - 1)
            self.width = width
            self.endInsertColumns()
        self.beginInsertRows(QModelIndex(), len(self.rows), len(self.rows) + len(more) - 1)
        self.rows.extend(more)
        self.endInsertRows()

    def changed(self) -> None:
        self.dataChanged.emit(self.index(0, 0), self.index(len(self.rows) - 1, self.width - 1))


class ResultModel(QAbstractTableModel):
    """Row 0 holds the editable output names; the rows below are the preview."""

    def __init__(self) -> None:
        super().__init__()
        self.kinds: list[str] = []  # horizontal header: "ID", "Headers", "Values"
        self.names: list[str] = []
        self.hints: list[str] = []
        self.rows: list[list[str]] = []

    def set(
        self, kinds: list[str], names: list[str], hints: list[str], rows: list[list[str]]
    ) -> None:
        self.beginResetModel()
        self.kinds, self.names, self.hints, self.rows = kinds, names, hints, rows
        self.endResetModel()

    def rowCount(self, parent: Index = ROOT) -> int:
        return 0 if parent.isValid() else len(self.rows) + 1

    def columnCount(self, parent: Index = ROOT) -> int:
        return 0 if parent.isValid() else len(self.kinds)

    def flags(self, index: Index) -> Qt.ItemFlag:
        flags = Qt.ItemFlag.ItemIsEnabled | Qt.ItemFlag.ItemIsSelectable
        return flags | Qt.ItemFlag.ItemIsEditable if index.row() == 0 else flags

    def data(self, index: Index, role: int = DISPLAY) -> object:
        if not index.isValid():
            return None
        row, column = index.row(), index.column()
        if row == 0:
            name = self.names[column]
            if role == EDIT:
                return name
            if role == DISPLAY:
                return name or self.hints[column]
            if role == Qt.ItemDataRole.ForegroundRole and not name:
                return QColor(P.text_faint)
            if role == Qt.ItemDataRole.FontRole:
                font = QFont()
                font.setBold(bool(name))
                font.setItalic(not name)
                return font
            if role == Qt.ItemDataRole.BackgroundRole:
                return TINT_HEADER
            if role == Qt.ItemDataRole.ToolTipRole:
                return "Double-click to name this output column"
            return None
        if role == DISPLAY:
            return self.rows[row - 1][column]
        return None

    def setData(self, index: Index, value: object, role: int = EDIT) -> bool:
        if index.row() != 0 or role != EDIT:
            return False
        self.names[index.column()] = str(value).strip()
        self.dataChanged.emit(index, index)
        return True

    def headerData(self, section: int, orientation: Qt.Orientation, role: int = DISPLAY) -> object:
        if role != DISPLAY:
            return None
        if orientation == Qt.Orientation.Horizontal:
            return self.kinds[section]
        return "Name" if section == 0 else str(section)


class ZoomTable(QTableView):
    """A table whose text size follows a zoom factor; Ctrl + wheel zooms it."""

    zoom_changed = pyqtSignal(float)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.zoom = 1.0
        self.set_zoom(1.0)

    def set_zoom(self, zoom: float) -> None:
        self.zoom = max(MIN_ZOOM, min(zoom, MAX_ZOOM))
        # The app stylesheet fixes font-size, so setFont alone would be ignored.
        self.setStyleSheet(f"* {{ font-size: {BASE_FONT_PT * self.zoom:.1f}pt; }}")
        for header, base in (
            (self.horizontalHeader(), BASE_COLUMN),
            (self.verticalHeader(), BASE_ROW),
        ):
            if header is not None:
                header.setDefaultSectionSize(round(base * self.zoom))
                for section in range(header.count()):
                    header.resizeSection(section, round(base * self.zoom))
        self.zoom_changed.emit(self.zoom)

    def fit(self) -> None:
        """Zoom so every loaded column fits the width (down to the smallest zoom)."""
        model = self.model()
        columns = model.columnCount() if model is not None else 0
        viewport = self.viewport()
        if columns and viewport is not None:
            self.set_zoom(viewport.width() / (columns * BASE_COLUMN))

    def wheelEvent(self, event: QWheelEvent | None) -> None:
        if event is not None and event.modifiers() & Qt.KeyboardModifier.ControlModifier:
            self.set_zoom(self.zoom * (ZOOM_STEP if event.angleDelta().y() > 0 else 1 / ZOOM_STEP))
            return
        super().wheelEvent(event)


def _pane(title: str, hint: str, table: ZoomTable) -> tuple[QWidget, QPushButton, QPushButton]:
    """A titled pane with its own zoom bar; Ctrl+plus/minus zoom the pane holding focus."""
    pane = QWidget()
    heading = QLabel(title)
    heading.setObjectName("CardTitle")
    zoom_out, zoom_in, fit = QPushButton("-"), QPushButton("+"), QPushButton("Fit")
    zoom_out.setToolTip("Zoom out (Ctrl + mouse wheel, Ctrl+-)")
    zoom_in.setToolTip("Zoom in (Ctrl + mouse wheel, Ctrl++)")
    fit.setToolTip("Zoom so every column fits")
    label = QLabel("100%")
    zoom_out.clicked.connect(lambda: table.set_zoom(table.zoom / ZOOM_STEP))
    zoom_in.clicked.connect(lambda: table.set_zoom(table.zoom * ZOOM_STEP))
    fit.clicked.connect(table.fit)
    table.zoom_changed.connect(lambda z: label.setText(f"{round(z * 100)}%"))
    for keys, button in (
        (QKeySequence.StandardKey.ZoomIn, zoom_in),
        (QKeySequence.StandardKey.ZoomOut, zoom_out),
    ):
        shortcut = QShortcut(keys, pane, button.click)
        shortcut.setContext(Qt.ShortcutContext.WidgetWithChildrenShortcut)
    bar = QHBoxLayout()
    bar.addWidget(heading)
    bar.addStretch(1)
    for w in (zoom_out, label, zoom_in, fit):
        bar.addWidget(w)
    note = QLabel(hint)
    note.setObjectName("Hint")
    note.setWordWrap(True)
    column = QVBoxLayout(pane)
    column.setContentsMargins(0, 0, 0, 0)
    column.addLayout(bar)
    column.addWidget(note)
    column.addWidget(table, 1)
    return pane, zoom_in, zoom_out


class UnpivotPicker(QDialog):
    """Pick the header line and each column's role; name the output columns."""

    def __init__(
        self,
        path: Path,
        sheet: str | int = 0,
        layout: Layout | None = None,
        names: tuple[str, ...] = (),
        skip_empty: bool = False,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Choose columns - {path.name}")
        self.resize(1400, 860)
        self.skip_empty = skip_empty
        self.source = SourceModel(path, sheet)
        self.result_model = ResultModel()
        self.id_names: dict[int, str] = {}  # names the user typed for ID columns
        self.attribute_name = self.value_name = ""

        self.source_view = ZoomTable()
        self.source_view.setModel(self.source)
        self.source_view.clicked.connect(self._cell_clicked)
        rows, columns = self.source_view.verticalHeader(), self.source_view.horizontalHeader()
        assert rows is not None and columns is not None
        rows.setSectionsClickable(True)
        rows.sectionClicked.connect(lambda r: self.set_header(r, transposed=False))
        columns.sectionClicked.connect(lambda c: self.set_header(c, transposed=True))
        left, self.source_zoom_in, self.source_zoom_out = _pane(
            "Source",
            "Click a row number to say where the headers are (a column letter if they run "
            "down a column). Then click a header to cycle it: unpivoted, ID (kept on every "
            "row), left out.",
            self.source_view,
        )

        self.result_view = ZoomTable()
        self.result_view.setModel(self.result_model)
        self.result_model.dataChanged.connect(self._renamed)
        right, _, _ = _pane(
            "Result",
            "Double-click a name in the top row to name the output column.",
            self.result_view,
        )

        self.status = QLabel()
        self.status.setObjectName("Hint")
        self.use_button = QPushButton("Use these columns")
        self.use_button.setObjectName("Primary")
        self.use_button.clicked.connect(self.accept)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        buttons = QHBoxLayout()
        buttons.addWidget(self.status, 1)
        buttons.addWidget(cancel)
        buttons.addWidget(self.use_button)

        panes = QHBoxLayout()
        panes.addWidget(left, 1)
        panes.addWidget(right, 1)
        column = QVBoxLayout(self)
        column.addLayout(panes, 1)
        column.addLayout(buttons)

        if layout is not None:
            self._restore(layout, names)
        self.refresh()

    # -- choices ------------------------------------------------------------------
    def set_header(self, line: int, transposed: bool) -> None:
        """The headers are in row (or column, when transposed) ``line``; roles start over."""
        self.source.header, self.source.transposed = line, transposed
        self.source.roles.clear()
        self.id_names.clear()
        self.refresh()

    def cycle(self, position: int) -> None:
        self.source.roles[position] = self.source.role(position).next()
        self.refresh()

    def _cell_clicked(self, index: QModelIndex) -> None:
        distance, position = self.source.place(index.row(), index.column())
        if distance == 0:
            self.cycle(position)

    def _restore(self, layout: Layout, names: tuple[str, ...]) -> None:
        self.source.header, self.source.transposed = layout.header, layout.transposed
        self.source.roles = {i: Role.ID for i in layout.ids} | {
            i: Role.LEFT_OUT for i in layout.left_out
        }
        if len(names) == len(layout.ids) + 2:
            self.id_names = dict(zip(layout.ids, names, strict=False))
            self.attribute_name, self.value_name = names[-2], names[-1]

    def _renamed(self, index: QModelIndex) -> None:
        if index.row() != 0:
            return
        ids = self.chosen_layout().ids
        column, name = index.column(), self.result_model.names[index.column()]
        if column < len(ids):
            self.id_names[ids[column]] = name
        elif column == len(ids):
            self.attribute_name = name
        else:
            self.value_name = name
        self._update_status()

    # -- result ------------------------------------------------------------------
    def chosen_layout(self) -> Layout:
        roles = self.source.roles
        return Layout(
            header=self.source.header,
            transposed=self.source.transposed,
            ids=tuple(sorted(i for i, r in roles.items() if r is Role.ID)),
            left_out=tuple(sorted(i for i, r in roles.items() if r is Role.LEFT_OUT)),
        )

    def names(self) -> tuple[str, ...]:
        return tuple(self.result_model.names)

    def summary(self) -> str:
        """One line for the page, e.g. "Keeps SKU; unpivots 12 columns into Month / Amount"."""
        layout = self.chosen_layout()
        kept = ", ".join(self.header_text(i) or f"#{i + 1}" for i in layout.ids)
        count = len(unpivoted_positions(self.source.rows, layout))
        line = f"Keeps {kept}; unpivots {count} column(s) into {' / '.join(self.names()[-2:])}"
        if layout.left_out:
            line += "; leaves out " + ", ".join(
                self.header_text(i) or f"#{i + 1}" for i in layout.left_out
            )
        return line

    def header_text(self, position: int) -> str:
        rows, line = self.source.rows, self.source.header
        if self.source.transposed:
            row = rows[position] if position < len(rows) else []
            return row[line] if line < len(row) else ""
        row = rows[line] if line < len(rows) else []
        return row[position] if position < len(row) else ""

    def refresh(self) -> None:
        self.source.changed()
        layout = self.chosen_layout()
        names = [self.id_names.get(i, self.header_text(i)) for i in layout.ids]
        try:
            preview = list(
                islice(unpivot_rows(self.source.rows, layout, self.skip_empty), PREVIEW_LIMIT)
            )
        except XlknifeError:
            preview = []
        self.result_model.set(
            kinds=["ID"] * len(layout.ids) + ["Headers", "Values"],
            names=[*names, self.attribute_name, self.value_name],
            hints=[""] * len(layout.ids) + ["e.g. Month", "e.g. Amount"],
            rows=preview,
        )
        self._update_status()

    def _update_status(self) -> None:
        try:
            check(self.source.rows, self.chosen_layout(), self.result_model.names)
        except XlknifeError as exc:
            self.status.setText(str(exc))
            self.use_button.setEnabled(False)
            return
        loaded = "" if self.source.complete else " (from the rows loaded so far)"
        self.status.setText(f"Ready. Preview shows {len(self.result_model.rows):,} rows{loaded}.")
        self.use_button.setEnabled(True)
