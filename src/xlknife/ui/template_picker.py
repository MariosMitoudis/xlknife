"""Window for drawing a PDF template: drag boxes over values and name each column.

The page is drawn at ``SCALE`` pixels per PDF point, so a box in the scene divided
by ``SCALE`` is the box in PDF points that ``core.template`` stores.
"""

from __future__ import annotations

from dataclasses import dataclass, replace
from pathlib import Path

from PyQt6.QtCore import QPointF, QRectF, Qt, pyqtSignal
from PyQt6.QtGui import QBrush, QColor, QImage, QMouseEvent, QPen, QPixmap
from PyQt6.QtWidgets import (
    QAbstractItemView,
    QDialog,
    QFileDialog,
    QGraphicsRectItem,
    QGraphicsScene,
    QGraphicsSimpleTextItem,
    QGraphicsView,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from xlknife.core.io import XlknifeError
from xlknife.core.ocr import OcrLanguage
from xlknife.core.pdf import RESERVED, PdfPreview, read_box
from xlknife.core.template import Box, Field, Template
from xlknife.ui.theme import P

SCALE = 1.5  # pixels per PDF point: an A4 page is about 890 x 1260 pixels
MIN_DRAG = 4  # pixels; a shorter drag is a click, not a box
TEMPLATE_FILTER = "xlknife template (*.json)"

NAME, PAGE, READS = range(3)


class PageView(QGraphicsView):
    """Shows one page; a left-button drag draws a box and emits it in scene pixels."""

    box_drawn = pyqtSignal(QRectF)

    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        self.page_scene = QGraphicsScene(self)
        self.setScene(self.page_scene)
        self.setDragMode(QGraphicsView.DragMode.NoDrag)
        self.setCursor(Qt.CursorShape.CrossCursor)
        self._start: QPointF | None = None
        self._rubber: QGraphicsRectItem | None = None

    def mousePressEvent(self, event: QMouseEvent | None) -> None:
        if event is not None and event.button() == Qt.MouseButton.LeftButton:
            self._start = self.mapToScene(event.position().toPoint())
            self._rubber = self.page_scene.addRect(
                QRectF(self._start, self._start), QPen(QColor(P.accent), 1, Qt.PenStyle.DashLine)
            )
            return
        super().mousePressEvent(event)

    def mouseMoveEvent(self, event: QMouseEvent | None) -> None:
        if event is not None and self._start is not None and self._rubber is not None:
            end = self.mapToScene(event.position().toPoint())
            self._rubber.setRect(QRectF(self._start, end).normalized())
            return
        super().mouseMoveEvent(event)

    def mouseReleaseEvent(self, event: QMouseEvent | None) -> None:
        if event is not None and self._start is not None and self._rubber is not None:
            rect = self._rubber.rect()
            self.page_scene.removeItem(self._rubber)
            self._start = self._rubber = None
            if rect.width() >= MIN_DRAG and rect.height() >= MIN_DRAG:
                self.box_drawn.emit(rect)
            return
        super().mouseReleaseEvent(event)


@dataclass
class _Drawn:
    field: Field
    reads: str


class TemplatePicker(QDialog):
    """Draw boxes on the first PDF of a folder; ``template()`` returns what was drawn."""

    def __init__(
        self,
        pdf: Path,
        language: OcrLanguage = OcrLanguage.LATIN,
        template: Template | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle(f"Pick fields - {pdf.name}")
        self.resize(1280, 860)
        self.preview = PdfPreview(pdf, language)
        self.page = 1
        self.drawn: list[_Drawn] = []

        self.view = PageView()
        self.view.box_drawn.connect(self._add_box)
        self.prev_button = QPushButton("Previous page")
        self.next_button = QPushButton("Next page")
        self.page_label = QLabel()
        self.prev_button.clicked.connect(lambda: self.show_page(self.page - 1))
        self.next_button.clicked.connect(lambda: self.show_page(self.page + 1))
        nav = QHBoxLayout()
        nav.addWidget(self.prev_button)
        nav.addWidget(self.page_label)
        nav.addWidget(self.next_button)
        nav.addStretch(1)
        hint = QLabel("Drag over a value to add a field. Each field becomes a column.")
        hint.setObjectName("Hint")
        nav.addWidget(hint)
        left = QVBoxLayout()
        left.addLayout(nav)
        left.addWidget(self.view, 1)

        self.table = QTableWidget(0, 3)
        self.table.setHorizontalHeaderLabels(["Column name", "Page", "Reads"])
        header = self.table.horizontalHeader()
        assert header is not None
        header.setSectionResizeMode(READS, QHeaderView.ResizeMode.Stretch)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.table.itemChanged.connect(self._renamed)
        self.table.itemSelectionChanged.connect(self._selected)
        self.delete_button = QPushButton("Delete field")
        self.delete_button.clicked.connect(self._delete)
        self.save_button = QPushButton("Save template...")
        self.save_button.clicked.connect(self._save)
        self.use_button = QPushButton("Use these fields")
        self.use_button.setObjectName("Primary")
        self.use_button.clicked.connect(self._use)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        buttons = QHBoxLayout()
        for b in (self.delete_button, self.save_button):
            buttons.addWidget(b)
        buttons.addStretch(1)
        buttons.addWidget(cancel)
        buttons.addWidget(self.use_button)
        right = QVBoxLayout()
        right.addWidget(self.table, 1)
        right.addLayout(buttons)

        layout = QHBoxLayout(self)
        layout.addLayout(left, 3)
        layout.addLayout(right, 2)

        for f in template.fields if template else ():
            if f.page <= self.preview.page_count:
                self._append(f)
        self.show_page(1)

    # -- result ---------------------------------------------------------------
    def template(self) -> Template:
        return Template(tuple(d.field for d in self.drawn))

    # -- pages and boxes --------------------------------------------------------
    def show_page(self, number: int) -> None:
        self.page = max(1, min(number, self.preview.page_count))
        image = self.preview.image(self.page, SCALE)
        data = image.tobytes("raw", "RGB")
        width, height = image.width, image.height
        qimage = QImage(data, width, height, 3 * width, QImage.Format.Format_RGB888)
        scene = self.view.page_scene
        scene.clear()
        scene.addPixmap(QPixmap.fromImage(qimage.copy()))
        scene.setSceneRect(0, 0, image.width, image.height)
        for i, d in enumerate(self.drawn):
            if d.field.page == self.page:
                self._paint(i)
        self.page_label.setText(f"Page {self.page} of {self.preview.page_count}")
        self.prev_button.setEnabled(self.page > 1)
        self.next_button.setEnabled(self.page < self.preview.page_count)

    def _add_box(self, rect: QRectF) -> None:
        box: Box = (
            rect.left() / SCALE,
            rect.top() / SCALE,
            rect.right() / SCALE,
            rect.bottom() / SCALE,
        )
        taken = {d.field.name for d in self.drawn}
        n = len(self.drawn) + 1  # numbered by position, skipping names already in use
        while f"Field {n}" in taken:
            n += 1
        name = f"Field {n}"
        self._append(Field(name, self.page, box))
        self._paint(len(self.drawn) - 1)
        self.table.selectRow(len(self.drawn) - 1)

    def _append(self, field: Field) -> None:
        reads = read_box(self.preview.words(field.page), field.box).text
        self.drawn.append(_Drawn(field, reads))
        row = self.table.rowCount()
        self.table.blockSignals(True)
        self.table.insertRow(row)
        self.table.setItem(row, NAME, QTableWidgetItem(field.name))
        for col, text in ((PAGE, str(field.page)), (READS, reads.replace("\n", " / "))):
            item = QTableWidgetItem(text or "(nothing)")
            item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
            item.setToolTip(reads)
            self.table.setItem(row, col, item)
        self.table.blockSignals(False)

    def _paint(self, index: int) -> None:
        field = self.drawn[index].field
        x0, top, x1, bottom = (v * SCALE for v in field.box)
        selected = index in self._selected_rows()
        color = QColor(P.accent)
        fill = QColor(color)
        fill.setAlpha(70 if selected else 35)
        self.view.page_scene.addRect(
            QRectF(x0, top, x1 - x0, bottom - top), QPen(color, 3 if selected else 2), QBrush(fill)
        )
        if not selected:
            return
        # Only the selected box gets its name: in a tight form, labels on every box
        # would cover the rows around them. The table lists every name anyway.
        label = QGraphicsSimpleTextItem(field.name)
        label.setBrush(QBrush(QColor(P.accent_text)))
        size = label.boundingRect()
        label.setPos(x0 + 3, top - size.height() - 3)
        tag = QRectF(x0, top - size.height() - 5, size.width() + 6, size.height() + 4)
        self.view.page_scene.addRect(tag, QPen(color), QBrush(color))
        self.view.page_scene.addItem(label)

    def _selected_rows(self) -> set[int]:
        return {i.row() for i in self.table.selectedIndexes()}

    # -- table actions ----------------------------------------------------------
    def _renamed(self, item: QTableWidgetItem) -> None:
        if item.column() == NAME:
            d = self.drawn[item.row()]
            d.field = replace(d.field, name=item.text().strip())
            self.show_page(self.page)

    def _selected(self) -> None:
        rows = self._selected_rows()
        if rows and self.drawn[min(rows)].field.page != self.page:
            self.show_page(self.drawn[min(rows)].field.page)
        else:
            self.show_page(self.page)

    def _delete(self) -> None:
        rows = self._selected_rows()
        if not rows:
            return
        row = min(rows)
        self.table.blockSignals(True)  # removing the row changes the selection mid-way
        self.table.removeRow(row)
        self.table.blockSignals(False)
        del self.drawn[row]
        self.table.clearSelection()
        self.show_page(self.page)

    def _checked(self) -> Template | None:
        template = self.template()
        try:
            template.check(RESERVED)
        except XlknifeError as exc:
            QMessageBox.warning(self, "Fields", str(exc))
            return None
        return template

    def _save(self) -> None:
        template = self._checked()
        if template is None:
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "Save template", str(self.preview.path.with_suffix(".json")), TEMPLATE_FILTER
        )
        if path:
            template.save(Path(path))

    def _use(self) -> None:
        if self._checked() is not None:
            self.accept()

    def done(self, result: int) -> None:
        self.preview.close()
        super().done(result)
