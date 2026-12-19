"""Render each tool page to docs/screenshots/*.png (used in the README).

Usage: python scripts/screenshots.py
"""

from __future__ import annotations

import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook
from PyQt6.QtCore import QTimer
from PyQt6.QtWidgets import QApplication

from xlknife.ui.main_window import MainWindow
from xlknife.ui.theme import apply_theme

OUT = Path(__file__).resolve().parents[1] / "docs" / "screenshots"


def _xlsx(path: Path, rows: list[list[object]]) -> Path:
    wb = Workbook()
    for r in rows:
        wb.active.append(r)
    wb.save(path)
    return path


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="xlknife-shots-"))
    old = _xlsx(tmp / "inventory_march.xlsx", [["SKU", "Item", "Qty"], ["021", "Bolt", 5]])
    new = _xlsx(tmp / "inventory_april.xlsx", [["SKU", "Item", "Qty"], ["021", "Bolt", 7]])
    (tmp / "invoices").mkdir()
    for i in range(3):
        _xlsx(tmp / "invoices" / f"branch_{i}.xlsx", [["Invoice", "Amount"], [f"00{i}", 10]])
    csv = tmp / "transactions_2025.csv"
    csv.write_text("ID,Amount\n001,5\n")
    (tmp / "supplier_invoices").mkdir()
    (tmp / "supplier_invoices" / "inv_0021.pdf").write_bytes(b"%PDF-1.4\n")

    app = QApplication(sys.argv)
    apply_theme(app)
    win = MainWindow()
    win.resize(1120, 820)
    diff, merge, split, match, pdf = win.pages
    diff.old_file.set_path(old)
    diff.new_file.set_path(new)
    diff.key.setCurrentText("SKU")
    merge.folder.set_path(tmp / "invoices")
    merge.clean.setChecked(True)
    split.csv.set_path(csv)
    match.left_file.set_path(new)
    match.right_file.set_path(old)
    pdf.folder.set_path(tmp / "supplier_invoices")
    win.show()

    OUT.mkdir(parents=True, exist_ok=True)
    names = ["compare", "merge", "split", "match", "pdf"]
    if "--tall" in sys.argv:
        win.resize(1120, 1400)

    def shoot(i: int = 0) -> None:
        if i == len(names):
            app.quit()
            return
        win.nav.button(i).click()
        QTimer.singleShot(
            250, lambda: (win.grab().save(str(OUT / f"{names[i]}.png")), shoot(i + 1))
        )

    QTimer.singleShot(400, shoot)
    return app.exec()


if __name__ == "__main__":
    raise SystemExit(main())
