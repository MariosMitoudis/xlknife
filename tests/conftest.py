from __future__ import annotations

from collections.abc import Callable, Sequence
from pathlib import Path

import pytest
from openpyxl import Workbook

WriteXlsx = Callable[..., Path]


@pytest.fixture
def write_xlsx(tmp_path: Path) -> WriteXlsx:
    """Create an .xlsx from rows; the first row is the header."""

    def _write(
        name: str,
        rows: Sequence[Sequence[object]],
        sheet: str = "Sheet1",
        extra_sheets: dict[str, Sequence[Sequence[object]]] | None = None,
    ) -> Path:
        wb = Workbook()
        ws = wb.active
        ws.title = sheet
        for row in rows:
            ws.append(list(row))
        for title, sheet_rows in (extra_sheets or {}).items():
            extra = wb.create_sheet(title)
            for row in sheet_rows:
                extra.append(list(row))
        path = tmp_path / name
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(path)
        return path

    return _write


@pytest.fixture
def write_csv(tmp_path: Path) -> Callable[[str, str], Path]:
    def _write(name: str, text: str, encoding: str = "utf-8") -> Path:
        path = tmp_path / name
        path.write_bytes(text.encode(encoding))  # exact bytes, no \r\n translation
        return path

    return _write


@pytest.fixture
def write_pdf(tmp_path: Path) -> Callable[..., Path]:
    """Create a PDF with lines of text and/or a table; ``scanned`` drops the text layer."""
    pytest.importorskip("reportlab")

    def _write(
        name: str,
        lines: Sequence[str] = (),
        table: Sequence[Sequence[str]] | None = None,
        ruled: bool = True,
        scanned: bool = False,
        password: str | None = None,
    ) -> Path:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.platypus import Paragraph, SimpleDocTemplate, Table, TableStyle

        path = tmp_path / name
        path.parent.mkdir(parents=True, exist_ok=True)
        doc = SimpleDocTemplate(str(path), pagesize=A4, encrypt=password)
        story: list[object] = [Paragraph(line, getSampleStyleSheet()["Normal"]) for line in lines]
        if table is not None:
            t = Table([list(r) for r in table], repeatRows=1)
            if ruled:
                t.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), 0.5, colors.black)]))
            story.append(t)
        doc.build(story)
        if scanned:
            import pypdfium2 as pdfium

            pdf = pdfium.PdfDocument(str(path))
            images = [page.render(scale=200 / 72).to_pil().convert("L") for page in pdf]
            pdf.close()
            images[0].save(path, save_all=True, append_images=images[1:], resolution=200)
        return path

    return _write
