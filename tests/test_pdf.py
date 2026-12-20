from pathlib import Path

import pytest
from openpyxl import load_workbook

from xlknife.core import pdf as pdf_module
from xlknife.core.excel import FILL_REVIEW
from xlknife.core.io import XlknifeError
from xlknife.core.ocr import Word, ocr_available
from xlknife.core.pdf import (
    Cell,
    PdfMode,
    PdfOptions,
    group_lines,
    parse_fields,
    pdf_to_excel,
    words_to_table,
)

ROWS = [["Code", "Item", "Qty"]] + [
    [f"{i:04d}", f"Widget model {i}", str(i % 7)] for i in range(1, 61)
]


def sheet(path: Path) -> list[tuple]:
    return list(load_workbook(path).active.iter_rows(values_only=True))


def w(x0: float, text: str, top: float = 0, width: float | None = None, conf=None) -> Word:
    return Word(x0, x0 + (width or 6 * len(text)), top, top + 10, text, conf)


# -- layout ------------------------------------------------------------------ #
def test_group_lines_tolerates_slightly_uneven_baselines():
    lines = group_lines([w(50, "b", top=1.5), w(0, "a"), w(0, "c", top=20)])
    assert [[x.text for x in line] for line in lines] == [["a", "b"], ["c"]]


def test_words_to_table_joins_close_words_and_keeps_empty_cells():
    words = [w(0, "Code"), w(100, "Item"), w(200, "Qty")]
    words += [w(0, "0001", 20), w(100, "Big", 20), w(121, "chair", 20), w(200, "2", 20)]
    words += [w(0, "0002", 40), w(200, "5", 40)]  # no item
    words += [w(0, "Page 1 of 1", 60)]  # lone line: dropped
    rows = [[c.text for c in r] for r in words_to_table(words)]
    assert rows == [["Code", "Item", "Qty"], ["0001", "Big chair", "2"], ["0002", "", "5"]]


def test_words_to_table_splits_an_ocr_box_spanning_two_columns_but_not_a_title():
    words = [w(80, "Price list 2026", conf=0.99)]  # a title over the columns
    words += [w(0, "Code Item", 20, width=126, conf=0.99), w(200, "Qty", 20, conf=0.99)]
    words += [
        w(0, "0001", 40, conf=0.98),
        w(100, "Chair", 40, conf=0.97),
        w(200, "2", 40, conf=0.9),
    ]
    rows = words_to_table(words)
    assert [[c.text for c in r] for r in rows] == [["Code", "Item", "Qty"], ["0001", "Chair", "2"]]
    assert rows[1][2].confidence == 0.9


def test_close_ocr_boxes_stay_separate_cells():
    # Padded OCR boxes 8pt apart, as on Linux CI: joining them would merge columns.
    def box(x0, x1, text):
        return Word(x0, x1, 0, 17, text, 0.99)

    line = group_lines([box(228, 256, "0004"), box(264, 339, "Widget model 4"), box(346, 356, "4")])
    assert [s.cell.text for s in pdf_module._cells(line[0])] == ["0004", "Widget model 4", "4"]


def test_parse_fields():
    lines = [
        [Cell("Invoice No: 0021")],
        [Cell("Meeting at 10:30")],
        [Cell("Total:")],
        [Cell("Note: a"), Cell("b", 0.8)],
        [Cell("Note: c")],
    ]
    fields = parse_fields(lines)
    assert {k: v.text for k, v in fields.items()} == {
        "Invoice No": "0021",
        "Note": "a b",
        "Note (2)": "c",
    }
    assert fields["Note"].confidence == 0.8


# -- end to end, text layer ---------------------------------------------------- #
def test_ruled_table_over_two_pages_keeps_every_value(write_pdf, tmp_path):
    write_pdf("in/stock.pdf", ["Stock report"], ROWS)
    result = pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx")
    data = sheet(tmp_path / "out.xlsx")
    assert data[0] == ("Source File", "Page", "Code", "Item", "Qty")
    assert [r[2:] for r in data[1:]] == [tuple(r) for r in ROWS[1:]]  # repeated header dropped
    assert {r[1] for r in data[1:]} == {"1", "2"}
    assert result.pages_read == 2 and result.rows_written == 60


def test_borderless_table_and_header_alignment_across_files(write_pdf, tmp_path):
    write_pdf("in/a.pdf", table=ROWS[:4], ruled=False)
    write_pdf("in/b.pdf", table=[["Qty", "Code"], ["9", "=SUM(A1)"]], ruled=False)
    pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx")
    data = sheet(tmp_path / "out.xlsx")
    assert data[0] == ("Source File", "Page", "Code", "Item", "Qty")
    assert data[1] == ("a.pdf", "1", "0001", "Widget model 1", "1")
    assert data[-1] == ("b.pdf", "1", "=SUM(A1)", None, "9")  # stays text, not a formula


def test_fields_mode_one_row_per_pdf(write_pdf, tmp_path):
    write_pdf("in/a.pdf", ["Invoice No: 0021", "Total: 1.234,50", "Thanks!"])
    write_pdf("in/b.pdf", ["Invoice No: 0022", "Due: 2026-02-01"])
    pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx", PdfOptions(mode=PdfMode.FIELDS))
    assert sheet(tmp_path / "out.xlsx") == [
        ("Source File", "Page", "Invoice No", "Total", "Due"),
        ("a.pdf", "1", "0021", "1.234,50", None),
        ("b.pdf", "1", "0022", None, "2026-02-01"),
    ]


def test_text_mode_handles_greek(write_pdf, tmp_path):
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont

    candidates = [
        "C:/Windows/Fonts/arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/System/Library/Fonts/Supplemental/Arial.ttf",
    ]
    font = next((Path(c) for c in candidates if Path(c).exists()), None)
    if font is None:
        pytest.skip("needs a font with Greek glyphs")
    pdfmetrics.registerFont(TTFont("ArialGreek", str(font)))
    write_pdf("in/a.pdf", ['<font name="ArialGreek">Καρέκλα γραφείου 0012</font>', "Line two"])
    pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx", PdfOptions(mode=PdfMode.TEXT))
    assert sheet(tmp_path / "out.xlsx")[1:] == [
        ("a.pdf", "1", "1", "Καρέκλα γραφείου 0012"),
        ("a.pdf", "1", "2", "Line two"),
    ]


def test_bad_pdfs_are_skipped_and_named(write_pdf, tmp_path):
    write_pdf("in/good.pdf", ["Total: 5"])
    write_pdf("in/locked.pdf", ["Total: 6"], password="secret")
    (tmp_path / "in" / "broken.pdf").write_bytes(b"not a pdf")
    result = pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx", PdfOptions(mode=PdfMode.FIELDS))
    assert result.files_read == 1
    reasons = dict((p.name, why) for p, why in result.skipped)
    assert set(reasons) == {"broken.pdf", "locked.pdf"}
    assert reasons["locked.pdf"] == "password-protected"
    assert any("Skipped broken.pdf" in line for line in result.summary_lines())


def test_empty_folder_and_missing_folder(tmp_path):
    with pytest.raises(XlknifeError, match="No PDF files"):
        pdf_to_excel(tmp_path, tmp_path / "out.xlsx")
    with pytest.raises(XlknifeError, match="Not a folder"):
        pdf_to_excel(tmp_path / "nope", tmp_path / "out.xlsx")


def test_subfolders_are_labelled_with_their_path(write_pdf, tmp_path):
    write_pdf("in/2025/a.pdf", ["Total: 5"])
    options = PdfOptions(mode=PdfMode.FIELDS, recursive=True)
    pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx", options)
    assert sheet(tmp_path / "out.xlsx")[1][0] == str(Path("2025") / "a.pdf")


# -- scanned pages ------------------------------------------------------------- #
def test_scanned_pages_without_ocr_are_reported_not_hidden(write_pdf, tmp_path, monkeypatch):
    write_pdf("in/scan.pdf", ["Total: 5"], scanned=True)
    monkeypatch.setattr(pdf_module, "ocr_available", lambda: False)
    result = pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx")
    assert result.pages_needing_ocr == 1
    assert "pip install xlknife[ocr]" in result.summary_lines()[-1]


@pytest.mark.skipif(not ocr_available(), reason="OCR extra not installed")
def test_scanned_table_is_read_with_confidence_and_review_marks(write_pdf, tmp_path):
    write_pdf("in/scan.pdf", table=ROWS[:6], scanned=True)
    options = PdfOptions(review_below=1.01)  # flag everything, to see the marks
    result = pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx", options)
    data = sheet(tmp_path / "out.xlsx")
    assert data[0] == ("Source File", "Page", "Code", "Item", "Qty", "OCR Confidence")
    assert [r[2:5] for r in data[1:]] == [tuple(r) for r in ROWS[1:6]]
    assert all(0.5 < r[5] <= 1 for r in data[1:])
    assert result.ocr_pages == 1 and result.cells_to_review == 15
    ws = load_workbook(tmp_path / "out.xlsx").active
    assert ws["C2"].fill.fgColor.rgb.endswith(FILL_REVIEW.fgColor.rgb[-6:])
