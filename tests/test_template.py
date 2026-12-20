from pathlib import Path

import pdfplumber
import pytest
from openpyxl import load_workbook

from conftest import INVOICE_BOXES
from xlknife.core import pdf as pdf_module
from xlknife.core.io import XlknifeError
from xlknife.core.ocr import Word, ocr_available
from xlknife.core.pdf import PdfMode, PdfOptions, pdf_to_excel, read_box, straight_words
from xlknife.core.template import Field, Template


def template(*names: str, page: int = 1) -> Template:
    return Template(tuple(Field(n, page, INVOICE_BOXES[n]) for n in names))


def run(tmp_path: Path, tpl: Template) -> list[tuple]:
    pdf_to_excel(
        tmp_path / "in", tmp_path / "out.xlsx", PdfOptions(modes=(PdfMode.TEMPLATE,), template=tpl)
    )
    return list(load_workbook(tmp_path / "out.xlsx")["PDFs"].iter_rows(values_only=True))


# -- reading a box ------------------------------------------------------------- #
def test_read_box_goes_by_word_centre_and_keeps_lines():
    words = [
        Word(10, 40, 0, 10, "Test"),
        Word(44, 90, 0, 10, "Business"),
        Word(10, 30, 14, 24, "0021", 0.8),
        Word(95, 140, 0, 10, "outside"),  # centre right of the box
    ]
    cell = read_box(words, (8, -2, 100, 26))  # cuts "outside" in half: left out
    assert cell.text == "Test Business\n0021"
    assert cell.confidence == 0.8


def test_watermark_letters_stay_out_of_the_box(write_invoice, tmp_path):
    path = write_invoice("in/a.pdf", "0021", "$93.50")
    with pdfplumber.open(path) as pdf:
        page = pdf.pages[0]
        everything = pdf_module._words(page)
        straight = straight_words(page)
    box = INVOICE_BOXES["Customer"]
    # The test means something only if the watermark really crosses the box.
    assert read_box(everything, box).text != read_box(straight, box).text
    assert read_box(straight, box).text == "Test Business\n123 Somewhere St\nMelbourne 3000"


# -- end to end ---------------------------------------------------------------- #
def test_each_box_is_a_column_and_each_pdf_a_row(write_invoice, tmp_path):
    write_invoice("in/a.pdf", "0021", "$93.50")
    write_invoice("in/b.pdf", "=SUM(A1)", "$7.00", customer=["Other Ltd"])
    rows = run(tmp_path, template("Invoice No", "Total", "Customer"))
    assert rows == [
        ("PDF ID", "Source File", "Pages", "Signatures", "Invoice No", "Total", "Customer"),
        ("PDF-0001", "a.pdf", "1", None, "0021", "$93.50", rows[1][6]),
        ("PDF-0002", "b.pdf", "1", None, "=SUM(A1)", "$7.00", "Other Ltd"),  # stays text
    ]
    assert rows[1][6] == "Test Business\n123 Somewhere St\nMelbourne 3000"


def test_box_on_a_page_the_pdf_lacks_is_empty(write_invoice, tmp_path):
    write_invoice("in/a.pdf", "0001", "$1.00", notes="Deliver Monday")
    write_invoice("in/b.pdf", "0002", "$2.00")  # one page only
    tpl = Template((*template("Invoice No").fields, Field("Notes", 2, INVOICE_BOXES["Notes"])))
    rows = run(tmp_path, tpl)
    assert [r[4:] for r in rows[1:]] == [("0001", "Deliver Monday"), ("0002", None)]


def test_template_mode_needs_fields(write_invoice, tmp_path):
    write_invoice("in/a.pdf", "0001", "$1.00")
    with pytest.raises(XlknifeError, match="Pick the fields"):
        pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx", PdfOptions(modes=(PdfMode.TEMPLATE,)))
    with pytest.raises(XlknifeError, match="adds itself"):
        run(tmp_path, Template((Field("Pages", 1, (0, 0, 9, 9)),)))


@pytest.mark.skipif(not ocr_available(), reason="OCR extra not installed")
def test_scanned_invoice_is_read_with_ocr(write_invoice, tmp_path):
    write_invoice("in/a.pdf", "0021", "$93.50", scanned=True)
    rows = run(tmp_path, template("Invoice No", "Total"))
    assert rows[0][-1] == "OCR Confidence"
    assert rows[1][4:6] == ("0021", "$93.50")
    assert 0.5 < rows[1][6] <= 1


# -- the template itself ------------------------------------------------------- #
def test_template_saves_and_loads(tmp_path):
    tpl = Template((Field("Τιμή", 2, (10.123, 20, 5, 30)),))
    tpl.save(tmp_path / "t.json")
    loaded = Template.load(tmp_path / "t.json")
    assert loaded.fields == (Field("Τιμή", 2, (5.0, 20.0, 10.12, 30.0)),)  # box normalised


@pytest.mark.parametrize("text", ["not json", '{"fields": []}', '{"xlknife_template": 1}'])
def test_a_bad_template_file_is_reported(tmp_path, text):
    (tmp_path / "t.json").write_text(text, encoding="utf-8")
    with pytest.raises(XlknifeError, match=r"Could not read the template t\.json"):
        Template.load(tmp_path / "t.json")


@pytest.mark.parametrize(
    ("names", "message"),
    [((), "no fields"), (("  ",), "needs a name"), (("A", "A"), "Two fields are called")],
)
def test_template_names_are_checked(names, message):
    with pytest.raises(XlknifeError, match=message):
        Template(tuple(Field(n, 1, (0, 0, 1, 1)) for n in names)).check()


# -- several modes in one run -------------------------------------------------- #
def test_one_run_reads_every_mode_from_one_pass(write_pdf, tmp_path, monkeypatch):
    path = write_pdf("in/a.pdf", ["Total: 0021"], table=[["Code", "Qty"], ["021", "5"]])
    with pdfplumber.open(path) as pdf:
        word = next(w for w in pdf.pages[0].extract_words() if w["text"] == "0021")
    box = (word["x0"] - 2, word["top"] - 2, word["x1"] + 2, word["bottom"] + 2)
    opened = []
    real_pages = pdf_module._Reader.pages

    def counting_pages(self, path, on_page):
        opened.append(path.name)
        return real_pages(self, path, on_page)

    monkeypatch.setattr(pdf_module._Reader, "pages", counting_pages)
    pdf_to_excel(
        tmp_path / "in",
        tmp_path / "out.xlsx",
        PdfOptions(modes=tuple(PdfMode), template=Template((Field("Total", 1, box),))),
    )
    assert opened == ["a.pdf"]  # one pass, however many modes
    wb = load_workbook(tmp_path / "out.xlsx")
    assert wb.sheetnames == ["PDFs", "Table 1", "Text"]
    header, row = wb["PDFs"].iter_rows(values_only=True)
    found = dict(zip(header, row, strict=True))
    assert found["Tables"] == "1" and found["Table Pages"] == "Table 1 (p. 1)"
    assert found["Total"] == "0021"  # from Fields
    assert found["Total (2)"] == "0021"  # from the template box: same name, kept apart
    assert int(found["Lines"]) >= 3
    assert list(wb["Table 1"].iter_rows(values_only=True))[1][3:] == ("021", "5")


def test_no_mode_is_refused(write_pdf, tmp_path):
    write_pdf("in/a.pdf", ["x"])
    with pytest.raises(XlknifeError, match="at least one"):
        pdf_to_excel(tmp_path / "in", tmp_path / "out.xlsx", PdfOptions(modes=()))
