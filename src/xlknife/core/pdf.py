"""Turn a folder of PDFs into one Excel workbook.

Every page is reduced to the same thing: **words with positions**. A page with a
text layer gives them directly (pdfplumber); a scanned page is rendered
(pypdfium2) and read with OCR. One layout step then turns words into lines,
cells and columns, which is why the tool does not care what kind of PDF it gets.

The ``PDFs`` sheet has exactly one row per file, keyed by a generated
``PDF ID`` (file names can repeat across subfolders), with its page count and
digital signatures. The user picks any mix of modes for the rest; each PDF is
read once, OCR included, and every chosen mode reads the same pages:

* **Tables**: each distinct table header gets its own sheet (``Table 1``...),
  every row keyed by ``PDF ID``; the same table from many files shares a sheet
* **Fields**: one column per ``Label: value`` pair on the file's own row
* **Text**: every line on a ``Text`` sheet, keyed by ``PDF ID``
* **Template**: boxes the user drew on one PDF, read from every PDF; one
  column per box on the file's row (``core/template.py``)

OCR text is never presented as certain: every row from a scanned page carries
its lowest OCR confidence, and doubtful cells are highlighted for review.
See ``docs/design/pdf-to-excel.md`` for the research behind these choices.
"""

from __future__ import annotations

import re
import statistics
from collections.abc import Callable, Iterator
from dataclasses import dataclass, field
from enum import Enum
from functools import partial
from pathlib import Path
from typing import Any

import numpy as np
import pdfplumber
import pypdfium2 as pdfium
from openpyxl import Workbook

from xlknife.core.excel import (
    FILL_REVIEW,
    TEXT_FORMAT,
    autofit_columns,
    write_cell,
    write_header,
)
from xlknife.core.io import (
    EXCEL_MAX_ROWS,
    ProgressFn,
    XlknifeError,
    check_output,
    dedupe_headers,
    find_files,
    noop_progress,
)
from xlknife.core.ocr import OcrEngine, OcrLanguage, Word, ocr_available
from xlknife.core.signatures import read_signatures
from xlknife.core.template import Box, Template

# 2x misread 2 of 60 table rows in testing, 3x read all of them correctly.
RENDER_SCALE = 3.0

MAIN_SHEET = "PDFs"
ID_COLUMN = "PDF ID"
SOURCE_COLUMN = "Source File"
PAGE_COLUMN = "Page"
PAGES_COLUMN = "Pages"
SIGNATURES_COLUMN = "Signatures"
NOTE_COLUMN = "Note"
TABLE_PAGES_COLUMN = "Table Pages"
CONFIDENCE_COLUMN = "OCR Confidence"
# Column names the tool writes itself; a PDF's own header or label never replaces them.
RESERVED = (
    ID_COLUMN,
    SOURCE_COLUMN,
    PAGE_COLUMN,
    PAGES_COLUMN,
    SIGNATURES_COLUMN,
    NOTE_COLUMN,
    CONFIDENCE_COLUMN,
)


class PdfMode(str, Enum):
    TABLES = "Tables"
    FIELDS = "Fields"
    TEXT = "Text"
    TEMPLATE = "Template"


@dataclass(frozen=True)
class PdfOptions:
    modes: tuple[PdfMode, ...] = (PdfMode.TABLES,)
    recursive: bool = False
    ocr_language: OcrLanguage = OcrLanguage.LATIN
    review_below: float = 0.90  # OCR confidence under which a cell is highlighted
    template: Template | None = None  # the boxes to read, for PdfMode.TEMPLATE

    def uses(self, mode: PdfMode) -> bool:
        return mode in self.modes


@dataclass(frozen=True)
class Cell:
    text: str
    confidence: float | None = None  # None: read from a text layer, so certain


Row = list[Cell]


@dataclass
class PdfResult:
    output: Path
    files_read: int = 0
    pages_read: int = 0
    ocr_pages: int = 0
    rows_written: int = 0
    sheets_written: int = 0
    cells_to_review: int = 0
    pages_needing_ocr: int = 0
    skipped: list[tuple[Path, str]] = field(default_factory=list)

    @property
    def outputs(self) -> list[Path]:
        return [self.output]

    def summary_lines(self) -> list[str]:
        lines = [
            f"Read {self.files_read} PDF(s), {self.pages_read} page(s)",
            f"{self.rows_written:,} rows written to {self.sheets_written} sheet(s)",
        ]
        if self.ocr_pages:
            lines.append(f"{self.ocr_pages} scanned page(s) read with OCR")
        if self.cells_to_review:
            lines.append(f"{self.cells_to_review:,} low-confidence cell(s) highlighted for review")
        if self.pages_needing_ocr:
            lines.append(
                f"{self.pages_needing_ocr} scanned page(s) skipped: install OCR with "
                "pip install xlknife[ocr]"
            )
        lines += [f"Skipped {path.name}: {why}" for path, why in self.skipped]
        return lines


# --------------------------------------------------------------------------- #
# Layout: words -> lines -> cells -> columns. Pure functions, no PDF needed.
# --------------------------------------------------------------------------- #
def group_lines(words: list[Word]) -> list[list[Word]]:
    """Group words into lines by vertical position, each sorted left to right."""
    if not words:
        return []
    tolerance = 0.5 * statistics.median(w.bottom - w.top for w in words)
    lines: list[list[Word]] = []
    centre = 0.0
    for word in sorted(words, key=lambda w: (w.top + w.bottom) / 2):
        middle = (word.top + word.bottom) / 2
        if lines and abs(middle - centre) <= tolerance:
            lines[-1].append(word)
            centre += (middle - centre) / len(lines[-1])  # running mean of the line
        else:
            lines.append([word])
            centre = middle
    return [sorted(line, key=lambda w: w.x0) for line in lines]


@dataclass(frozen=True)
class _Span:
    x0: float
    x1: float
    cell: Cell


def _cells(line: list[Word]) -> list[_Span]:
    """Join text-layer words closer than half a text height into one cell.

    A space is about 0.3 of the text height; table columns are further apart.
    OCR boxes are never joined: OCR already groups a phrase into one box, and
    its padded boxes make neighbouring columns look closer than they are.
    """
    gap = 0.5 * statistics.median(w.bottom - w.top for w in line)
    spans: list[_Span] = []
    for w in line:
        if spans and w.confidence is None and w.x0 - spans[-1].x1 < gap:
            prev = spans[-1]
            spans[-1] = _Span(
                prev.x0, w.x1, Cell(f"{prev.cell.text} {w.text}", _min(prev.cell, w.confidence))
            )
        else:
            spans.append(_Span(w.x0, w.x1, Cell(w.text, w.confidence)))
    return spans


def _min(cell: Cell, confidence: float | None) -> float | None:
    known = [c for c in (cell.confidence, confidence) if c is not None]
    return min(known) if known else None


def words_to_table(words: list[Word]) -> list[Row]:
    """Rebuild a table from positioned words; the first row is the header.

    The most common number of cells per line is taken as the column count, and
    lines with exactly that many cells fix where each column starts and ends.
    """
    lines = [_cells(line) for line in group_lines(words)]
    counts = [len(spans) for spans in lines if len(spans) >= 2]
    if not counts:
        return []
    # Ties go to the wider count: merged OCR boxes only ever make a line look narrower.
    width = max(counts, key=lambda n: (counts.count(n), n))
    reference = [spans for spans in lines if len(spans) == width]
    lefts = [statistics.median(s[i].x0 for s in reference) for i in range(width)]
    rights = [statistics.median(s[i].x1 for s in reference) for i in range(width)]
    bounds = [(rights[i] + lefts[i + 1]) / 2 for i in range(width - 1)]

    # Lone boxes (titles, notes) are left alone; only table lines are split.
    lines = [
        [piece for span in spans for piece in _split(span, bounds)] if len(spans) >= 2 else spans
        for spans in lines
    ]
    first = next(i for i, spans in enumerate(lines) if len(spans) >= width)
    rows: list[Row] = []
    for spans in lines[first:]:
        # shortcut: lines with fewer than 2 cells (page numbers, notes) are dropped,
        # which also drops genuine one-value rows; revisit if users report it.
        if len(spans) < 2:
            continue
        row = [Cell("")] * width
        for span in spans:
            col = sum((span.x0 + span.x1) / 2 > b for b in bounds)
            old = row[col]
            text = f"{old.text} {span.cell.text}".strip()
            row[col] = Cell(
                text, _min(old, span.cell.confidence) if old.text else span.cell.confidence
            )
        rows.append(row)
    return rows


def _split(span: _Span, bounds: list[float]) -> list[_Span]:
    """Split a cell that crosses a column boundary back into its words.

    OCR often returns neighbouring words as one box ("Code Item"). Each word's
    position is estimated from its share of the characters.
    """
    crosses = any(span.x0 < b < span.x1 for b in bounds)
    words = span.cell.text.split(" ")
    if not crosses or len(words) == 1:
        return [span]
    per_char = (span.x1 - span.x0) / len(span.cell.text)
    pieces, start = [], 0
    for word in words:
        x0 = span.x0 + start * per_char
        pieces.append(_Span(x0, x0 + len(word) * per_char, Cell(word, span.cell.confidence)))
        start += len(word) + 1
    return pieces


# A colon between two digits is a time or ratio ("10:30"), not a label.
_FIELD_RE = re.compile(r"^\s*(?P<label>[^:]{1,60}?)\s*(?:(?<!\d):|:(?!\d))\s*(?P<value>.*\S)\s*$")


def parse_fields(lines: list[Row], reserved: tuple[str, ...] = ()) -> dict[str, Cell]:
    """``Label: value`` pairs from lines of text.

    A label that repeats, or matches one of ``reserved``, gets ``(2)``.
    """
    fields: dict[str, Cell] = {}
    for line in lines:
        text = " ".join(c.text for c in line)
        match = _FIELD_RE.match(text)
        # A label needs a letter, so "2026: 5" is not a field.
        if not match or not re.search(r"[^\W\d_]", match["label"]):
            continue
        confidence = min((c.confidence for c in line if c.confidence is not None), default=None)
        label = dedupe_headers([*reserved, *fields, match["label"]])[-1]
        fields[label] = Cell(match["value"], confidence)
    return fields


# --------------------------------------------------------------------------- #
# Reading PDFs
# --------------------------------------------------------------------------- #
@dataclass
class _Page:
    number: int
    words: list[Word]
    ruled_tables: list[list[Row]]  # ruled tables found in the text layer, one list each
    scanned: bool
    straight: list[Word] | None = None  # words without rotated text such as watermarks

    @property
    def straight_words(self) -> list[Word]:
        return self.words if self.straight is None else self.straight


class _Reader:
    """Yields every page of a PDF as words, running OCR where there is no text.

    While a file is read, ``page_count`` and ``signatures`` describe it.
    """

    def __init__(self, options: PdfOptions, result: PdfResult) -> None:
        self.options, self.result = options, result
        self._engine: OcrEngine | None = None
        self.page_count = 0
        self.signatures = ""

    def _ocr(self) -> OcrEngine | None:
        if self._engine is None and ocr_available():
            self._engine = OcrEngine(self.options.ocr_language)
        return self._engine

    def pages(self, path: Path, on_page: Callable[[int, int], None]) -> Iterator[_Page]:
        with pdfplumber.open(path) as pdf:
            total = self.page_count = len(pdf.pages)
            self.signatures = read_signatures(pdf.doc)
            rendered: pdfium.PdfDocument | None = None
            try:
                for i, page in enumerate(pdf.pages):
                    on_page(i, total)
                    if self._skip(i + 1):
                        continue
                    if page.chars:
                        yield self._text_page(page, i + 1)
                        continue
                    if not any(page.objects.values()):
                        continue  # a blank page: nothing to read, even with OCR
                    engine = self._ocr()
                    if engine is None:
                        self.result.pages_needing_ocr += 1
                        continue
                    rendered = rendered or pdfium.PdfDocument(str(path))
                    image = rendered[i].render(scale=RENDER_SCALE).to_pil().convert("RGB")
                    self.result.ocr_pages += 1
                    yield _Page(i + 1, engine.read(np.asarray(image), RENDER_SCALE), [], True)
            finally:
                if rendered is not None:
                    rendered.close()

    def _skip(self, number: int) -> bool:
        """A template only needs the pages its boxes are on; skip the rest, OCR included."""
        template = self.options.template
        if set(self.options.modes) != {PdfMode.TEMPLATE} or template is None:
            return False
        return all(f.page != number for f in template.fields)

    def _text_page(self, page: pdfplumber.page.Page, number: int) -> _Page:
        straight = straight_words(page) if self.options.uses(PdfMode.TEMPLATE) else None
        ruled: list[list[Row]] = []
        if self.options.uses(PdfMode.TABLES):
            for table in page.extract_tables():
                if len(table) >= 2 and len(table[0]) >= 2:
                    ruled.append([[Cell((c or "").strip()) for c in row] for row in table])
        return _Page(number, _words(page), ruled, False, straight)


# --------------------------------------------------------------------------- #
# Modes: the pages of one file -> columns for its own row, plus detail tables
# --------------------------------------------------------------------------- #
Record = dict[str, Cell]


@dataclass
class _Found:
    summary: Record  # extra columns on the file's row of the PDFs sheet
    # Detail tables as (header, rows); tables with the same header share a sheet.
    tables: list[tuple[tuple[str, ...], list[Record]]] = field(default_factory=list)
    lines: list[Record] = field(default_factory=list)  # for the Text sheet


@dataclass
class _Table:
    """One table as printed, possibly over several pages, before it becomes records."""

    head: list[list[str]]  # the header row(s) as printed
    rows: list[tuple[int, Row]] = field(default_factory=list)  # (page number, cells)
    page_tops: set[int] = field(default_factory=set)  # rows that open a continued page
    head_known: bool = False  # True once a repeated header has shown how many rows it has


# shortcut: up to 3 header rows are recognised; raise it if real tables use more.
MAX_HEADER_ROWS = 3


def _tables(pages: list[_Page]) -> _Found:
    tables: list[_Table] = []
    for page in pages:
        for n, rows in enumerate(page.ruled_tables or [words_to_table(page.words)]):
            if not rows:
                continue
            texts = [[c.text for c in row] for row in rows]
            table = tables[-1] if tables else None
            if table is not None and n == 0 and texts[0] == table.head[0]:
                # A table goes on over a page only where its header repeats, as Word does it.
                rows = rows[_repeated_header_rows(table, texts) :]
                if rows:
                    table.page_tops.add(len(table.rows))
            else:
                table = _Table([texts[0]])
                tables.append(table)
                rows = rows[1:]
            table.rows += [
                (page.number, row)
                for row in rows
                if [c.text for c in row] != table.head[0]  # header repeated inside a table
            ]
    finished = [_finish(table) for table in tables]
    finished = [(header, rows) for header, rows in finished if rows]
    return _Found({"Tables": Cell(str(len(finished)))}, finished)


def _repeated_header_rows(table: _Table, texts: list[list[str]]) -> int:
    """How many rows at the top of a continued page repeat the table's header.

    The first repeat shows how deep the header is: a row that repeats the
    table's first data row as well was a header row all along.
    """
    if not table.head_known:
        table.head_known = True
        while (
            len(table.head) < min(MAX_HEADER_ROWS, len(texts))
            and table.rows
            and [c.text for c in table.rows[0][1]] == texts[len(table.head)]
        ):
            table.head.append([c.text for c in table.rows.pop(0)[1]])
    depth = len(table.head)
    return depth if texts[:depth] == table.head else 1


def _finish(table: _Table) -> tuple[tuple[str, ...], list[Record]]:
    """Name the columns and join rows that a page break cut in two."""
    # Columns filled in every row but the page tops. A page-top row missing one of
    # them is the rest of a row the page broke: Word moves only the long cells over.
    others = [row for i, (_, row) in enumerate(table.rows) if i not in table.page_tops]
    width = len(table.head[0])
    required = [c for c in range(width) if others and all(r[c].text for r in others)]
    rows: list[tuple[int, Row]] = []
    for i, (page, row) in enumerate(table.rows):
        if i in table.page_tops and rows and any(not row[c].text for c in required):
            start, before = rows[-1]
            rows[-1] = (start, [_join(a, b) for a, b in zip(before, row, strict=False)])
        else:
            rows.append((page, row))
    names = [" ".join(t for t in column if t) for column in zip(*table.head, strict=False)]
    header = dedupe_headers([*RESERVED, *dedupe_headers(names)])[len(RESERVED) :]
    records = [
        {PAGE_COLUMN: Cell(str(page)), **dict(zip(header, row, strict=False))} for page, row in rows
    ]
    return tuple(header), records


def _join(top: Cell, rest: Cell) -> Cell:
    text = "\n".join(t for t in (top.text, rest.text) if t)
    return Cell(text, _min(top, rest.confidence))


def _fields(pages: list[_Page]) -> _Found:
    lines: list[Row] = []
    for page in pages:
        lines += [[c.cell for c in _cells(line)] for line in group_lines(page.words)]
    return _Found(parse_fields(lines, RESERVED))


def _text(pages: list[_Page]) -> _Found:
    records: list[Record] = []
    for page in pages:
        for n, line in enumerate(group_lines(page.words), start=1):
            confidence = min((w.confidence for w in line if w.confidence is not None), default=None)
            text = " ".join(c.cell.text for c in _cells(line))
            records.append(
                {
                    PAGE_COLUMN: Cell(str(page.number)),
                    "Line": Cell(str(n)),
                    "Text": Cell(text, confidence),
                }
            )
    return _Found({"Lines": Cell(str(len(records)))}, lines=records)


def _boxes(template: Template, pages: list[_Page]) -> _Found:
    values = {f.name: Cell("") for f in template.fields}  # a page the PDF lacks stays empty
    for page in pages:
        for f in template.fields:
            if f.page == page.number:
                values[f.name] = read_box(page.straight_words, f.box)
    return _Found(values)


def read_box(words: list[Word], box: Box) -> Cell:
    """The text whose words have their centre inside ``box``, one line per printed line.

    Going by the centre lets a box drawn a little too small or too large still
    read whole words, and never half of a neighbouring one.
    """
    x0, top, x1, bottom = box
    inside = [
        w
        for w in words
        if x0 <= (w.x0 + w.x1) / 2 <= x1 and top <= (w.top + w.bottom) / 2 <= bottom
    ]
    lines = [" ".join(w.text for w in line) for line in group_lines(inside)]
    confidence = min((w.confidence for w in inside if w.confidence is not None), default=None)
    return Cell("\n".join(lines), confidence)


def straight_words(page: pdfplumber.page.Page) -> list[Word]:
    """Words of the text layer, leaving out turned text such as a diagonal watermark.

    pdfplumber's ``upright`` flag misses text at 45 degrees, so the character's
    text matrix is checked instead: straight text has nothing in its middle two values.
    """
    straight = page.filter(
        lambda o: o.get("object_type") != "char" or (o["matrix"][1] == 0 == o["matrix"][2])
    )
    return _words(straight)


def _words(page: Any) -> list[Word]:
    return [Word(w["x0"], w["x1"], w["top"], w["bottom"], w["text"]) for w in page.extract_words()]


class PdfPreview:
    """One PDF opened for the template picker: page images and the words on them.

    Words are read the same way as during extraction, OCR included, and kept per
    page, so a scanned page is read once however many boxes are drawn on it.
    """

    def __init__(self, path: Path, language: OcrLanguage = OcrLanguage.LATIN) -> None:
        self.path = Path(path)
        self._plumber = pdfplumber.open(self.path)
        self._pdfium = pdfium.PdfDocument(str(self.path))
        self._language = language
        self._words: dict[int, list[Word]] = {}
        self.page_count = len(self._plumber.pages)

    def page_size(self, number: int) -> tuple[float, float]:
        page = self._plumber.pages[number - 1]
        return float(page.width), float(page.height)

    def image(self, number: int, scale: float) -> Any:
        """The page as a PIL image, ``scale`` pixels per PDF point."""
        return self._pdfium[number - 1].render(scale=scale).to_pil().convert("RGB")

    def words(self, number: int) -> list[Word]:
        if number not in self._words:
            page = self._plumber.pages[number - 1]
            if page.chars:
                self._words[number] = straight_words(page)
            elif ocr_available() and any(page.objects.values()):
                image = self.image(number, RENDER_SCALE)
                engine = OcrEngine(self._language)
                self._words[number] = engine.read(np.asarray(image), RENDER_SCALE)
            else:
                self._words[number] = []
        return self._words[number]

    def is_scanned(self, number: int) -> bool:
        return not self._plumber.pages[number - 1].chars

    def close(self) -> None:
        self._plumber.close()
        self._pdfium.close()


_MODES = {
    PdfMode.TABLES: _tables,
    PdfMode.FIELDS: _fields,
    PdfMode.TEXT: _text,
}


# --------------------------------------------------------------------------- #
# Entry point
# --------------------------------------------------------------------------- #
def pdf_to_excel(
    folder: Path,
    output: Path,
    options: PdfOptions | None = None,
    progress: ProgressFn = noop_progress,
) -> PdfResult:
    options = options or PdfOptions()
    output = Path(output)
    files = find_files(folder, {".pdf"}, options.recursive)
    if not files:
        raise XlknifeError("No PDF files found in that folder.")
    check_output(output, files)
    if not options.modes:
        raise XlknifeError("Choose at least one thing to read.")
    readers: list[Callable[[list[_Page]], _Found]] = []
    for mode in PdfMode:  # a fixed order, so the columns always come out the same way
        if not options.uses(mode):
            continue
        if mode is PdfMode.TEMPLATE:
            if options.template is None:
                raise XlknifeError("Pick the fields to extract first, or load a template.")
            options.template.check(RESERVED)
            readers.append(partial(_boxes, options.template))
        else:
            readers.append(_MODES[mode])

    result = PdfResult(output)
    reader = _Reader(options, result)
    pdf_rows: list[Record] = []
    details: dict[tuple[str, ...], list[Record]] = {}
    text_rows: list[Record] = []
    for i, path in enumerate(files):
        key = {
            ID_COLUMN: Cell(f"PDF-{i + 1:04d}"),
            SOURCE_COLUMN: Cell(str(path.relative_to(folder)) if options.recursive else path.name),
        }

        def on_page(page: int, total: int, i: int = i, name: str = path.name) -> None:
            progress(
                int(95 * (i + page / max(total, 1)) / len(files)),
                f"{name}: page {page + 1} of {total}",
            )

        try:
            pages = list(reader.pages(path, on_page))  # read once, for every mode
            found = [read(pages) for read in readers]
        except XlknifeError:
            raise
        except Exception as exc:  # one unreadable PDF should not sink the batch
            why = _describe(exc)
            result.skipped.append((path, why))
            pdf_rows.append({**key, NOTE_COLUMN: Cell(f"Not read: {why}")})
            continue
        result.files_read += 1
        result.pages_read += reader.page_count
        pdf_rows.append(
            {
                **key,
                PAGES_COLUMN: Cell(str(reader.page_count)),
                SIGNATURES_COLUMN: Cell(reader.signatures),
            }
        )
        for part in found:
            for name, cell in part.summary.items():
                pdf_rows[-1][_free_name(name, pdf_rows[-1])] = cell
            for header, rows in part.tables:
                details.setdefault(header, []).extend({**key, **row} for row in rows)
            text_rows += [{**key, **row} for row in part.lines]
        if options.uses(PdfMode.TABLES):
            tables = found[0].tables  # Tables comes first in PdfMode
            sheet_numbers = {header: n for n, header in enumerate(details, start=1)}
            pdf_rows[-1][TABLE_PAGES_COLUMN] = Cell(
                "; ".join(
                    f"Table {sheet_numbers[header]} (p. {_page_range(rows)})"
                    for header, rows in tables
                )
            )

    sheets: dict[str, tuple[list[str], list[Record]]] = {MAIN_SHEET: (_columns(pdf_rows), pdf_rows)}
    for n, (header, rows) in enumerate(details.items(), start=1):
        sheets[f"Table {n}"] = ([ID_COLUMN, SOURCE_COLUMN, PAGE_COLUMN, *header], rows)
    if options.uses(PdfMode.TEXT):
        sheets["Text"] = ([ID_COLUMN, SOURCE_COLUMN, PAGE_COLUMN, "Line", "Text"], text_rows)
    for title, (_, rows) in sheets.items():
        if len(rows) + 1 > EXCEL_MAX_ROWS:
            raise XlknifeError(f"{len(rows):,} rows on sheet {title} is more than Excel's limit.")

    progress(96, "Writing workbook")
    _write(output, sheets, options, result)
    result.rows_written = sum(len(rows) for _, rows in sheets.values())
    result.sheets_written = len(sheets)
    progress(100, "Done")
    return result


def _free_name(name: str, row: Record) -> str:
    """``name``, or ``name (2)``... when two modes bring a column of the same name."""
    free, n = name, 2
    while free in row:
        free, n = f"{name} ({n})", n + 1
    return free


def _page_range(rows: list[Record]) -> str:
    pages = [int(row[PAGE_COLUMN].text) for row in rows]
    first, last = min(pages), max(pages)
    return str(first) if first == last else f"{first}-{last}"


def _columns(rows: list[Record]) -> list[str]:
    """Every column in first-seen order, with the Note column last."""
    columns: list[str] = []
    for row in rows:
        columns += [c for c in row if c not in columns]
    return [c for c in columns if c != NOTE_COLUMN] + [NOTE_COLUMN] * (NOTE_COLUMN in columns)


def _describe(exc: Exception) -> str:
    name = type(exc).__name__
    if "password" in f"{name} {exc!r}".lower():  # pdfplumber wraps pdfminer's error
        return "password-protected"
    return str(exc) or name


def _write(
    output: Path,
    sheets: dict[str, tuple[list[str], list[Record]]],
    options: PdfOptions,
    result: PdfResult,
) -> None:
    wb = Workbook()
    assert wb.active is not None
    wb.remove(wb.active)
    for title, (columns, records) in sheets.items():
        ws = wb.create_sheet(title)
        has_ocr = any(cell.confidence is not None for r in records for cell in r.values())
        headers = columns + ([CONFIDENCE_COLUMN] if has_ocr else [])
        write_header(ws, headers)
        for r, record in enumerate(records, start=2):
            for c, name in enumerate(columns, start=1):
                cell = record.get(name, Cell(""))
                target = write_cell(ws, r, c, cell.text or None, TEXT_FORMAT)
                if cell.confidence is not None and cell.confidence < options.review_below:
                    target.fill = FILL_REVIEW
                    result.cells_to_review += 1
            scores = [cell.confidence for cell in record.values() if cell.confidence is not None]
            if scores:
                write_cell(ws, r, len(headers), round(min(scores), 3))
        autofit_columns(
            ws, [headers] + [[r.get(c, Cell("")).text for c in columns] for r in records[:300]]
        )
        ws.auto_filter.ref = ws.dimensions
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
