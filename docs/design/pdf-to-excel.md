# Design: PDF to Excel

Status: **accepted**, implemented in `core/pdf.py` · Date: 2026-12-19

## Goal

Point xlknife at a folder of PDFs and get one Excel workbook. The PDFs can contain plain
text, tables, or scanned images of either. Each run handles **one kind of document** (for
example, a folder of invoices or a folder of stock reports), so every file in the folder is
read the same way and lands in the same columns.

It must follow the project's existing rules:

- Fully offline, with no network calls at run time.
- Values are never altered: `0021` stays `0021`.
- Only permissively licensed dependencies, compatible with the project's MIT license.

## Options considered

| Library | Does | License | Verdict |
|---|---|---|---|
| **pdfplumber** (+ pdfminer.six) | text, words with positions, ruled tables | MIT | **Use**: the best table quality on digital PDFs in every comparison, and gives word positions |
| **pypdfium2** | render pages to images (Chrome's PDF engine) | Apache-2.0 / BSD-3 | **Use**: needed to feed scanned pages to OCR |
| **RapidOCR** (+ onnxruntime) | OCR with PaddleOCR models on CPU, pip-only | Apache-2.0 (onnxruntime MIT) | **Use (optional extra)**: no external install, models included |
| PyMuPDF | fast text, tables, rendering | **AGPL-3.0** | Reject: AGPL would bind the whole app |
| Camelot | ruled tables to DataFrames | MIT | Reject: needs Ghostscript installed, no OCR |
| Tesseract (pytesseract) | OCR | Apache-2.0 | Reject: users must install a separate program |
| EasyOCR | OCR | Apache-2.0 | Reject: pulls in PyTorch, and weaker than PaddleOCR-family models in benchmarks |
| Docling | whole-document AI conversion | MIT | Reject for now: PyTorch install of several GB; reconsider for complex layouts |
| img2table | tables in images | MIT | Not needed: the layout step below covers it |

## Prototype results

Measured on generated sample PDFs (a 60-row, two-page table with leading-zero codes,
invoices, Greek text), each also rasterised at 200 dpi to imitate a scan. Windows laptop CPU.
The scripts are reproducible and should become test fixtures.

| Input | Method | Result | Time |
|---|---|---|---|
| Detect text vs scanned page | pdfplumber: does the page have characters? | 8/8 files correct | instant |
| Text invoice | pdfplumber text + `Label: value` regex | exact, `0021` kept | < 0.1 s |
| Ruled table | pdfplumber `extract_tables` | **60/60** rows exact | 0.04 s/page |
| Borderless table | pdfplumber text strategy | **0/60**: splits `Widget model B1` across columns | |
| Borderless table | **word-position grid** (below) | **60/60** | 0.03 s/page |
| Scanned invoice | RapidOCR | exact | 1.4 s/page |
| Scanned table | RapidOCR at 2× render + word grid | 56/60 (`I` read as `1`, `0009` read as `6000`) | 2.1 s/page |
| Scanned table | RapidOCR at **3×** render + word grid | **60/60** | 2.6 s/page |
| Greek, text layer | pdfplumber | exact, with accents | instant |
| Greek, scanned | RapidOCR default model | garbled (`Κωδικός` came out as `Kωōó`) | |
| Greek, scanned | RapidOCR **Greek model** | exact, min confidence 0.95 | |

### What this shows

1. **One layout algorithm covers both sources.** Words with positions come from pdfplumber
   for digital pages, or as OCR boxes for scanned pages. The same "words to rows and
   columns" step then builds the table. It anchors columns on the header row and merges
   words closer than a small gap into one cell. This is what makes the tool agnostic.
2. **Ruled tables are better read from their lines.** When pdfplumber finds a ruled table,
   use it; otherwise fall back to the word grid.
3. **OCR is good but not certain.** Even at 99.9% mean confidence, the 2× render misread
   two cells. OCR output must carry its confidence, and low-confidence cells must be
   highlighted for review, as the Match tool does. That is the only honest way to keep the
   "data is never altered" promise for scans.
4. **Render scale matters more than the model.** Going from 2× to 3× fixed every error, for
   about 25% more time.

## Proposed design

### Modes: the user ticks any mix of them

| Mode | Output | Typical folder |
|---|---|---|
| **Tables** | Each distinct table header gets its own sheet (`Table 1`, `Table 2`...); the same table from many PDFs shares one sheet | reports, statements, price lists |
| **Fields** | Each `Label: value` pair becomes a column on the PDF's row | invoices, forms, certificates |
| **Text** | Every line on a `Text` sheet, with the raw text | anything else, a safe fallback |
| **Template** | Each box drawn on the first PDF becomes a column on the PDF's row (`pdf-template.md`) | one layout, such as one supplier's invoices |

Each PDF is read once, OCR included, and every ticked mode works from the same pages.
Columns come in the order of this table; a name two modes share gets `(2)` on the second.

Whatever the mode, the `PDFs` sheet has **exactly one row per PDF**: a generated `PDF ID`
(`PDF-0001`...), `Source File`, `Pages` and `Signatures`, then the mode's columns (table or
line count, or the fields). A PDF that cannot be read still gets its row, with a `Note`.
Every detail row starts with `PDF ID`, `Source File` and `Page`, so a lookup on `PDF ID`
joins any sheet back to its file. File names are not the key because the same name can
appear in two subfolders. Scanned pages also get `OCR Confidence`, and cells below a
threshold are filled orange.

Signatures are read from the PDF's signature fields: the signer's name from the
certificate inside the signature (falling back to the `/Name` entry), the signing time,
reason and location. They are **not verified**: that needs trusted root certificates and
a library such as pyHanko, and is left for a later version.

### Pipeline

```
for each PDF in folder:
    for each page:
        has text layer?  yes -> words from pdfplumber
                         no  -> render with pypdfium2 at 3x -> RapidOCR -> words
        mode = Tables -> ruled table found? use it : word grid
        mode = Fields -> join lines, parse "Label: value"
        mode = Text   -> lines
merge all rows (columns aligned by header) -> styled workbook (existing excel.write_cell)
```

### Where it fits in xlknife

- `core/pdf.py`: pure logic, following the existing tool contract (`PdfOptions`, a
  `pdf_to_excel(folder, output, options, progress)` entry point, and a result with
  `summary_lines()` and `outputs`). It reuses `io.check_output`, `excel.write_cell` and
  Merge's header alignment.
- `core/ocr.py`: a thin wrapper around RapidOCR, so the engine can be swapped later.
- `ui/pages/pdf_page.py`, added to `PAGES`.

### Packaging

| Piece | Size | Install |
|---|---|---|
| pdfplumber + pdfminer.six + pypdfium2 | ~18 MB | core dependency |
| RapidOCR + onnxruntime + opencv-headless | ~215 MB | optional: `pip install xlknife[ocr]` |
| Greek recognition model | 7.8 MB | not in the RapidOCR wheel (it downloads on first use); ship it with xlknife to stay offline |

Without the OCR extra, scanned pages are reported as "needs OCR", not silently skipped.

## Edge cases to handle

- A header row repeated on every page: drop repeats that match the first header (as printed,
  before empty or repeated names are renamed). See the table rules below.
- Password-protected or corrupt PDFs: skip, and list them in the summary (like Merge).
- Rotated scans: RapidOCR's orientation classifier handles them; needs a test.
- Multi-column text and page headers or footers: the Text mode keeps reading order; Fields
  mode ignores lines without a `Label:`.
- Large scanned batches: about 2.6 s per page, so 100 pages take about 4–5 minutes. Needs
  progress per page and a Cancel button (both added).
- Mixed Greek and English in one scan: not yet tested with the Greek model.

## Open questions

1. ~~Mode per run, or saved templates per layout?~~ First decided as one mode per run;
   now any mix of modes in one run, templates included.
2. Which languages besides English and Greek? Others RapidOCR supports can be added by
   bundling their model.
3. ~~OCR optional or always installed?~~ Optional extra, as proposed.

## Implementation notes

Two things the prototype did not show came up while building on real OCR output:

- RapidOCR often returns neighbouring words as **one box** ("Code Item"), which no gap
  setting can separate. A box that crosses a column boundary is split back into words,
  with positions estimated from each word's share of the characters. Lone boxes such as
  titles are never split.
- With few rows, merged header boxes can make the narrow line count look as common as the
  real one, so ties in the column count go to the wider count.

### Tables over several pages

Checked against real PDFs exported by Word (`tests/fixtures/word`, rebuilt with
`scripts/make_word_fixtures.ps1`), which repeats header rows on every page:

- **A table goes on over a page only where its header repeats** at the top of the next
  page. A page that starts with any other table, even one with the same column count,
  starts a new table. PDFs that do not repeat headers therefore put the rest of a split
  table on a new sheet, with its first row as the header; Word documents are the common
  case, and joining two different tables silently would be worse.
- **Several header rows**: the first repeat shows how deep the header is. Rows that repeat
  the table's first rows too were header rows all along, and their text is joined into
  the column names (`Code (id)`). Up to three header rows are recognised. A table on a
  single page cannot show this, so its second header row stays a data row.
- **Rows broken by a page**: Word lets a tall row continue on the next page, moving only
  the cells that did not fit. The first row on a continued page is joined back to the
  row before it when it is missing a value in a column that every other row fills. A
  blank first column alone is not enough, so grouped reports that leave a repeated
  category blank are left alone.
- Text that wraps inside a cell comes back with line breaks where the PDF wrapped it.
  Joining with spaces would also remove real line breaks, so it is kept as printed.
- The `PDFs` sheet lists each table with its sheet and pages: `Table 1 (p. 10-11)`.

## Sources

- [PyMuPDF vs pdfplumber (2026): speed vs license](https://pdfmux.com/blog/pymupdf-vs-pdfplumber/)
- [A Comparative Study of PDF Parsing Tools (arXiv 2410.09871)](https://arxiv.org/html/2410.09871v1)
- [How to Extract Tables from PDF Using Python (Unstract)](https://unstract.com/blog/extract-tables-from-pdf-python/)
- [PyMuPDF licensing](https://pymupdf.readthedocs.io/en/latest/about.html)
- [pypdfium2 on PyPI](https://pypi.org/project/pypdfium2/)
- [Which Open OCR Engine Should I Use?](https://withinnoise.dev/blog/posts/ocr-benchmark/)
- [Best Open Source OCR Tools 2026](https://imagetotable.ai/blog/best-open-source-ocr-tools-2026)
- [RapidOCR on PyPI](https://pypi.org/project/rapidocr/)
- [Docling installation](https://docling-project.github.io/docling/getting_started/installation/)
- [img2table](https://github.com/xavctn/img2table)
