# xlknife

An offline, open-source toolkit for the spreadsheet chores that eat your afternoon.

![Compare](docs/screenshots/compare.png)

xlknife is a desktop app (Python + PyQt6) with five focused tools. It runs entirely on your
machine: no accounts, no uploads, no telemetry.

| Tool | What it does |
|---|---|
| **Compare** | Diff an old and a new version of a sheet. Changed cells are filled amber with the old value as a comment, added rows green, removed rows red, plus a `Change Info` column that spells out every edit. Rows can be paired by a key column (robust to sorting) or by position. |
| **Merge** | Append every `.xlsx` / `.xlsm` / `.csv` in a folder into one workbook, aligning columns by header name. Optional text cleaning, lossless type detection and deduplication. A Power Query append without opening Power Query. |
| **Split CSV** | Stream a CSV that is too big for Excel into Excel-sized parts, either as separate files or as worksheets in one file. Memory use stays flat for multi-GB inputs. |
| **Match** | Fuzzy-match records between two datasets with [RapidFuzz](https://github.com/rapidfuzz/RapidFuzz). Each row gets a score, a runner-up, and a status (`Exact` / `Matched` / `Review` / `No match`), with ambiguous matches flagged for a human. |
| **PDF to Excel** | Read a folder of PDFs of one kind into one workbook: one row per PDF with a generated `PDF ID`, its pages and digital signatures, plus any mix of its **tables** (each kind on its own sheet, linked by `PDF ID`), **fields** (`Label: value` pairs as columns, for invoices and forms), plain **text** and a **template** (draw boxes on the first PDF; one column per box), all from one read of each PDF. Works on digital and scanned PDFs; scanned text is read with OCR, every row gets its OCR confidence, and doubtful cells are highlighted for review. |
| **Unpivot** | Turn a wide sheet (one column per month, region or metric) into long rows (`SKU, Name, Month, Value`) for charts, pivot tables and databases, without Power Query. Pick the header row (or column, for a transposed sheet) and click each column to keep it as an ID, unpivot it or leave it out, while a live preview shows the result and you name its columns. Empty cells stay empty; duplicate headers are written as they are. Saves to .xlsx or .csv. |

## Your data is not changed

The design rule behind every tool: **values are read as text and written back as text**,
unless you explicitly opt in to type conversion.

- `021` stays `021`, `1.50` stays `1.50`, `1E5` stays `1E5`, `NA` stays `NA`.
- Merge's and Unpivot's *Clean* option guesses each column's type from its first value, then converts the
  column **only if every value converts losslessly**. One `021` in an otherwise numeric
  column keeps the whole column as text, and the log tells you which row caused it.
- Numbers longer than 15 digits (IDs, card numbers) are never turned into numbers, because
  Excel cannot store them exactly.
- Text read from scanned PDFs is never presented as certain: OCR confidence is written next
  to every row, and cells below 90% are highlighted.

## Install

Requires Python 3.10+.

```powershell
git clone https://github.com/MariosMitoudis/xlknife.git
cd xlknife
python -m venv .venv
.venv\Scripts\activate
pip install -e .
xlknife
```

`python -m xlknife` works too.

Reading **scanned** PDFs needs OCR, an optional extra of about 215 MB
([RapidOCR](https://github.com/RapidAI/RapidOCR) on ONNX Runtime, CPU only, still offline):

```powershell
pip install -e ".[ocr]"
```

Without it, PDFs with a text layer work as usual and scanned pages are listed as skipped.
Pick the model under **Scan language**: one PDF folder is read with one model.

| Scan language | Reads well | Loses |
|---|---|---|
| English and other Latin-script languages | English, Spanish, French, German, with accents (ñ, ç, é, ü, ß) | Greek letters |
| Greek and English | Greek with accents, English, digits | Latin accents (é, ñ, ü) |

### Windows exe

```powershell
pip install -e ".[ocr,build]"
powershell -ExecutionPolicy Bypass -File scripts\build_exe.ps1
```

This gives `dist\xlknife.exe` (about 180 MB, OCR included), which runs on a PC without
Python. Being one file, it unpacks itself on every start, so it takes a few seconds to open.

## Screenshots

| Merge | Match |
|---|---|
| ![Merge](docs/screenshots/merge.png) | ![Match](docs/screenshots/match.png) |

## How it is built

```
src/xlknife/
├── core/            # pure logic, no Qt imports, fully unit-tested
│   ├── io.py        # string-preserving readers, encoding/delimiter sniffing
│   ├── clean.py     # TRIM/CLEAN and lossless type inference
│   ├── diff.py      # compare_frames() + styled report
│   ├── merge.py     # folder append with column alignment
│   ├── split.py     # streaming CSV -> xlsx (openpyxl write-only mode)
│   ├── match.py     # RapidFuzz matching, scoring and review flags
│   ├── pdf.py       # PDF pages -> positioned words -> tables, fields or text
│   ├── signatures.py # who signed a PDF, when and why (read, not verified)
│   ├── template.py  # named boxes for the PDF Template mode, saved as JSON
│   ├── unpivot.py   # wide -> long rows, columns addressed by position
│   ├── ocr.py       # optional RapidOCR wrapper for scanned pages
│   └── excel.py     # safe cell writing ("=..." stays text) and shared styling
└── ui/              # PyQt6 shell
    ├── theme.py     # design tokens + one stylesheet
    ├── worker.py    # QThread runner so the UI never blocks
    ├── widgets.py   # PathPicker (drag & drop), Card, RunPanel
    ├── template_picker.py # draw and name boxes on a PDF page
    ├── unpivot_picker.py  # source and result side by side, for Unpivot
    └── pages/       # one page per tool on top of ToolPage; listed in pages/__init__.py
```

- **Separation of concerns.** Every tool is a plain function in `core` that takes paths and
  an options dataclass and returns a result object. The UI only collects options, runs the
  function on a worker thread and shows the result. The same functions can be used from a
  script or notebook.
- **Errors users can act on.** Expected problems raise `XlknifeError` with a plain-language
  message ("Key column 'ID' has duplicate values in the new sheet ('17', '42')"). Unexpected
  ones are caught at the thread boundary and shown with details instead of crashing.
- **Tested.** Unit tests cover the edge cases that matter (leading zeros, formula-like text,
  ragged CSVs, encodings, duplicate keys, ambiguous matches), and pytest-qt tests drive every
  page end to end. Coverage is about 95%, UI included.
- **Researched before built.** Library and OCR choices for PDF to Excel are compared and
  measured in [docs/design/pdf-to-excel.md](docs/design/pdf-to-excel.md); Unpivot's choices
  are in [docs/design/unpivot.md](docs/design/unpivot.md).
- **Easy to extend.** A new tool is a core module, its tests and one page class added to a
  list. See [Adding a tool](CONTRIBUTING.md#adding-a-tool).

## Development

```powershell
pip install -e ".[dev,ocr]"
pytest                    # tests
pytest --cov              # with coverage of core/
ruff check . ; ruff format --check .
mypy
python scripts/screenshots.py   # regenerate docs/screenshots
```

See [CONTRIBUTING.md](CONTRIBUTING.md) for the branch, commit and release workflow, and
[CHANGELOG.md](CHANGELOG.md) for what changed in each version.

## License

[MIT](LICENSE)
