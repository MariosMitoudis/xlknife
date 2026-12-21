# Changelog

All notable changes to this project are documented here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and the project
uses [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Added

- **Unpivot** tool: turns a wide sheet into long rows (`SKU, Name, Month, Value`) from one
  `.xlsx`, `.xlsm` or `.csv`. A side-by-side window shows the sheet and the result: click a
  row number (or a column letter, for a transposed sheet) to set the header line, click
  each header to make it unpivoted, an ID or left out, and name the output columns on the
  live preview. Both panes zoom. Values are written exactly as read; empty cells give rows
  with an empty value unless *Skip empty cells* is ticked; duplicate headers are kept as
  they are. Saves to `.xlsx` (refused up front past Excel's 1,048,575 rows) or `.csv`
  (UTF-8 with BOM). Optional Clean, as in Merge. The summary shows that cells read =
  rows written + empty cells skipped.

## [0.2.0] - 2026-12-20

### Added

- PDF to Excel reads several things in one run: the mode list is now four checkboxes
  (Tables, Labels and values, All text, Template boxes). Ticking Template boxes opens
  the box-drawing window, which can also load a saved template. When two modes bring a
  column of the same name, the second becomes `Name (2)`.
- Zoom in the template window: **-**, **+** and **Fit width** buttons, Ctrl + mouse wheel,
  Ctrl+plus and Ctrl+minus. The page is rendered twice as fine, so it stays sharp.
- `scripts/build_exe.ps1` builds a one-file Windows `xlknife.exe` with OCR included.
- **PDF to Excel** tool: reads a folder of PDFs into one workbook. The `PDFs` sheet has
  one row per file with a generated `PDF ID` key, its page count and its digital
  signatures (signer, time, reason, location; not verified). Any mix of modes adds the
  rest, from one read of each PDF (OCR included): Tables (each kind of table on its own sheet, the same table from many files on
  one sheet), Fields (`Label: value` pairs as columns) or Text (every line). Detail rows
  carry the `PDF ID` and page, so sheets join back to their file. Digital and scanned
  PDFs both work; ruled and borderless tables are rebuilt from word positions. A table
  continues over a page where its header repeats (one or more header rows), rows a page
  break cut in two are joined back, and the `PDFs` sheet lists each table's pages
  (`Table 1 (p. 10-11)`). Tested against real PDFs exported by Word.
- **Template** mode for PDF to Excel: draw boxes on the first PDF of a folder, name each
  one, and read the same boxes from every PDF, one column per box. Templates are saved as
  JSON and can be loaded again. Diagonal watermarks are left out of what a box reads.
- OCR for scanned pages as an optional extra (`pip install xlknife[ocr]`), using RapidOCR.
  Rows from scans carry an `OCR Confidence` column, and low-confidence cells are
  highlighted. A Greek recognition model is bundled so it works offline.
- A **Cancel** button for every tool. Long jobs stop at their next progress update.
- Design document with the research behind the PDF tool: `docs/design/pdf-to-excel.md`.

### Fixed

- Text starting with `=` was written to Excel as a formula. It is now kept as text in every
  tool.
- Cells containing control characters made every tool fail. Those characters, which Excel
  cannot store, are now removed.
- A CSV row with more fields than the header lost its first value. Extra fields now get
  their own `Column N` columns.
- The output file could be saved over one of the input files. All tools now refuse.
- Compare silently merged rows whose key was empty, or that differed only in case while
  "Ignore case" was on. These are now reported as repeated keys.
- Merge skipped any file that already had a `Source File` column. That column is now kept.
- Merge's type detection no longer converts values that would display differently in Excel
  (`-0`, `true`, `2024-01-05T10:00`, long decimals). Integers are written with a `0` number
  format, so long numbers such as phone numbers no longer show as `3.07E+11`.
- Corrupt or password-protected workbooks now show a clear message instead of an
  unexpected error.
- CSVs with very long cells (over 128 KB) can now be read.

### Changed

- Split CSV streams rows directly instead of going through pandas.
- Adding a tool now takes three steps, documented in `CONTRIBUTING.md`.

## [0.1.0] - 2026-12-19

### Added

- **Compare** tool: diff two sheets by key column or row position; highlights changed cells
  (old value as comment), added and removed rows, adds a `Change Info` column and a
  `Summary` sheet. Options to ignore case and whitespace and to output only changed rows.
- **Merge** tool: append all `.xlsx`, `.xlsm` and `.csv` files in a folder, aligning columns
  by header; optional subfolders, all sheets, source-file column, text cleaning with
  lossless type detection, and deduplication.
- **Split CSV** tool: stream large CSVs into Excel-sized parts as separate files or as
  worksheets in one workbook, with automatic encoding and delimiter detection.
- **Match** tool: RapidFuzz matching with five scorers, accept/review thresholds, ambiguity
  detection, runner-up reporting and columns copied back from the matched row.
- PyQt6 desktop UI with drag-and-drop file pickers, background processing, progress
  reporting and keyboard shortcuts (`Ctrl+1`..`Ctrl+4`).

[Unreleased]: https://github.com/MariosMitoudis/xlknife/compare/v0.2.0...HEAD
[0.2.0]: https://github.com/MariosMitoudis/xlknife/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/MariosMitoudis/xlknife/releases/tag/v0.1.0
