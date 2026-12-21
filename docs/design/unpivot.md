# Unpivot: wide sheets to long rows

Status: built on branch `feat/unpivot`.

## Goal

Turn a wide sheet (one row per item, one column per month, region or metric) into long
rows that charts, pivot tables, databases and BI tools can use, in one offline step and
without Power Query.

| SKU | Name | Jan | Feb |        | SKU | Name | Month     | Value |
|-----|------|-----|-----|   ->   |-----|------|-----------|-------|
| 021 | Pen  | 5   | 7   |        | 021 | Pen  | Jan       | 5     |
|     |      |     |     |        | 021 | Pen  | Feb       | 7     |

## The rule

The dataset does not change unless the user ticks an option that says it will. Every value
is written exactly as it was read: `021`, `1.50`, `1E5`, `NA` and text starting with `=` all
stay text. An empty cell stays empty; a cell holding only spaces is not empty and is kept
as it is.

What "as it was read" means for Excel files:

- A cell Excel stored as a number comes out as that number. If Excel already turned
  `1.50` into `1.5`, or rounded a 17-digit ID, we read what the file holds; we cannot
  recover what Excel lost.
- A formula gives the value Excel last saved for it. A file written by a script and never
  opened in Excel has no saved value, so the cell comes out empty.

## Options

| Option | Default | What it does |
|---|---|---|
| File and sheet | - | One `.xlsx`, `.xlsm`, `.csv`, `.tsv` or `.txt`; sheet picker for Excel |
| Where the headers are | guessed, user confirms | Click a row or column on the source; see "The screen" |
| Column roles | all unpivoted | Click a header cell on the source: unpivoted -> ID -> left out |
| Output column names | none | Typed into the result preview's header |
| Blank cells | keep | An empty cell gives a row with an empty Value; a "skip empty cells" option is offered |
| Clean | off | One checkbox: trim spaces and convert lossless types, as Merge does |
| Output | `.xlsx` | Or `.csv` |

**Every option gets a short written explanation** in the UI (a hint under the control) and
in the README, saying exactly what it changes in the data. Clean in particular must say:
which characters it removes, that it collapses inner spaces, and that a column becomes a
number or date only if every value converts without changing how it reads.

## Behaviour

- **Row order:** each item's values stay together, in column order (item 1: Jan, Feb, Mar;
  then item 2), as Power Query does.
- **Too many rows for Excel:** the limit is 1,048,575 data rows (the header takes one).
  Counted exactly before writing; if an `.xlsx` would overflow, the tool stops with an
  error that says how many rows it would need and suggests `.csv`. Nothing is split.
- **Summary:** cells read = rows written + empty cells skipped (0 unless "skip empty" is ticked), so the user can see
  nothing was lost.
- **Output name:** `<source>_unpivoted_<yyyy-mm-dd_hhmm>.xlsx`, sheet `Unpivoted`.
  `.xlsm` input gives `.xlsx` output (macros are not copied).

## The screen

One screen, two panes side by side, so every choice is made while looking at its effect.

```
+-- Source (scroll / zoom) -----------------+-- Result (scroll / zoom) -----------+
|    A        B      C     D     E          | [SKU ] [Name] [e.g. Month] [e.g. Amount]
| 1  Sales Report 2026                      |  021    Pen    Jan          5        |
| 2  Printed 20/12/2026                     |  021    Pen    Feb          7        |
| 3                                         |  021    Pen    Mar          2        |
| 4 [SKU]   [Name]  Jan   Feb   Mar   <- hdr|  034    Ink    Jan          1        |
| 5  021     Pen    5     7     2           |  034    Ink    Feb                   |
+-------------------------------------------+-------------------------------------+
```

**Left: the source, read as text.**

- **Where the headers are.** Click a row number: "the headers are in this row". Click a
  column letter: "the headers are in this column" (a transposed sheet, `Jan, Feb, Mar`
  down column A). The chosen line is highlighted; rows above it (titles, dates, blanks)
  are ignored. A transposed sheet is turned the right way round in memory; no value
  changes. xlknife pre-selects a guess (the first row as wide as the widest row below it,
  since titles above a table are narrower), so most files need no click.
- **What each column does.** Click a header cell to cycle it through three states:
  **unpivoted** (the default, plain) -> **ID** (kept on every row, tinted) -> **left out**
  (not in the output, greyed and struck through) -> back to unpivoted. A tooltip names
  the state. Leaving a column out removes it from the result only; the source file is
  never touched, and the summary lists the columns left out.

**Right: the result, updated on every click.** Its header row and first 5 rows, made by
the same core function Run uses, so the preview is exactly what will be written.

- Each header cell is editable. ID columns start with their name from the file. The two
  new columns start **empty** with grey hint text ("e.g. Month", "e.g. Amount").
- Run stays off until at least one ID column and one unpivoted column are marked, every name is filled in and no
  two names are the same; a line under the preview says which of these is missing.

This also settles duplicate headers: an unpivoted header is written into the data exactly
as it is in the file, so two columns called `Jan` both give rows saying `Jan`, and nothing
is renamed. Two ID columns with the same name appear as two equal header cells on the
right, and the user renames one.

**Zoom and scrolling.** Both panes scroll and zoom like the PDF template picker:
Ctrl+wheel (anchored under the mouse), Ctrl+plus / Ctrl+minus, and a *Fit* button.
Zooming changes the text size, so zooming out shows more rows and columns at once and
zooming in shows fewer, larger ones. Nothing is added to or removed from the data;
only what fits on screen changes.

The source is loaded lazily: the first 200 rows (every column) are read when the file is
picked, and more rows are read as the user scrolls or zooms out towards the end. Reading
stops at the bottom of the sheet. A 500,000-row file opens as fast as a 50-row one, and
the header guess only needs the first rows. The result pane shows the output of the rows
loaded so far (at least 5), so it grows with the source.

Below the panes: the options (skip empty cells, clean, output format) and the output file.

## Code plan

### Three findings that shape it

1. **pandas `melt` is not used.** It refuses duplicate column names (two `Jan`s) and
   gives month-first order. The core works on plain lists of strings, by **column
   position**, never by name, so duplicates need no special case and the order is
   item-first by construction. pandas is only used for the optional Clean step, on the
   output, where the user has made every name unique.
2. **A tool page is at most 820 px wide** (`CONTENT_MAX_WIDTH` in `pages/base.py`), too
   narrow for two panes. The panes go in their own resizable window, opened from the page,
   the same way the PDF template picker works (open question A).
3. **The file is never held open.** Each chunk of 200 rows is read by opening the file,
   skipping to the chunk and closing it, so Excel can save the file while xlknife shows
   it. Skipping re-reads the rows before the chunk, which gets slower deep into a huge
   file; nobody scrolls 500,000 rows by hand, and Run reads the whole file once anyway.

### `core/unpivot.py` (no Qt)

```python
@dataclass(frozen=True)
class Layout:                       # what the user clicked on the source
    header: int                     # 0-based row (or column, when transposed) of the headers
    transposed: bool = False
    ids: tuple[int, ...] = ()       # column positions kept on every row
    left_out: tuple[int, ...] = ()  # column positions not in the output; the rest unpivot

@dataclass(frozen=True)
class UnpivotOptions:
    sheet: str | int = 0
    layout: Layout = Layout(header=0)
    names: tuple[str, ...] = ()     # output header: one per ID column, then attribute, value
    skip_empty: bool = False
    clean: bool = False

def read_grid(path, sheet, start, count) -> list[list[str]]     # one chunk, as text
def guess_header(rows) -> int                                   # first row as wide as the widest below
def unpivot_rows(rows, layout) -> Iterator[list[str]]           # the whole transform
def unpivot(path, output, options, progress) -> UnpivotResult   # the tool entry point
```

- `read_grid` reads raw rows with the same text rules as every other tool
  (`cell_to_text`, CSV sniffing), keeping blank rows, so row numbers match the sheet.
  It needs a small new reader in `io.py`: today's readers skip blank rows.
- `unpivot_rows` is the only place the transform lives. The preview calls it on the
  loaded chunk and Run calls it on the whole sheet, so they cannot disagree.
  Transposing happens first, then the header line is taken, then each data row gives
  one output row per unpivoted column: `[*ids, header, value]`.
- `unpivot` checks the options (one ID, one unpivoted column, names filled and unique,
  positions inside the sheet), counts output rows, refuses an `.xlsx` over 1,048,575
  rows, applies Clean if ticked, and writes. Output format comes from the file suffix.
- `UnpivotResult.summary_lines()`: rows written, cells read, empty cells skipped,
  columns left out, and the Clean report when Clean is on.
- Writing: `.xlsx` through a write-only workbook (fast for a million rows) using
  `write_only_row`, so `=...` text stays text; `.csv` as UTF-8 with a BOM so Excel shows
  accents, comma separated.

### `ui/unpivot_picker.py`, the two-pane window

- `SourceModel` (`QAbstractTableModel`): the loaded rows; `canFetchMore`/`fetchMore`
  read the next chunk; colours and strike-through come from the `Layout`.
- The source `QTableView`: clicking a row number or column letter sets the header line;
  clicking a header cell cycles unpivoted -> ID -> left out.
- The result: a `QTableWidget` whose first row holds the editable names (bold, grey
  hint text when empty) above the preview rows; a status line says what is missing.
- Zoom: Ctrl+wheel, Ctrl+plus/minus and *Fit*, by changing the table font size.
  The template picker zooms a picture, so its code is not shared; only the shortcuts
  and limits match.
- *OK* returns the `Layout` and names; *Cancel* changes nothing.

### `ui/pages/unpivot_page.py`

Cards: Source (file, sheet), Columns (*Choose columns...* button plus a one-line
summary, e.g. "Keeps SKU, Name; unpivots 12 columns into Month / Amount; leaves out
Total"), Options (skip empty cells, Clean, each with its written explanation), Output
(file; `.xlsx` or `.csv`). Changing the file or sheet clears the choices. Registered in
`pages/__init__.py`.

### Tests

- `tests/test_unpivot.py`: every value in the synopsis list survives (`021`, `1.50`,
  `1E5`, `NA`, 17 digits, `=SUM(A1)`, spaces only); empty cells kept and skipped;
  item-first order; duplicate headers; left-out columns; header on row 4; transposed;
  ragged CSV; the row limit (checked with a tiny limit, not a million rows); name
  checks; Clean on and off; `.xlsx` and `.csv` output read back cell by cell.
- `tests/test_ui.py`: the picker's clicks set the layout, the preview follows, names
  gate OK; the page runs end to end.

### Build order, with a stop after each step for you to check

1. `io.py` reader + `core/unpivot.py` + its tests.
2. The two-pane window + its tests; I'll send screenshots.
3. The page, README, CHANGELOG; then one PR.

## Decided

- A. The two panes have their own resizable window, opened from the page.
- B. CSV output is UTF-8 with a BOM, comma separated.
- C. Clean also trims the headers, so the values in the headers column get trimmed too.
- Fully empty rows, and columns with no header and no value, give no output rows; the
  summary counts them.
- Unpivot is last in the sidebar, so the other tools keep their Ctrl+N shortcuts.

## Later, not in v1

- Fill down blank ID cells (reports that merge "Region" over several rows).
- Two-row headers (Region over Month).
- The reverse: pivot long rows back to wide.
- UTF-16 CSVs (Excel's "Unicode Text" export).
