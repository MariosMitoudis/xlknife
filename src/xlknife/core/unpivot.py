"""Unpivot: turn a wide sheet (one column per month) into long rows (Month, Value).

Columns are addressed by **position**, never by name, so two columns called ``Jan``
need no special case: each gives rows saying ``Jan``. Every value is written exactly
as read; an empty cell gives a row with an empty value unless ``skip_empty`` is set.
See ``docs/design/unpivot.md``.
"""

from __future__ import annotations

import csv
from collections.abc import Iterator, Sequence
from contextlib import closing
from dataclasses import dataclass, field
from itertools import islice
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.worksheet._write_only import WriteOnlyWorksheet

from xlknife.core.clean import CleanReport, ColumnType, clean_frame, infer_types
from xlknife.core.excel import FILL_HEADER, FONT_HEADER, write_only_row
from xlknife.core.io import (
    EXCEL_MAX_ROWS,
    ProgressFn,
    XlknifeError,
    check_output,
    iter_rows,
    noop_progress,
)

MAX_EXCEL_ROWS = EXCEL_MAX_ROWS - 1  # the header takes one row
SHEET_TITLE = "Unpivoted"
_PROGRESS_EVERY = 20_000

_FORMATS = {
    ColumnType.INTEGER: "0",  # General would show 12+ digit numbers as 1.2E+11
    ColumnType.DATE: "yyyy-mm-dd",
    ColumnType.DATETIME: "yyyy-mm-dd hh:mm:ss",
}


@dataclass(frozen=True)
class Layout:
    """What the user picked on the source grid.

    Positions count along the header line from 0: columns for a normal sheet, rows
    for a transposed one (headers running down a column).
    """

    header: int = 0  # row (or column, when transposed) holding the headers
    transposed: bool = False
    ids: tuple[int, ...] = ()  # kept on every output row
    left_out: tuple[int, ...] = ()  # not in the output; every other position is unpivoted


@dataclass(frozen=True)
class UnpivotOptions:
    sheet: str | int = 0
    layout: Layout = Layout()
    names: tuple[str, ...] = ()  # output header: one per ID, then attribute, then value
    skip_empty: bool = False
    clean: bool = False


@dataclass
class UnpivotResult:
    output: Path
    rows_written: int = 0
    cells_read: int = 0
    empty_skipped: int = 0
    left_out: list[str] = field(default_factory=list)
    empty_rows: int = 0
    empty_columns: int = 0
    clean_report: CleanReport | None = None

    @property
    def outputs(self) -> list[Path]:
        return [self.output]

    def summary_lines(self) -> list[str]:
        lines = [
            f"{self.rows_written:,} rows written to {self.output.name}",
            f"{self.cells_read:,} cells read = {self.rows_written:,} rows written"
            f" + {self.empty_skipped:,} empty cells skipped",
        ]
        if self.left_out:
            lines.append("Left out: " + ", ".join(self.left_out))
        if self.empty_rows or self.empty_columns:
            lines.append(
                f"Ignored {self.empty_rows:,} fully empty row(s) and "
                f"{self.empty_columns:,} fully empty column(s)"
            )
        if self.clean_report:
            lines.extend(self.clean_report.summary_lines())
        return lines


# --------------------------------------------------------------------------- #
# Reading
# --------------------------------------------------------------------------- #
def read_grid(
    path: Path, sheet: str | int = 0, start: int = 0, count: int | None = None
) -> list[list[str]]:
    """Rows ``start`` to ``start + count`` of a sheet as text, blank rows included.

    The file is closed before returning, so Excel can still save it.
    """
    stop = None if count is None else start + count
    with closing(iter_rows(path, sheet, keep_blank=True)) as rows:
        return [list(r) for r in islice(rows, start, stop)]


def guess_header(rows: Sequence[Sequence[str]]) -> int:
    """The first row as wide as the widest row below it; titles above a table are narrower."""
    widths = [_width(r) for r in rows]
    for i, width in enumerate(widths):
        if width and width >= max(widths[i + 1 :], default=0):
            return i
    return 0


def _width(row: Sequence[str]) -> int:
    return next((i + 1 for i in range(len(row) - 1, -1, -1) if row[i] != ""), 0)


# --------------------------------------------------------------------------- #
# The transform
# --------------------------------------------------------------------------- #
@dataclass
class _Table:
    header: list[str]
    data: list[list[str]]
    empty_rows: int
    empty_columns: set[int]  # positions with no header and no value


def _table(rows: Sequence[Sequence[str]], layout: Layout) -> _Table:
    width = max((len(r) for r in rows), default=0)
    grid = [list(r) + [""] * (width - len(r)) for r in rows]
    if layout.transposed:
        grid = [list(col) for col in zip(*grid, strict=True)] if grid else []
    if layout.header >= len(grid):
        raise XlknifeError(
            f"The sheet has no {'column' if layout.transposed else 'row'} "
            f"{layout.header + 1} to read the headers from."
        )
    header, below = grid[layout.header], grid[layout.header + 1 :]
    data = [r for r in below if any(r)]
    empty_columns = {
        i for i in range(len(header)) if header[i] == "" and not any(r[i] for r in data)
    }
    return _Table(header, data, len(below) - len(data), empty_columns)


def _unpivoted(table: _Table, layout: Layout) -> list[int]:
    skip = set(layout.ids) | set(layout.left_out) | table.empty_columns
    return [i for i in range(len(table.header)) if i not in skip]


def unpivot_rows(
    rows: Sequence[Sequence[str]], layout: Layout, skip_empty: bool = False
) -> Iterator[list[str]]:
    """The whole transform: one output row per data row and unpivoted column.

    Each output row is ``[*ID values, header, value]``, item by item, in column order.
    Fully empty rows (and columns with no header and no value) are ignored. Used by
    both the preview and :func:`unpivot`, so they always agree.
    """
    table = _table(rows, layout)
    columns = _unpivoted(table, layout)
    for row in table.data:
        ids = [row[i] for i in layout.ids]
        for i in columns:
            if skip_empty and row[i] == "":
                continue
            yield [*ids, table.header[i], row[i]]


# --------------------------------------------------------------------------- #
# The tool
# --------------------------------------------------------------------------- #
def unpivot(
    path: Path,
    output: Path,
    options: UnpivotOptions,
    progress: ProgressFn = noop_progress,
) -> UnpivotResult:
    path, output = Path(path), Path(output)
    suffix = output.suffix.lower()
    if suffix not in {".xlsx", ".csv"}:
        raise XlknifeError("Save the result as .xlsx or .csv.")
    check_output(output, [path])
    progress(1, f"Reading {path.name}")
    rows = read_grid(path, options.sheet)
    if not any(any(r) for r in rows):
        raise XlknifeError(f"{path.name} has no data.")

    layout = options.layout
    table = _table(rows, layout)
    names = _check(table, layout, options.names)
    columns = _unpivoted(table, layout)
    progress(30, "Unpivoting")
    # shortcut: the output is held in memory (about 100 MB per million rows); stream if it hurts
    out = list(unpivot_rows(rows, layout, options.skip_empty))
    if suffix == ".xlsx" and len(out) > MAX_EXCEL_ROWS:
        raise XlknifeError(
            f"The result has {len(out):,} rows, more than Excel's {MAX_EXCEL_ROWS:,}. "
            "Save it as .csv instead."
        )

    cells = len(table.data) * len(columns)
    result = UnpivotResult(
        output=output,
        rows_written=len(out),
        cells_read=cells,
        empty_skipped=cells - len(out),
        left_out=[table.header[i] or f"position {i + 1}" for i in layout.left_out],
        empty_rows=table.empty_rows,
        empty_columns=len(table.empty_columns),
    )
    output.parent.mkdir(parents=True, exist_ok=True)
    if options.clean:
        frame, trimmed = clean_frame(pd.DataFrame(out, columns=names, dtype=str))
        if suffix == ".csv":  # a CSV holds text only, so only the trimming applies
            result.clean_report = CleanReport(cells_trimmed=trimmed)
            _write_csv(output, names, frame.values.tolist(), progress)
        else:
            data, reports = infer_types(frame)
            result.clean_report = CleanReport(columns=reports, cells_trimmed=trimmed)
            typed = list(zip(*data.values(), strict=True)) if data else []
            _write_xlsx(output, names, typed, [r.applied for r in reports], progress)
    elif suffix == ".csv":
        _write_csv(output, names, out, progress)
    else:
        _write_xlsx(output, names, out, None, progress)
    progress(100, "Done")
    return result


def unpivoted_positions(rows: Sequence[Sequence[str]], layout: Layout) -> list[int]:
    """Positions along the header line that become rows (not ID, left out or fully empty)."""
    return _unpivoted(_table(rows, layout), layout)


def check(rows: Sequence[Sequence[str]], layout: Layout, names: Sequence[str]) -> list[str]:
    """Raise ``XlknifeError`` saying what is missing; return the names, trimmed."""
    return _check(_table(rows, layout), layout, names)


def _check(table: _Table, layout: Layout, names: Sequence[str]) -> list[str]:
    positions = len(table.header)
    picked = [*layout.ids, *layout.left_out]
    if any(not 0 <= i < positions for i in picked):
        raise XlknifeError("A picked column is outside the sheet. Pick the columns again.")
    if set(layout.ids) & set(layout.left_out) or len(set(picked)) != len(picked):
        raise XlknifeError("A column is picked twice. Pick the columns again.")
    if not layout.ids:
        raise XlknifeError("Mark at least one ID column (kept on every row).")
    if not _unpivoted(table, layout):
        raise XlknifeError("Leave at least one column to unpivot.")
    clean = [n.strip() for n in names]
    if len(clean) != len(layout.ids) + 2:
        raise XlknifeError("Name every output column.")
    if not all(clean):
        raise XlknifeError("Every output column needs a name.")
    seen: set[str] = set()
    for name in clean:
        if name.casefold() in seen:
            raise XlknifeError(f"Two output columns are called '{name}'. Rename one.")
        seen.add(name.casefold())
    return clean


# --------------------------------------------------------------------------- #
# Writing
# --------------------------------------------------------------------------- #
def _write_csv(
    output: Path, names: list[str], rows: Sequence[Sequence[object]], progress: ProgressFn
) -> None:
    # utf-8-sig: Excel only shows accents correctly in a CSV that starts with a BOM.
    with output.open("w", encoding="utf-8-sig", newline="") as fh:
        writer = csv.writer(fh)
        writer.writerow(names)
        for n, row in enumerate(rows, start=1):
            writer.writerow(row)
            _tick(n, len(rows), progress)


def _write_xlsx(
    output: Path,
    names: list[str],
    rows: Sequence[Sequence[object]],
    types: list[ColumnType] | None,
    progress: ProgressFn,
) -> None:
    wb = Workbook(write_only=True)
    ws = wb.create_sheet(SHEET_TITLE)
    ws.freeze_panes = "A2"
    ws.append(_header(ws, names))
    for n, row in enumerate(rows, start=1):
        ws.append(_typed_row(ws, row, types) if types else write_only_row(ws, row))  # type: ignore[arg-type]
        _tick(n, len(rows), progress)
    wb.save(output)


def _header(ws: WriteOnlyWorksheet, names: list[str]) -> list[WriteOnlyCell]:
    cells = []
    for name in names:
        cell = WriteOnlyCell(ws, value=name)
        cell.font, cell.fill = FONT_HEADER, FILL_HEADER
        cells.append(cell)
    return cells


def _typed_row(
    ws: WriteOnlyWorksheet, row: Sequence[object], types: list[ColumnType]
) -> list[object]:
    out: list[object] = []
    for value, kind in zip(row, types, strict=True):
        if isinstance(value, str):
            out.extend(write_only_row(ws, [value]))
        elif kind in _FORMATS:
            cell = WriteOnlyCell(ws, value=value)
            cell.number_format = _FORMATS[kind]
            out.append(cell)
        else:
            out.append(value)
    return out


def _tick(n: int, total: int, progress: ProgressFn) -> None:
    if n % _PROGRESS_EVERY == 0:
        progress(30 + int(69 * n / max(total, 1)), f"Wrote {n:,} of {total:,} rows")
