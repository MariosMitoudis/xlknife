"""Split a CSV that is too big for Excel into Excel-sized pieces.

The CSV is streamed row by row and written with openpyxl's *write-only* mode,
so memory use stays flat no matter how large the input is. Every part repeats
the header row and every value is written as text.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from itertools import chain, islice
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import Cell, WriteOnlyCell
from openpyxl.worksheet._write_only import WriteOnlyWorksheet

from xlknife.core.excel import FILL_HEADER, FONT_HEADER, write_only_row
from xlknife.core.io import (
    EXCEL_MAX_ROWS,
    ProgressFn,
    XlknifeError,
    count_lines,
    iter_csv_rows,
    noop_progress,
    unique_path,
)

MAX_ROWS_PER_PART = EXCEL_MAX_ROWS - 1  # leave room for the header
_PROGRESS_EVERY = 50_000


class SplitMode(str, Enum):
    FILES = "files"  # one .xlsx per part
    SHEETS = "sheets"  # one .xlsx with a worksheet per part


@dataclass(frozen=True)
class SplitOptions:
    rows_per_part: int = MAX_ROWS_PER_PART
    mode: SplitMode = SplitMode.FILES


@dataclass
class SplitResult:
    outputs: list[Path] = field(default_factory=list)
    parts: int = 0
    rows: int = 0

    def summary_lines(self) -> list[str]:
        return [f"{self.rows:,} rows split into {self.parts} part(s)"]


def split_csv(
    src: Path,
    out_dir: Path,
    options: SplitOptions | None = None,
    progress: ProgressFn = noop_progress,
) -> SplitResult:
    options = options or SplitOptions()
    src, out_dir = Path(src), Path(out_dir)
    if not src.is_file():
        raise XlknifeError(f"File not found: {src}")
    if not 1 <= options.rows_per_part <= MAX_ROWS_PER_PART:
        raise XlknifeError(f"Rows per part must be between 1 and {MAX_ROWS_PER_PART:,}.")

    rows = iter_csv_rows(src)
    header = next(rows, None)
    if header is None:
        raise XlknifeError("The CSV file is empty.")
    out_dir.mkdir(parents=True, exist_ok=True)
    progress(1, "Counting rows")
    total = max(count_lines(src) - 1, 1)

    result = SplitResult()
    wb: Workbook | None = None
    while True:
        part = islice(rows, options.rows_per_part)
        first = next(part, None)
        if first is None and result.parts:
            break  # a header-only CSV still produces one (empty) part
        result.parts += 1
        if wb is None or options.mode is SplitMode.FILES:
            wb = Workbook(write_only=True)
        ws = wb.create_sheet(f"Part {result.parts}")
        ws.freeze_panes = "A2"
        ws.append(_header_row(ws, header))
        for row in chain([first], part) if first is not None else ():
            ws.append(write_only_row(ws, row))
            result.rows += 1
            if result.rows % _PROGRESS_EVERY == 0:
                progress(min(95, int(95 * result.rows / total)), f"Wrote {result.rows:,} rows")
        if options.mode is SplitMode.FILES:
            result.outputs.append(_save(wb, out_dir / f"{src.stem}_part{result.parts:03d}.xlsx"))

    if options.mode is SplitMode.SHEETS and wb is not None:
        result.outputs.append(_save(wb, out_dir / f"{src.stem}_split.xlsx"))
    progress(100, "Done")
    return result


def _header_row(ws: WriteOnlyWorksheet, header: list[str]) -> list[Cell]:
    cells = []
    for value in write_only_row(ws, header):
        cell = value if isinstance(value, Cell) else WriteOnlyCell(ws, value=value)
        cell.font, cell.fill = FONT_HEADER, FILL_HEADER
        cells.append(cell)
    return cells


def _save(wb: Workbook, path: Path) -> Path:
    path = unique_path(path)  # never overwrite an earlier split
    wb.save(path)
    return path
