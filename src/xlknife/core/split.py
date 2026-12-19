"""Split a CSV that is too big for Excel into Excel-sized pieces.

The CSV is streamed in chunks and written with openpyxl's *write-only* mode,
so memory use stays flat no matter how large the input is. Every part repeats
the header row and every value is written as text.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.worksheet._write_only import WriteOnlyWorksheet

from xlknife.core.excel import FILL_HEADER, FONT_HEADER
from xlknife.core.io import (
    EXCEL_MAX_ROWS,
    ProgressFn,
    XlknifeError,
    count_lines,
    iter_csv_chunks,
    noop_progress,
    unique_path,
)

MAX_ROWS_PER_PART = EXCEL_MAX_ROWS - 1  # leave room for the header
_STREAM_CHUNK = 50_000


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
        where = self.outputs[0].parent if self.outputs else ""
        return [
            f"{self.rows:,} rows split into {self.parts} part(s)",
            f"{len(self.outputs)} file(s) written to {where}",
        ]


class _PartWriter:
    """Manages the current output workbook/sheet and rolls over at the limit."""

    def __init__(self, src: Path, out_dir: Path, options: SplitOptions, header: list[str]):
        self.src, self.out_dir, self.options, self.header = src, out_dir, options, header
        self.result = SplitResult()
        self.wb: Workbook | None = None
        self.wb_path: Path | None = None
        self.ws: WriteOnlyWorksheet | None = None
        self.rows_in_part = 0

    def _header_cells(self, ws: WriteOnlyWorksheet) -> list[WriteOnlyCell]:
        cells = []
        for name in self.header:
            cell = WriteOnlyCell(ws, value=name)
            cell.font, cell.fill = FONT_HEADER, FILL_HEADER
            cells.append(cell)
        return cells

    def _start_part(self) -> None:
        self.result.parts += 1
        n = self.result.parts
        if self.options.mode is SplitMode.FILES or self.wb is None:
            self._save()
            self.wb = Workbook(write_only=True)
            self.wb_path = self._target_path()
        title = f"Part {n}"
        self.ws = self.wb.create_sheet(title)
        self.ws.freeze_panes = "A2"
        self.ws.append(self._header_cells(self.ws))
        self.rows_in_part = 0

    def _target_path(self) -> Path:
        stem = self.src.stem
        if self.options.mode is SplitMode.SHEETS:
            return unique_path(self.out_dir / f"{stem}_split.xlsx")
        return unique_path(self.out_dir / f"{stem}_part{self.result.parts:03d}.xlsx")

    def append(self, row: list[str]) -> None:
        if self.ws is None or self.rows_in_part >= self.options.rows_per_part:
            self._start_part()
        assert self.ws is not None
        self.ws.append(row)
        self.rows_in_part += 1
        self.result.rows += 1

    def _save(self) -> None:
        if self.wb is not None and self.wb_path is not None:
            self.wb.save(self.wb_path)
            self.result.outputs.append(self.wb_path)
            self.wb = None

    def close(self) -> SplitResult:
        if self.result.parts == 0:  # header-only CSV still yields one file
            self._start_part()
        self._save()
        return self.result


def split_csv(
    src: Path,
    out_dir: Path,
    options: SplitOptions | None = None,
    progress: ProgressFn = noop_progress,
) -> SplitResult:
    options = options or SplitOptions()
    src, out_dir = Path(src), Path(out_dir)
    if not src.exists():
        raise XlknifeError(f"File not found: {src}")
    if not 1 <= options.rows_per_part <= MAX_ROWS_PER_PART:
        raise XlknifeError(f"Rows per part must be between 1 and {MAX_ROWS_PER_PART:,}.")
    out_dir.mkdir(parents=True, exist_ok=True)

    progress(1, "Counting rows")
    total = max(count_lines(src) - 1, 1)

    writer: _PartWriter | None = None
    for chunk in iter_csv_chunks(src, _STREAM_CHUNK):
        if writer is None:
            writer = _PartWriter(src, out_dir, options, [str(c) for c in chunk.columns])
        for row in chunk.itertuples(index=False, name=None):
            writer.append(list(row))
        done = writer.result.rows
        progress(min(95, int(95 * done / total)), f"Wrote {done:,} rows")

    if writer is None:
        raise XlknifeError("The CSV file is empty.")
    progress(97, "Saving")
    result = writer.close()
    progress(100, "Done")
    return result
