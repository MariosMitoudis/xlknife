"""Merge a folder of spreadsheets into one workbook (a Power Query append).

Columns are aligned **by header name**, so files with columns in a different
order, or with extra columns, merge correctly. Missing columns are blank.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd
from openpyxl import Workbook

from xlknife.core.clean import CleanReport, ColumnType, clean_frame, infer_types
from xlknife.core.excel import TEXT_FORMAT, autofit_columns, write_header
from xlknife.core.io import (
    EXCEL_MAX_ROWS,
    SUPPORTED_SUFFIXES,
    ProgressFn,
    XlknifeError,
    list_sheets,
    noop_progress,
    read_table,
)

SOURCE_COLUMN = "Source File"
SOURCE_SHEET_COLUMN = "Source Sheet"


@dataclass(frozen=True)
class MergeOptions:
    recursive: bool = False
    all_sheets: bool = False
    add_source_column: bool = True
    clean: bool = False
    deduplicate: bool = False


@dataclass
class MergeResult:
    output: Path
    files_merged: int
    rows_written: int
    duplicates_removed: int = 0
    skipped: list[tuple[Path, str]] = field(default_factory=list)
    clean_report: CleanReport | None = None

    def summary_lines(self) -> list[str]:
        lines = [
            f"Merged {self.files_merged} file(s) into {self.output.name}",
            f"{self.rows_written:,} rows written",
        ]
        if self.duplicates_removed:
            lines.append(f"{self.duplicates_removed:,} duplicate rows removed")
        for path, why in self.skipped:
            lines.append(f"Skipped {path.name}: {why}")
        if self.clean_report:
            lines.extend(self.clean_report.summary_lines())
        return lines


def find_input_files(folder: Path, recursive: bool = False) -> list[Path]:
    """Return supported spreadsheet files in ``folder``, sorted by name.

    Excel lock files (``~$Book1.xlsx``) are ignored.
    """
    folder = Path(folder)
    if not folder.is_dir():
        raise XlknifeError(f"Not a folder: {folder}")
    pattern = "**/*" if recursive else "*"
    return sorted(
        p
        for p in folder.glob(pattern)
        if p.is_file() and p.suffix.lower() in SUPPORTED_SUFFIXES and not p.name.startswith("~$")
    )


def merge_folder(
    folder: Path,
    output: Path,
    options: MergeOptions | None = None,
    progress: ProgressFn = noop_progress,
) -> MergeResult:
    options = options or MergeOptions()
    output = Path(output)
    files = [
        f for f in find_input_files(folder, options.recursive) if f.resolve() != output.resolve()
    ]
    if not files:
        raise XlknifeError("No .xlsx, .xlsm or .csv files found in that folder.")

    frames: list[pd.DataFrame] = []
    skipped: list[tuple[Path, str]] = []
    for i, path in enumerate(files):
        progress(int(60 * i / len(files)), f"Reading {path.name}")
        try:
            frames.extend(_read_all(path, Path(folder), options))
        except Exception as exc:  # one bad file should not sink the whole merge
            skipped.append((path, str(exc) or type(exc).__name__))

    if not frames:
        raise XlknifeError("None of the files could be read.")

    progress(65, "Combining")
    merged = pd.concat(frames, ignore_index=True, sort=False).fillna("")
    merged = _order_columns(merged, frames)

    clean_report: CleanReport | None = None
    if options.clean:
        progress(70, "Cleaning text")
        merged, trimmed = clean_frame(merged)
        clean_report = CleanReport(cells_trimmed=trimmed)

    duplicates = 0
    if options.deduplicate:
        progress(75, "Removing duplicates")
        # Provenance columns differ per file, so they must not count.
        subset = [c for c in merged.columns if c not in (SOURCE_COLUMN, SOURCE_SHEET_COLUMN)]
        before = len(merged)
        merged = merged.drop_duplicates(subset=subset, keep="first").reset_index(drop=True)
        duplicates = before - len(merged)

    if len(merged) + 1 > EXCEL_MAX_ROWS:
        raise XlknifeError(
            f"Merged result has {len(merged):,} rows, more than Excel's limit of "
            f"{EXCEL_MAX_ROWS - 1:,}. Merge fewer files or enable deduplication."
        )

    progress(80, "Writing workbook")
    columns = [str(c) for c in merged.columns]
    if options.clean:
        typed, reports = infer_types(merged)
        assert clean_report is not None
        clean_report.columns = reports
        types = {r.name: r.applied for r in reports}
    else:
        typed = {c: merged[c].tolist() for c in columns}
        types = {c: ColumnType.TEXT for c in columns}

    _write(output, columns, typed, types)
    progress(100, "Done")
    return MergeResult(
        output=output,
        files_merged=len(files) - len(skipped),
        rows_written=len(merged),
        duplicates_removed=duplicates,
        skipped=skipped,
        clean_report=clean_report,
    )


def _read_all(path: Path, root: Path, options: MergeOptions) -> list[pd.DataFrame]:
    sheets: list[str | int] = list(list_sheets(path)) if options.all_sheets else [0]
    if not sheets:  # CSV
        sheets = [0]
    label = str(path.relative_to(root)) if options.recursive else path.name
    frames = []
    for sheet in sheets:
        df = read_table(path, sheet)
        if df.empty and len(df.columns) == 0:
            continue
        if options.add_source_column:
            df.insert(0, SOURCE_COLUMN, label)
            if options.all_sheets and isinstance(sheet, str):
                df.insert(1, SOURCE_SHEET_COLUMN, sheet)
        frames.append(df)
    return frames


def _order_columns(merged: pd.DataFrame, frames: list[pd.DataFrame]) -> pd.DataFrame:
    """Keep columns in first-seen order across files (concat may reorder)."""
    order: list[str] = []
    for df in frames:
        for col in df.columns:
            if col not in order:
                order.append(col)
    return merged[order]


def _write(
    output: Path,
    columns: list[str],
    data: dict[str, list[object]],
    types: dict[str, ColumnType],
) -> None:
    wb = Workbook(write_only=False)
    ws = wb.active
    assert ws is not None
    ws.title = "Merged"
    write_header(ws, columns)

    n_rows = len(next(iter(data.values()))) if data else 0
    formats = {
        ColumnType.DATE: "yyyy-mm-dd",
        ColumnType.DATETIME: "yyyy-mm-dd hh:mm:ss",
        ColumnType.TEXT: TEXT_FORMAT,
    }
    for r in range(n_rows):
        for c, name in enumerate(columns, start=1):
            value = data[name][r]
            if value == "":
                continue
            cell = ws.cell(row=r + 2, column=c, value=value)
            fmt = formats.get(types[name])
            if fmt:
                cell.number_format = fmt

    sample = [columns] + [[data[c][r] for c in columns] for r in range(min(n_rows, 500))]
    autofit_columns(ws, sample)
    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
