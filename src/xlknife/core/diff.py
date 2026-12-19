"""Compare an old and a new version of a sheet and highlight what changed.

Rows are paired either by a **key column** (e.g. an ID; robust to sorting,
insertions and deletions) or, if no key is given, by **row position**.

The output workbook is the *new* sheet with:

* changed cells filled amber, the old value attached as a cell comment
* added rows filled green
* removed rows appended at the bottom, filled red and struck through
* a ``Change Info`` column describing every change in plain words
* a ``Summary`` sheet with counts
"""

from __future__ import annotations

from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.comments import Comment

from xlknife.core.excel import (
    FILL_ADDED,
    FILL_CHANGED,
    FILL_INFO_HEADER,
    FILL_REMOVED,
    FONT_ADDED_HEADER,
    FONT_REMOVED,
    TEXT_FORMAT,
    autofit_columns,
    write_cell,
    write_header,
)
from xlknife.core.io import ProgressFn, XlknifeError, check_output, noop_progress, read_table

INFO_COLUMN = "Change Info"


class RowStatus(str, Enum):
    UNCHANGED = "unchanged"
    CHANGED = "changed"
    ADDED = "added"
    REMOVED = "removed"


@dataclass(frozen=True)
class CellChange:
    column: str
    old: str
    new: str


@dataclass
class RowDiff:
    status: RowStatus
    values: list[str]  # in output column order
    changes: list[CellChange] = field(default_factory=list)
    key: str = ""

    def describe(self) -> str:
        if self.status is RowStatus.ADDED:
            return "Added row"
        if self.status is RowStatus.REMOVED:
            return "Removed row"
        if self.status is RowStatus.CHANGED:
            parts = [f"{c.column}: '{c.old}' -> '{c.new}'" for c in self.changes]
            return f"{len(self.changes)} change(s): " + "; ".join(parts)
        return ""


@dataclass(frozen=True)
class DiffOptions:
    key_column: str | None = None
    ignore_case: bool = False
    ignore_whitespace: bool = False
    only_changes: bool = False  # omit unchanged rows from the output


@dataclass
class DiffResult:
    columns: list[str]
    rows: list[RowDiff]
    added_columns: list[str]
    removed_columns: list[str]
    output: Path | None = None

    @property
    def outputs(self) -> list[Path]:
        return [self.output] if self.output else []

    def count(self, status: RowStatus) -> int:
        return sum(1 for r in self.rows if r.status is status)

    @property
    def cells_changed(self) -> int:
        return sum(len(r.changes) for r in self.rows)

    def summary_lines(self) -> list[str]:
        lines = [
            f"{self.count(RowStatus.CHANGED):,} changed rows ({self.cells_changed:,} cells)",
            f"{self.count(RowStatus.ADDED):,} added rows",
            f"{self.count(RowStatus.REMOVED):,} removed rows",
            f"{self.count(RowStatus.UNCHANGED):,} unchanged rows",
        ]
        if self.added_columns:
            lines.append("New columns: " + ", ".join(self.added_columns))
        if self.removed_columns:
            lines.append("Removed columns: " + ", ".join(self.removed_columns))
        return lines


# --------------------------------------------------------------------------- #
# Comparison
# --------------------------------------------------------------------------- #
def compare_frames(old: pd.DataFrame, new: pd.DataFrame, options: DiffOptions) -> DiffResult:
    """Pure comparison of two string DataFrames. No I/O."""
    old_cols, new_cols = list(old.columns), list(new.columns)
    removed_cols = [c for c in old_cols if c not in new_cols]
    added_cols = [c for c in new_cols if c not in old_cols]
    columns = new_cols + removed_cols  # keep the new layout; old-only columns at the end
    shared = [c for c in new_cols if c in old_cols]

    def norm(value: str) -> str:
        if options.ignore_whitespace:
            value = " ".join(value.split())
        if options.ignore_case:
            value = value.casefold()
        return value

    def row_values(row: pd.Series, source_cols: list[str]) -> list[str]:
        return [str(row[c]) if c in source_cols else "" for c in columns]

    def diff_pair(o: pd.Series, n: pd.Series, key: str) -> RowDiff:
        changes = [
            CellChange(c, str(o[c]), str(n[c]))
            for c in shared
            if norm(str(o[c])) != norm(str(n[c]))
        ]
        values = row_values(n, new_cols)
        # Values of removed columns are shown from the old row for context.
        for c in removed_cols:
            values[columns.index(c)] = str(o[c])
        status = RowStatus.CHANGED if changes else RowStatus.UNCHANGED
        return RowDiff(status, values, changes, key)

    rows: list[RowDiff] = []
    if options.key_column:
        key = options.key_column
        for name, frame in (("old", old), ("new", new)):
            if key not in frame.columns:
                raise XlknifeError(f"Key column '{key}' not found in the {name} sheet.")
            # Checked after normalising, so "A" and "a" clash when case is ignored.
            keys = frame[key].map(norm)
            dupes = frame[key][keys.duplicated(keep=False)]
            if not dupes.empty:
                sample = ", ".join(repr(v) for v in dupes.unique()[:5])
                raise XlknifeError(
                    f"Key column '{key}' has repeated or empty values in the {name} sheet "
                    f"({sample}). Pick a column that uniquely identifies each row."
                )
        old_by_key = {norm(str(k)): r for k, (_, r) in zip(old[key], old.iterrows(), strict=True)}
        seen: set[str] = set()
        for _, n in new.iterrows():
            k = norm(str(n[key]))
            seen.add(k)
            o = old_by_key.get(k)
            if o is None:
                rows.append(RowDiff(RowStatus.ADDED, row_values(n, new_cols), key=str(n[key])))
            else:
                rows.append(diff_pair(o, n, str(n[key])))
        for k, o in old_by_key.items():
            if k not in seen:
                rows.append(RowDiff(RowStatus.REMOVED, row_values(o, old_cols), key=str(o[key])))
    else:
        common = min(len(old), len(new))
        for i in range(common):
            rows.append(diff_pair(old.iloc[i], new.iloc[i], str(i + 2)))
        for i in range(common, len(new)):
            rows.append(RowDiff(RowStatus.ADDED, row_values(new.iloc[i], new_cols)))
        for i in range(common, len(old)):
            rows.append(RowDiff(RowStatus.REMOVED, row_values(old.iloc[i], old_cols)))

    return DiffResult(columns, rows, added_cols, removed_cols)


def diff_files(
    old_path: Path,
    new_path: Path,
    output: Path,
    options: DiffOptions | None = None,
    old_sheet: str | int = 0,
    new_sheet: str | int = 0,
    progress: ProgressFn = noop_progress,
) -> DiffResult:
    options = options or DiffOptions()
    check_output(output, [old_path, new_path])
    progress(5, "Reading old file")
    old = read_table(old_path, old_sheet)
    progress(25, "Reading new file")
    new = read_table(new_path, new_sheet)
    progress(45, "Comparing")
    result = compare_frames(old, new, options)
    progress(70, "Writing report")
    write_diff_report(result, Path(output), options)
    result.output = Path(output)
    progress(100, "Done")
    return result


# --------------------------------------------------------------------------- #
# Report
# --------------------------------------------------------------------------- #
def write_diff_report(result: DiffResult, output: Path, options: DiffOptions) -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Changes"

    headers = [*result.columns, INFO_COLUMN]
    write_header(ws, headers)
    info_col = len(headers)
    ws.cell(row=1, column=info_col).fill = FILL_INFO_HEADER
    for name in result.added_columns:
        cell = ws.cell(row=1, column=result.columns.index(name) + 1)
        cell.fill = FILL_ADDED
        cell.font = FONT_ADDED_HEADER
    for name in result.removed_columns:
        cell = ws.cell(row=1, column=result.columns.index(name) + 1)
        cell.fill = FILL_REMOVED
        cell.font = FONT_REMOVED

    # Removed rows go last so the sheet still reads like the new version.
    ordered = [r for r in result.rows if r.status is not RowStatus.REMOVED] + [
        r for r in result.rows if r.status is RowStatus.REMOVED
    ]
    col_index = {c: i for i, c in enumerate(result.columns, start=1)}
    excel_row = 2
    for row in ordered:
        if options.only_changes and row.status is RowStatus.UNCHANGED:
            continue
        for c, value in enumerate(row.values, start=1):
            cell = write_cell(ws, excel_row, c, value or None, TEXT_FORMAT)
            if row.status is RowStatus.ADDED:
                cell.fill = FILL_ADDED
            elif row.status is RowStatus.REMOVED:
                cell.fill = FILL_REMOVED
                cell.font = FONT_REMOVED
        for change in row.changes:
            cell = ws.cell(row=excel_row, column=col_index[change.column])
            cell.fill = FILL_CHANGED
            cell.comment = Comment(f"Old value: {change.old or '(empty)'}", "xlknife")
        write_cell(ws, excel_row, info_col, row.describe() or None)
        excel_row += 1

    autofit_columns(ws, [headers] + [[*r.values, r.describe()] for r in ordered[:500]])
    ws.auto_filter.ref = ws.dimensions

    summary = wb.create_sheet("Summary")
    write_header(summary, ["Metric", "Value"])
    rows = [
        ("Changed rows", result.count(RowStatus.CHANGED)),
        ("Changed cells", result.cells_changed),
        ("Added rows", result.count(RowStatus.ADDED)),
        ("Removed rows", result.count(RowStatus.REMOVED)),
        ("Unchanged rows", result.count(RowStatus.UNCHANGED)),
        ("New columns", ", ".join(result.added_columns) or "-"),
        ("Removed columns", ", ".join(result.removed_columns) or "-"),
        ("Matched by", options.key_column or "row position"),
    ]
    for i, (k, v) in enumerate(rows, start=2):
        write_cell(summary, i, 1, k)
        write_cell(summary, i, 2, v)
    summary.cell(row=len(rows) + 3, column=1, value="Legend")
    for i, (label, fill) in enumerate(
        [("Changed cell", FILL_CHANGED), ("Added row", FILL_ADDED), ("Removed row", FILL_REMOVED)],
        start=len(rows) + 4,
    ):
        summary.cell(row=i, column=1, value=label).fill = fill
    autofit_columns(summary, [("Removed columns", "x" * 30)])

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
