"""Shared helpers for writing styled Excel output with openpyxl."""

from __future__ import annotations

from collections.abc import Iterable, Sequence

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# A restrained palette that stays readable when printed.
FILL_CHANGED = PatternFill("solid", fgColor="FFF2CC")  # soft amber
FILL_ADDED = PatternFill("solid", fgColor="D9EAD3")  # soft green
FILL_REMOVED = PatternFill("solid", fgColor="F4CCCC")  # soft red
FILL_REVIEW = PatternFill("solid", fgColor="FCE5CD")  # soft orange
FILL_HEADER = PatternFill("solid", fgColor="262A30")
FILL_INFO_HEADER = PatternFill("solid", fgColor="3D5A80")

FONT_HEADER = Font(bold=True, color="FFFFFF")
FONT_REMOVED = Font(strike=True, color="7F1D1D")
FONT_ADDED_HEADER = Font(bold=True, color="1E4620")
BORDER_THIN = Border(bottom=Side(style="thin", color="3A3F47"))

TEXT_FORMAT = "@"


def write_header(ws: Worksheet, headers: Sequence[str], row: int = 1) -> None:
    for col, name in enumerate(headers, start=1):
        cell = ws.cell(row=row, column=col, value=name)
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.border = BORDER_THIN
        cell.alignment = Alignment(vertical="center")
    ws.freeze_panes = ws.cell(row=row + 1, column=1)


def autofit_columns(
    ws: Worksheet, rows: Iterable[Sequence[object]], min_width: int = 8, max_width: int = 60
) -> None:
    """Approximate Excel's autofit using the longest value per column."""
    widths: dict[int, int] = {}
    for row in rows:
        for i, value in enumerate(row, start=1):
            length = len(str(value)) if value is not None else 0
            if length > widths.get(i, 0):
                widths[i] = length
    for i, width in widths.items():
        ws.column_dimensions[get_column_letter(i)].width = max(min_width, min(max_width, width + 2))


def safe_sheet_title(name: str, existing: set[str]) -> str:
    """Return a valid, unique worksheet title (<=31 chars, no []:*?/\\)."""
    cleaned = "".join("_" if ch in "[]:*?/\\" else ch for ch in name).strip("'") or "Sheet"
    cleaned = cleaned[:31]
    title, n = cleaned, 2
    while title.lower() in {e.lower() for e in existing}:
        suffix = f" ({n})"
        title = cleaned[: 31 - len(suffix)] + suffix
        n += 1
    return title
