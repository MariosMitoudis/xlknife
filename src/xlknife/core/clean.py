"""Whitespace cleaning and *lossless* column type inference.

The type of a column is guessed from its first non-empty value (the way a
person skimming the sheet would), but the conversion is only applied if
**every** value in the column converts without changing what it means or how
it reads. If a single value would be altered, the column stays text.

Examples of values that keep a column as text:

* ``021``      - leading zero would be lost
* ``1.50``     - trailing zero would be lost
* ``1E5``      - would become 100000
* ``12345678901234567`` - more digits than Excel can store exactly
"""

from __future__ import annotations

import datetime as dt
import re
import unicodedata
from dataclasses import dataclass, field
from enum import Enum

import pandas as pd

# Each pattern only accepts text that Excel will display back character for character.
_INT_RE = re.compile(r"^(0|-?[1-9]\d{0,14})$")  # no leading zeros, no "-0", <=15 digits
_FLOAT_RE = re.compile(r"^-?(0|[1-9]\d*)\.\d*[1-9]$")  # no trailing zeros
_DATE_RE = re.compile(r"^\d{4}-\d{2}-\d{2}$")
_DATETIME_RE = re.compile(r"^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$")
_BOOL_VALUES = {"TRUE": True, "FALSE": False}  # Excel's own spelling only

# Excel's General format shows at most ~11 characters of a decimal before rounding it.
_MAX_DECIMAL_LENGTH = 11


class ColumnType(str, Enum):
    TEXT = "text"
    INTEGER = "integer"
    DECIMAL = "decimal"
    DATE = "date"
    DATETIME = "datetime"
    BOOLEAN = "boolean"


@dataclass
class ColumnReport:
    name: str
    guessed: ColumnType
    applied: ColumnType
    reason: str = ""


@dataclass
class CleanReport:
    columns: list[ColumnReport] = field(default_factory=list)
    cells_trimmed: int = 0

    def summary_lines(self) -> list[str]:
        lines = [f"Trimmed/cleaned {self.cells_trimmed:,} cells."]
        for c in self.columns:
            if c.applied is not ColumnType.TEXT:
                lines.append(f"  {c.name}: {c.applied.value}")
            elif c.guessed is not ColumnType.TEXT:
                lines.append(f"  {c.name}: kept as text ({c.reason})")
        return lines


# --------------------------------------------------------------------------- #
# Text cleaning
# --------------------------------------------------------------------------- #
_WS_RUN = re.compile(r"\s+")


def clean_text(value: str) -> str:
    """Equivalent of Excel's ``TRIM(CLEAN(x))`` plus non-breaking spaces.

    * strips control / non-printable characters
    * converts NBSP and other unicode spaces to regular spaces
    * collapses internal whitespace runs and trims both ends
    """
    if not value:
        return value
    chars = [
        " " if ch.isspace() else ch
        for ch in value
        if ch.isspace() or unicodedata.category(ch)[0] != "C"
    ]
    return _WS_RUN.sub(" ", "".join(chars)).strip()


def clean_frame(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Apply :func:`clean_text` to every cell. Returns (frame, cells changed)."""
    cleaned = df.map(clean_text)
    changed = int((cleaned != df).to_numpy().sum())
    cleaned.columns = [clean_text(str(c)) or str(c) for c in df.columns]
    return cleaned, changed


# --------------------------------------------------------------------------- #
# Type inference
# --------------------------------------------------------------------------- #
def guess_type(value: str) -> ColumnType:
    if value in _BOOL_VALUES:
        return ColumnType.BOOLEAN
    if _INT_RE.match(value):
        return ColumnType.INTEGER
    if _FLOAT_RE.match(value) and len(value) <= _MAX_DECIMAL_LENGTH:
        return ColumnType.DECIMAL
    if _DATE_RE.match(value) and _parse_date(value) is not None:
        return ColumnType.DATE
    if _DATETIME_RE.match(value) and _parse_datetime(value) is not None:
        return ColumnType.DATETIME
    return ColumnType.TEXT


def _parse_date(value: str) -> dt.date | None:
    try:
        return dt.date.fromisoformat(value)
    except ValueError:
        return None


def _parse_datetime(value: str) -> dt.datetime | None:
    try:
        return dt.datetime.fromisoformat(value)
    except ValueError:
        return None


def convert_value(value: str, kind: ColumnType) -> object | None:
    """Convert one value to ``kind``; return ``None`` if it would be lossy.

    Empty strings are always allowed and map to ``""`` (an empty cell).
    """
    if value == "":
        return ""
    actual = guess_type(value)
    if actual is not kind:
        # "3" is fine in a decimal column; "3.5" in an integer column is not.
        if kind is ColumnType.DECIMAL and actual is ColumnType.INTEGER:
            return int(value)
        return None
    if kind is ColumnType.INTEGER:
        return int(value)
    if kind is ColumnType.DECIMAL:
        return float(value)
    if kind is ColumnType.DATE:
        return _parse_date(value)
    if kind is ColumnType.DATETIME:
        return _parse_datetime(value)
    if kind is ColumnType.BOOLEAN:
        return _BOOL_VALUES[value]
    return value


def infer_column(series: pd.Series, name: str) -> tuple[list[object], ColumnReport]:
    """Infer a column's type from its first non-empty value and convert it.

    Returns the converted values (or the originals if any value was lossy).
    """
    originals: list[str] = series.tolist()
    first = next((v for v in originals if v != ""), "")
    guessed = guess_type(first) if first else ColumnType.TEXT
    if guessed is ColumnType.TEXT:
        return list(originals), ColumnReport(name, guessed, ColumnType.TEXT)

    # An integer-looking first value may still head a decimal column.
    candidates = [guessed]
    if guessed is ColumnType.INTEGER:
        candidates.append(ColumnType.DECIMAL)

    reason = ""
    for kind in candidates:
        converted, reason = _convert_all(originals, kind)
        if converted is not None:
            return converted, ColumnReport(name, guessed, kind)
    return list(originals), ColumnReport(name, guessed, ColumnType.TEXT, reason)


def _convert_all(values: list[str], kind: ColumnType) -> tuple[list[object] | None, str]:
    out: list[object] = []
    for row, value in enumerate(values, start=2):  # row 1 is the header
        converted = convert_value(value, kind)
        if converted is None:
            return None, f"row {row} value {value!r} is not a lossless {kind.value}"
        out.append(converted)
    return out, ""


def infer_types(df: pd.DataFrame) -> tuple[dict[str, list[object]], list[ColumnReport]]:
    """Run :func:`infer_column` on every column of a string DataFrame."""
    data: dict[str, list[object]] = {}
    reports: list[ColumnReport] = []
    for col in df.columns:
        values, report = infer_column(df[col], str(col))
        data[str(col)] = values
        reports.append(report)
    return data, reports
