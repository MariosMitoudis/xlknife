"""Reading and writing tabular files without mangling the data.

The golden rule of xlknife: **values are read as text**. pandas' default type
inference turns ``"021"`` into ``21`` and ``"1E5"`` into ``100000.0``; we never
let that happen implicitly. Any type conversion is an explicit, opt-in step
(see :mod:`xlknife.core.clean`) that verifies it is lossless.
"""

from __future__ import annotations

import csv
import datetime as dt
from collections.abc import Callable, Iterator
from pathlib import Path

import pandas as pd
from openpyxl import load_workbook

EXCEL_SUFFIXES = {".xlsx", ".xlsm"}
CSV_SUFFIXES = {".csv", ".tsv", ".txt"}
SUPPORTED_SUFFIXES = EXCEL_SUFFIXES | CSV_SUFFIXES

# Excel's hard limit is 1,048,576 rows including the header row.
EXCEL_MAX_ROWS = 1_048_576

ProgressFn = Callable[[int, str], None]
"""Callback ``(percent 0-100, message)`` used by long-running tools."""


def noop_progress(_pct: int, _msg: str) -> None:
    """Default progress callback that ignores updates."""


class XlknifeError(Exception):
    """A user-facing error with a message safe to show in the UI."""


# --------------------------------------------------------------------------- #
# Encoding / delimiter detection
# --------------------------------------------------------------------------- #
_ENCODINGS = ("utf-8-sig", "cp1252", "latin-1")


def detect_encoding(path: Path, sample_bytes: int = 1 << 20) -> str:
    """Return the first encoding that decodes a sample of ``path`` cleanly."""
    raw = path.open("rb").read(sample_bytes)
    for enc in _ENCODINGS:
        try:
            raw.decode(enc)
        except UnicodeDecodeError:
            continue
        return enc
    return "latin-1"  # never fails


def detect_delimiter(path: Path, encoding: str) -> str:
    """Sniff the delimiter from the first few lines; fall back to a comma."""
    with path.open("r", encoding=encoding, newline="") as fh:
        sample = "".join(fh.readline() for _ in range(20))
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        return "\t" if path.suffix.lower() == ".tsv" else ","


# --------------------------------------------------------------------------- #
# Cell -> text conversion
# --------------------------------------------------------------------------- #
def cell_to_text(value: object) -> str:
    """Convert an openpyxl cell value to the text a user would expect to see.

    Integers stay integers (``21`` not ``21.0``), datetimes drop a zero time
    component, and ``None`` becomes an empty string.
    """
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if value.is_integer() and abs(value) < 1e15:
            return str(int(value))
        # 15 significant digits is what Excel itself displays, so 0.1 + 0.2
        # shows as 0.3 rather than 0.30000000000000004.
        return f"{value:.15g}"
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0, 0):
            return value.date().isoformat()
        return value.isoformat(sep=" ")
    if isinstance(value, dt.date | dt.time):
        return value.isoformat()
    return str(value)


def _dedupe_headers(headers: list[str]) -> list[str]:
    """Make headers unique and non-empty (``Column 3``, ``Name (2)``)."""
    seen: dict[str, int] = {}
    out: list[str] = []
    for i, raw in enumerate(headers, start=1):
        name = raw.strip() or f"Column {i}"
        if name in seen:
            seen[name] += 1
            name = f"{name} ({seen[name]})"
        else:
            seen[name] = 1
        out.append(name)
    return out


# --------------------------------------------------------------------------- #
# Public readers
# --------------------------------------------------------------------------- #
def list_sheets(path: Path) -> list[str]:
    """Return worksheet names for an Excel file, or ``[]`` for CSV."""
    path = Path(path)
    if path.suffix.lower() not in EXCEL_SUFFIXES:
        return []
    wb = load_workbook(path, read_only=True)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def read_table(path: Path, sheet: str | int = 0) -> pd.DataFrame:
    """Read an Excel sheet or CSV into a DataFrame of **strings only**.

    Empty cells become ``""`` (never ``NaN``) so comparisons are predictable.
    """
    path = Path(path)
    suffix = path.suffix.lower()
    if not path.exists():
        raise XlknifeError(f"File not found: {path}")
    if suffix in CSV_SUFFIXES:
        return _read_csv(path)
    if suffix in EXCEL_SUFFIXES:
        return _read_excel(path, sheet)
    raise XlknifeError(f"Unsupported file type '{suffix}'. Use .xlsx, .xlsm or .csv.")


def read_headers(path: Path, sheet: str | int = 0) -> list[str]:
    """Return only the header row; cheap enough to populate UI pickers."""
    path = Path(path)
    if path.suffix.lower() in CSV_SUFFIXES:
        enc = detect_encoding(path)
        delim = detect_delimiter(path, enc)
        with path.open("r", encoding=enc, newline="") as fh:
            first = next(csv.reader(fh, delimiter=delim), [])
        return _dedupe_headers(first)
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[sheet] if isinstance(sheet, str) else wb.worksheets[sheet]
        row = next(ws.iter_rows(max_row=1, values_only=True), ())
        return _dedupe_headers([cell_to_text(v) for v in row])
    finally:
        wb.close()


def _read_csv(path: Path) -> pd.DataFrame:
    enc = detect_encoding(path)
    delim = detect_delimiter(path, enc)
    df = pd.read_csv(
        path,
        dtype=str,
        keep_default_na=False,
        na_filter=False,
        encoding=enc,
        sep=delim,
        engine="python" if len(delim) > 1 else "c",
    )
    df.columns = _dedupe_headers([str(c) for c in df.columns])
    return df


def _read_excel(path: Path, sheet: str | int) -> pd.DataFrame:
    # Reading through openpyxl ourselves (instead of pd.read_excel) lets us
    # control the value->text conversion exactly.
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        try:
            ws = wb[sheet] if isinstance(sheet, str) else wb.worksheets[sheet]
        except (KeyError, IndexError) as exc:
            raise XlknifeError(f"Sheet '{sheet}' not found in {path.name}") from exc
        rows = ws.iter_rows(values_only=True)
        header = next(rows, None)
        if header is None:
            return pd.DataFrame()
        columns = _dedupe_headers([cell_to_text(v) for v in header])
        width = len(columns)
        data: list[list[str]] = []
        for row in rows:
            values = [cell_to_text(v) for v in row[:width]]
            if not any(values):
                continue  # skip fully blank rows (common at the end of sheets)
            values.extend([""] * (width - len(values)))
            data.append(values)
    finally:
        wb.close()
    return pd.DataFrame(data, columns=columns, dtype=str)


def iter_csv_chunks(path: Path, chunk_rows: int) -> Iterator[pd.DataFrame]:
    """Stream a (possibly huge) CSV as string DataFrames of ``chunk_rows``."""
    path = Path(path)
    enc = detect_encoding(path)
    delim = detect_delimiter(path, enc)
    yield from pd.read_csv(
        path,
        dtype=str,
        keep_default_na=False,
        na_filter=False,
        encoding=enc,
        sep=delim,
        chunksize=chunk_rows,
    )


def count_lines(path: Path) -> int:
    """Fast physical line count, used only for progress estimates."""
    count = 0
    with Path(path).open("rb") as fh:
        for block in iter(lambda: fh.read(1 << 20), b""):
            count += block.count(b"\n")
    return count


def unique_path(path: Path) -> Path:
    """Return ``path`` or ``path (2)``, ``path (3)``... if it already exists."""
    path = Path(path)
    if not path.exists():
        return path
    n = 2
    while True:
        candidate = path.with_name(f"{path.stem} ({n}){path.suffix}")
        if not candidate.exists():
            return candidate
        n += 1
