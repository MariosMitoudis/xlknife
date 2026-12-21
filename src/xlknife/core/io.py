"""Reading tabular files without mangling the data.

The golden rule of xlknife: **values are read as text**. pandas' default type
inference turns ``"021"`` into ``21`` and ``"1E5"`` into ``100000.0``; we never
let that happen implicitly. Any type conversion is an explicit, opt-in step
(see :mod:`xlknife.core.clean`) that verifies it is lossless.
"""

from __future__ import annotations

import codecs
import csv
import datetime as dt
import zipfile
from collections.abc import Callable, Generator, Iterable
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.utils.exceptions import InvalidFileException

EXCEL_SUFFIXES = {".xlsx", ".xlsm"}
CSV_SUFFIXES = {".csv", ".tsv", ".txt"}
SUPPORTED_SUFFIXES = EXCEL_SUFFIXES | CSV_SUFFIXES

# Excel's hard limit is 1,048,576 rows including the header row.
EXCEL_MAX_ROWS = 1_048_576

# The default (128 KB) rejects CSVs with very long cells; 2**31-1 fits a C long on Windows.
csv.field_size_limit(2**31 - 1)

ProgressFn = Callable[[int, str], None]
"""Callback ``(percent 0-100, message)`` used by long-running tools."""


def noop_progress(_pct: int, _msg: str) -> None:
    """Default progress callback that ignores updates."""


class XlknifeError(Exception):
    """A user-facing error with a message safe to show in the UI."""


class CancelledError(XlknifeError):
    """Raised from a progress callback to stop a tool early."""

    def __init__(self) -> None:
        super().__init__("Cancelled. Any files already saved were kept.")


# --------------------------------------------------------------------------- #
# CSV
# --------------------------------------------------------------------------- #
_ENCODINGS = ("utf-8-sig", "cp1252")


def detect_encoding(path: Path, sample_bytes: int = 1 << 20) -> str:
    """Return the first encoding that decodes a sample of ``path`` cleanly."""
    with path.open("rb") as fh:
        raw = fh.read(sample_bytes)
    for enc in _ENCODINGS:
        try:
            # final=False tolerates a multi-byte character cut off at the sample end.
            codecs.getincrementaldecoder(enc)().decode(raw, final=False)
        except UnicodeDecodeError:
            continue
        return enc
    return "latin-1"  # decodes any byte sequence


def detect_delimiter(path: Path, encoding: str) -> str:
    """Sniff the delimiter from the first few lines; fall back to a comma or tab."""
    with path.open("r", encoding=encoding, newline="") as fh:
        sample = "".join(fh.readline() for _ in range(20))
    try:
        return csv.Sniffer().sniff(sample, delimiters=",;\t|").delimiter
    except csv.Error:
        return "\t" if path.suffix.lower() == ".tsv" else ","


def iter_csv_rows(path: Path, keep_blank: bool = False) -> Generator[list[str]]:
    """Stream a CSV as lists of strings (header first), skipping blank lines unless asked."""
    path = Path(path)
    encoding = detect_encoding(path)
    delimiter = detect_delimiter(path, encoding)
    with path.open("r", encoding=encoding, newline="") as fh:
        try:
            for row in csv.reader(fh, delimiter=delimiter):
                if keep_blank or any(row):
                    yield row
        except csv.Error as exc:
            raise XlknifeError(f"{path.name} is not a readable CSV: {exc}") from exc


# --------------------------------------------------------------------------- #
# Excel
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
        # 15 significant digits is what Excel itself displays (0.1 + 0.2 -> 0.3).
        return f"{value:.15g}"
    if isinstance(value, dt.datetime):
        if value.time() == dt.time(0, 0):
            return value.date().isoformat()
        return value.isoformat(sep=" ")
    if isinstance(value, dt.date | dt.time):
        return value.isoformat()
    return str(value)


def _open_workbook(path: Path) -> Workbook:
    try:
        return load_workbook(path, read_only=True, data_only=True)
    except (zipfile.BadZipFile, InvalidFileException, KeyError) as exc:
        raise XlknifeError(
            f"{path.name} is not a valid Excel file (is it password-protected or corrupt?)"
        ) from exc


def _iter_excel_rows(
    path: Path, sheet: str | int, keep_blank: bool = False
) -> Generator[list[str]]:
    """Stream a worksheet as lists of strings, skipping fully blank rows unless asked."""
    wb = _open_workbook(path)
    try:
        try:
            ws = wb[sheet] if isinstance(sheet, str) else wb.worksheets[sheet]
        except (KeyError, IndexError) as exc:
            raise XlknifeError(f"Sheet '{sheet}' not found in {path.name}") from exc
        for row in ws.iter_rows(values_only=True):
            values = [cell_to_text(v) for v in row]
            if keep_blank or any(values):
                yield values
    finally:
        wb.close()


# --------------------------------------------------------------------------- #
# Public API
# --------------------------------------------------------------------------- #
def list_sheets(path: Path) -> list[str]:
    """Return worksheet names for an Excel file, or ``[]`` for CSV."""
    path = Path(path)
    if path.suffix.lower() not in EXCEL_SUFFIXES:
        return []
    wb = _open_workbook(path)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def iter_rows(path: Path, sheet: str | int = 0, keep_blank: bool = False) -> Generator[list[str]]:
    """Stream any supported file as lists of strings, header row first.

    ``keep_blank`` keeps fully blank rows, so row positions match the sheet.
    """
    path = Path(path)
    suffix = path.suffix.lower()
    if not path.is_file():
        raise XlknifeError(f"File not found: {path}")
    if suffix in CSV_SUFFIXES:
        return iter_csv_rows(path, keep_blank)
    if suffix in EXCEL_SUFFIXES:
        return _iter_excel_rows(path, sheet, keep_blank)
    raise XlknifeError(f"Unsupported file type '{suffix}'. Use .xlsx, .xlsm or .csv.")


def read_headers(path: Path, sheet: str | int = 0) -> list[str]:
    """Return only the header row; cheap enough to populate UI pickers."""
    return dedupe_headers(next(iter_rows(path, sheet), []))


def read_table(path: Path, sheet: str | int = 0) -> pd.DataFrame:
    """Read an Excel sheet or CSV into a DataFrame of **strings only**.

    Empty cells become ``""`` (never ``NaN``). Rows longer than the header get
    extra ``Column N`` columns rather than losing data.
    """
    rows = iter_rows(path, sheet)
    header = next(rows, None)
    if header is None:
        return pd.DataFrame()
    data = list(rows)
    width = max([len(header), *map(len, data)])
    padded = [r + [""] * (width - len(r)) for r in data]
    header = header + [""] * (width - len(header))
    return pd.DataFrame(padded, columns=dedupe_headers(header), dtype=str)


def dedupe_headers(headers: Iterable[str]) -> list[str]:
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


def find_files(folder: Path, suffixes: Iterable[str], recursive: bool = False) -> list[Path]:
    """Files in ``folder`` with one of ``suffixes``, sorted by path.

    Office lock files (``~$Book1.xlsx``) are ignored.
    """
    folder = Path(folder)
    if not folder.is_dir():
        raise XlknifeError(f"Not a folder: {folder}")
    wanted = {s.lower() for s in suffixes}
    return sorted(
        p
        for p in folder.glob("**/*" if recursive else "*")
        if p.is_file() and p.suffix.lower() in wanted and not p.name.startswith("~$")
    )


def check_output(output: Path, inputs: Iterable[Path]) -> None:
    """Refuse to write a result over one of the files being read."""
    target = Path(output).resolve()
    for path in inputs:
        if Path(path).resolve() == target:
            raise XlknifeError(
                f"The output file would overwrite the input {Path(path).name}. "
                "Choose a different name."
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
    n = 2
    candidate = path
    while candidate.exists():
        candidate = path.with_name(f"{path.stem} ({n}){path.suffix}")
        n += 1
    return candidate
