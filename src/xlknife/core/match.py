"""Fuzzy-match records between two datasets with RapidFuzz.

For each row of the *left* dataset the best candidate in the *right* dataset
is found, scored 0-100, and given a status that tells a human what to do:

=============  ===========================================================
``Exact``      normalised values are identical
``Matched``    score >= the accept threshold and clearly better than #2
``Review``     score between the thresholds, **or** the runner-up is within
               ``ambiguity_margin`` points (two plausible candidates)
``No match``   score below the review threshold
=============  ===========================================================
"""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from rapidfuzz import fuzz, process, utils

from xlknife.core.excel import (
    FILL_ADDED,
    FILL_INFO_HEADER,
    FILL_REMOVED,
    FILL_REVIEW,
    TEXT_FORMAT,
    autofit_columns,
    write_cell,
    write_header,
)
from xlknife.core.io import ProgressFn, XlknifeError, check_output, noop_progress, read_table


class Scorer(str, Enum):
    WRATIO = "Weighted (WRatio)"
    TOKEN_SORT = "Token sort"
    TOKEN_SET = "Token set"
    PARTIAL = "Partial"
    SIMPLE = "Simple ratio"


_SCORERS = {
    Scorer.WRATIO: fuzz.WRatio,
    Scorer.TOKEN_SORT: fuzz.token_sort_ratio,
    Scorer.TOKEN_SET: fuzz.token_set_ratio,
    Scorer.PARTIAL: fuzz.partial_ratio,
    Scorer.SIMPLE: fuzz.ratio,
}


class MatchStatus(str, Enum):
    EXACT = "Exact"
    MATCHED = "Matched"
    REVIEW = "Review"
    NO_MATCH = "No match"


@dataclass(frozen=True)
class MatchOptions:
    left_column: str
    right_column: str
    scorer: Scorer = Scorer.WRATIO
    accept_threshold: float = 90.0
    review_threshold: float = 70.0
    ambiguity_margin: float = 3.0
    normalise: bool = True  # lowercase, strip punctuation, collapse spaces
    right_columns_to_copy: tuple[str, ...] = ()

    def validate(self) -> None:
        if not 0 <= self.review_threshold <= self.accept_threshold <= 100:
            raise XlknifeError("Thresholds must satisfy 0 <= review <= accept <= 100.")


@dataclass(frozen=True)
class Match:
    left_value: str
    best: str
    score: float
    runner_up: str
    runner_up_score: float
    right_index: int | None
    status: MatchStatus
    note: str


@dataclass
class MatchResult:
    matches: list[Match]
    output: Path | None = None
    counts: Counter[MatchStatus] = field(default_factory=Counter)

    @property
    def outputs(self) -> list[Path]:
        return [self.output] if self.output else []

    def summary_lines(self) -> list[str]:
        total = len(self.matches) or 1
        return [
            f"{s.value}: {self.counts[s]:,} ({100 * self.counts[s] / total:.1f}%)"
            for s in MatchStatus
        ]


_BATCH = 256  # left values scored per cdist call (memory: _BATCH x len(right) floats)


def match_values(
    left: list[str], right: list[str], options: MatchOptions, progress: ProgressFn = noop_progress
) -> list[Match]:
    """Pure matching of two lists of strings. Returns one Match per left value.

    Choices are normalised once up front and scored in batches with
    ``rapidfuzz.process.cdist`` on all CPU cores, which is orders of magnitude
    faster than calling ``extract`` per row.
    """
    options.validate()
    scorer = _SCORERS[options.scorer]

    def norm(value: str) -> str:
        return utils.default_process(value) if options.normalise else value

    # Collapse duplicate right values so a duplicate never appears as its own
    # "ambiguous" runner-up; remember where each one first occurred.
    first_index: dict[str, int] = {}
    for i, value in enumerate(right):
        if value.strip() and value not in first_index:
            first_index[value] = i
    choices = list(first_index)
    processed = [norm(c) for c in choices]
    exact_lookup: dict[str, str] = {}
    for original, key in zip(choices, processed, strict=True):
        if key:
            exact_lookup.setdefault(key, original)

    results: dict[str, Match] = {}
    fuzzy: list[str] = []
    for value in dict.fromkeys(left):  # unique, order-preserving
        key = norm(value)
        if not value.strip():
            results[value] = Match(value, "", 0.0, "", 0.0, None, MatchStatus.NO_MATCH, "Empty")
        elif key in exact_lookup:
            best = exact_lookup[key]
            results[value] = Match(
                value, best, 100.0, "", 0.0, first_index[best], MatchStatus.EXACT, ""
            )
        elif not choices:
            results[value] = Match(
                value, "", 0.0, "", 0.0, None, MatchStatus.NO_MATCH, "No candidates"
            )
        else:
            fuzzy.append(value)

    for start in range(0, len(fuzzy), _BATCH):
        progress(10 + int(80 * start / max(len(fuzzy), 1)), f"Matching {start:,}/{len(fuzzy):,}")
        batch = fuzzy[start : start + _BATCH]
        scores = process.cdist(
            [norm(v) for v in batch],
            processed,
            scorer=scorer,
            dtype=np.float32,
            workers=-1,
        )
        for value, row in zip(batch, scores, strict=True):
            results[value] = _classify(value, row, choices, first_index, options)

    return [results[v] for v in left]


def _classify(
    value: str,
    row: np.ndarray,
    choices: list[str],
    first_index: dict[str, int],
    options: MatchOptions,
) -> Match:
    """Turn one row of the score matrix into a Match with a status."""
    if len(row) > 1:
        top2 = np.argpartition(row, -2)[-2:]
        best_i, runner_i = (top2[1], top2[0]) if row[top2[1]] >= row[top2[0]] else top2
        runner, runner_score = choices[runner_i], round(float(row[runner_i]), 1)
    else:
        best_i, runner, runner_score = 0, "", 0.0
    best, score = choices[best_i], round(float(row[best_i]), 1)

    if score < options.review_threshold:
        note = f"Best score {score:g} below {options.review_threshold:g}"
        return Match(value, best, score, runner, runner_score, None, MatchStatus.NO_MATCH, note)
    if runner and score - runner_score < options.ambiguity_margin:
        status, note = MatchStatus.REVIEW, f"Ambiguous: '{runner}' scored {runner_score:g}"
    elif score < options.accept_threshold:
        status, note = (
            MatchStatus.REVIEW,
            f"Score {score:g} below accept threshold ({options.accept_threshold:g})",
        )
    else:
        status, note = MatchStatus.MATCHED, ""
    return Match(value, best, score, runner, runner_score, first_index[best], status, note)


def match_files(
    left_path: Path,
    right_path: Path,
    output: Path,
    options: MatchOptions,
    left_sheet: str | int = 0,
    right_sheet: str | int = 0,
    progress: ProgressFn = noop_progress,
) -> MatchResult:
    options.validate()
    check_output(output, [left_path, right_path])
    progress(2, "Reading left dataset")
    left = read_table(left_path, left_sheet)
    progress(6, "Reading right dataset")
    right = read_table(right_path, right_sheet)
    for name, df, col in (
        ("left", left, options.left_column),
        ("right", right, options.right_column),
    ):
        if col not in df.columns:
            raise XlknifeError(f"Column '{col}' not found in the {name} dataset.")
    for col in options.right_columns_to_copy:
        if col not in right.columns:
            raise XlknifeError(f"Column '{col}' not found in the right dataset.")

    matches = match_values(
        left[options.left_column].tolist(), right[options.right_column].tolist(), options, progress
    )
    result = MatchResult(matches, Path(output), Counter(m.status for m in matches))
    progress(92, "Writing report")
    write_match_report(left, right, result, options, Path(output))
    progress(100, "Done")
    return result


_STATUS_FILL = {
    MatchStatus.EXACT: FILL_ADDED,
    MatchStatus.MATCHED: FILL_ADDED,
    MatchStatus.REVIEW: FILL_REVIEW,
    MatchStatus.NO_MATCH: FILL_REMOVED,
}


def write_match_report(
    left: pd.DataFrame,
    right: pd.DataFrame,
    result: MatchResult,
    options: MatchOptions,
    output: Path,
) -> None:
    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Matches"

    left_cols = [str(c) for c in left.columns]
    copy_cols = list(options.right_columns_to_copy)
    added = [
        "Match",
        "Score",
        "Status",
        "Runner-up",
        "Runner-up Score",
        "Note",
        *[f"Right: {c}" for c in copy_cols],
    ]
    headers = left_cols + added
    write_header(ws, headers)
    for c in range(len(left_cols) + 1, len(headers) + 1):
        ws.cell(row=1, column=c).fill = FILL_INFO_HEADER

    status_col = len(left_cols) + 3
    for r, (row, m) in enumerate(
        zip(left.itertuples(index=False), result.matches, strict=True), start=2
    ):
        copied = (
            [str(right.iloc[m.right_index][c]) for c in copy_cols]
            if m.right_index is not None
            else [""] * len(copy_cols)
        )
        values = [
            *row,
            m.best,
            m.score,
            m.status.value,
            m.runner_up,
            m.runner_up_score or None,
            m.note,
            *copied,
        ]
        for c, v in enumerate(values, start=1):
            write_cell(
                ws, r, c, v if v != "" else None, TEXT_FORMAT if isinstance(v, str) else None
            )
        ws.cell(row=r, column=status_col).fill = _STATUS_FILL[m.status]

    autofit_columns(ws, [headers] + [list(r) for r in left.head(300).itertuples(index=False)])
    ws.auto_filter.ref = ws.dimensions

    summary = wb.create_sheet("Summary")
    write_header(summary, ["Status", "Rows", "Meaning"])
    meaning = {
        MatchStatus.EXACT: "Identical after normalisation",
        MatchStatus.MATCHED: f"Score >= {options.accept_threshold:.0f} and unambiguous",
        MatchStatus.REVIEW: "Needs a human: low-ish score or two close candidates",
        MatchStatus.NO_MATCH: f"Best score < {options.review_threshold:.0f}",
    }
    for i, s in enumerate(MatchStatus, start=2):
        summary.cell(row=i, column=1, value=s.value).fill = _STATUS_FILL[s]
        summary.cell(row=i, column=2, value=result.counts[s])
        summary.cell(row=i, column=3, value=meaning[s])
    summary.cell(row=7, column=1, value="Scorer")
    summary.cell(row=7, column=2, value=options.scorer.value)
    autofit_columns(summary, [("Status", "Rows", "x" * 50)])

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
