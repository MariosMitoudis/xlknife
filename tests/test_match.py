import pytest
from openpyxl import load_workbook

from xlknife.core.io import XlknifeError
from xlknife.core.match import MatchOptions, MatchStatus, match_files, match_values

RIGHT = ["Acme Corporation", "Globex Ltd", "Initech", "Initech Inc", "Umbrella Group"]


def opts(**kw):
    return MatchOptions(left_column="a", right_column="b", **kw)


def test_statuses():
    left = ["acme corporation", "Globex Limited", "Initech", "Zebra Farms", ""]
    m = {x.left_value: x for x in match_values(left, RIGHT, opts())}
    assert m["acme corporation"].status is MatchStatus.EXACT
    assert m["Globex Limited"].best == "Globex Ltd"
    assert m["Initech"].status is MatchStatus.EXACT
    assert m["Zebra Farms"].status is MatchStatus.NO_MATCH
    assert m[""].status is MatchStatus.NO_MATCH


def test_ambiguity_flagged_for_review():
    [m] = match_values(["Initech Co"], RIGHT, opts(ambiguity_margin=15))
    assert m.status is MatchStatus.REVIEW
    assert "Ambiguous" in m.note


def test_invalid_thresholds():
    with pytest.raises(XlknifeError):
        match_values(["x"], RIGHT, opts(accept_threshold=50, review_threshold=80))


def test_match_files_report(tmp_path, write_xlsx):
    left = write_xlsx("l.xlsx", [["Company"], ["Acme Corp"], ["Nothing Alike"]])
    right = write_xlsx("r.xlsx", [["Name", "ID"], ["Acme Corporation", "007"]])
    out = tmp_path / "m.xlsx"
    options = MatchOptions(
        left_column="Company", right_column="Name", right_columns_to_copy=("ID",)
    )
    result = match_files(left, right, out, options)
    ws = load_workbook(out)["Matches"]
    header = [c.value for c in ws[1]]
    assert header[:4] == ["Company", "Match", "Score", "Status"]
    assert ws.cell(2, 2).value == "Acme Corporation"
    assert ws.cell(2, header.index("Right: ID") + 1).value == "007"
    assert sum(result.counts.values()) == 2
