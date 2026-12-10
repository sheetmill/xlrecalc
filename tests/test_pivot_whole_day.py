"""Capture ``pivot_whole_day``: date filters with and without Excel's "Whole Days" marker.

Both platforms keep the same records, a second refresh changes nothing, and the filters Excel made
itself (its menus and its object model) say when it writes the marker.
"""

from __future__ import annotations

import datetime as dt
import json
import re
import zipfile
from pathlib import Path

CAPTURES = Path(__file__).with_name("captures")
MADE_DIR = CAPTURES / "pivot_whole_day_made"
FILES = {
    "windows": CAPTURES / "windows" / "pivot_whole_day.tsv",
    "mac": CAPTURES / "pivot_whole_day_mac.tsv",
}


def _body(platform: str) -> list[list[str]]:
    lines = FILES[platform].read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if line and not line.startswith("#")]


def _refresh_day(platform: str) -> dt.datetime:
    m = re.search(r"^# refreshed on: (\S+)", FILES[platform].read_text(encoding="utf-8"), re.M)
    assert m is not None
    return dt.datetime.fromisoformat(m[1])


def _cases() -> list[str]:
    from capture.pivot_whole_day_probe import CASES

    return list(CASES)


def test_the_capture_is_the_same_on_both_platforms_and_refreshed_again() -> None:
    """But for the texts of the month groups' ends, in each platform's short date."""
    rows = {p: [r for r in _body(p) if r[1:3] != ["field", "Months (Date)"]] for p in FILES}
    assert rows["windows"] == rows["mac"]
    assert _refresh_day("windows") == _refresh_day("mac")
    again = [r[4] for r in rows["windows"] if r[1] == "again"]
    assert again == ["'same'"] * len(_cases())


def test_excel_marks_whole_days_only_where_they_are_chosen() -> None:
    """Its menus and its object model alike: the dialog opens with the box not ticked."""
    from capture.pivot_whole_day_probe import MADE

    for name in MADE:
        with zipfile.ZipFile(MADE_DIR / f"{name}.xlsx") as z:
            table = z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8")
        assert ('useWholeDay="1"' in table) == name.endswith(("_tick", "_on")), name


def test_the_filters_excel_made_show_the_same_before_a_refresh() -> None:
    from capture.pivot_whole_day_probe import MADE

    refreshed: dict[str, list[list[str]]] = {}
    for case, kind, *row in _body("windows"):
        if kind == "rowItems":
            refreshed.setdefault(case, []).append(row)
    for name in MADE:
        with zipfile.ZipFile(MADE_DIR / f"{name}.xlsx") as z:
            table = z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8")
        m = re.search(r"<rowItems\b[^>]*>(.*?)</rowItems>", table, re.S)
        assert m is not None
        lines = [
            [int(v or 0) for v in re.findall(r'<x(?: v="(\d+)")?/>', i)]
            for i in re.findall(r"<i\b.*?</i>", m[1], re.S)
        ]
        assert lines == [json.loads(r[2]) for r in refreshed[f"made_{name}"]], name
