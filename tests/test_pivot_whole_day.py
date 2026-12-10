"""Date filters by whole days and by the moment: ``compute`` against capture ``pivot_whole_day``.

Each case's workbook before the refresh gives ``compute``'s filter: its type, its dates (the file's
serials, with their times) and whether it carries Excel's "Whole Days" marker. Excel's refreshed
copy gives every line and value. The filters Excel made itself (its menus and its object model)
say when it writes the marker.
"""

from __future__ import annotations

import ast
import datetime as dt
import json
import math
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

from xlrecalc.pivot import FILE_FILTER_KINDS, Field, Filter, Grouping, Item, PivotResult, compute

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


def _filter_of(table: str) -> tuple[Filter, bool]:
    """The one filter of a table's part as a caller gives it, and whether it has the marker."""
    m = re.search(r"<filters\b.*?</filters>", table, re.S)
    assert m is not None
    (kind,) = re.findall(r'<filter [^>]*?type="(\w+)"', m[0])
    start = dt.datetime(1899, 12, 30)
    dates = [
        start + dt.timedelta(seconds=round(float(v) * 86400))
        for v in re.findall(r'<customFilter\b[^>]*?val="([^"]*)"', m[0])
    ]
    marked = 'useWholeDay="1"' in m[0]
    return Filter(FILE_FILTER_KINDS[kind], *dates, whole_day=marked), marked


def _before(case: str, tmp: Path) -> str:
    """The case's workbook before the refresh: its table's part."""
    from capture.pivot_whole_day_probe import case_file

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    with zipfile.ZipFile(path) as z:
        return z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8")


def _compute(case: str, tmp: Path, platform: str) -> tuple[dict[str, list[Any]], PivotResult]:
    from capture.pivot_filter_probe import FIELDS
    from capture.pivot_whole_day_probe import RECORDS

    source = {f: list(c) for f, c in zip(FIELDS, zip(*RECORDS, strict=True), strict=True)}
    source["Amount"] = [float(v) for v in source["Amount"]]
    rule, _ = _filter_of(_before(case, tmp))
    fields = {"Date": Field(filters=(rule,))}
    rows = ["Date"]
    if case.startswith("g_"):
        rows = ["Months (Date)"]
        fields[rows[0]] = Field(grouping=Grouping("Date", "months"))
    result = compute(
        {"Date": source["Date"], "Amount": source["Amount"]}, rows=rows,
        values=[("Amount", "sum")], order="build", fields=fields, platform=platform,
        now=_refresh_day(platform),
    )  # fmt: skip
    return source, result


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_every_case(platform: str, tmp_path: Path) -> None:
    """Each case's values, line by line and in total, and its records by ``kept_records``."""
    cells: dict[str, dict[str, Any]] = {}
    for case, kind, where, _, value in _body(platform):
        if kind == "cell":
            cells.setdefault(case, {})[where] = ast.literal_eval(value)
    for case in _cases():
        source, result = _compute(case, tmp_path, platform)
        shown = cells[case]
        last = max(int(ref[1:]) for ref in shown)
        assert shown[f"A{last}"] == "Grand Total"
        excel = sorted(str(shown[f"B{r}"]) for r in range(4, last))
        got = [result.values[(r, 0, 0)] for r in range(len(result.row_lines))]
        assert sorted(str(v) for v in got[:-1]) == excel, case
        assert got[-1] == shown.get(f"B{last}"), case
        kept = result.kept_records["Date"]
        total = math.fsum(v for v, k in zip(source["Amount"], kept, strict=True) if k)
        assert (total if any(kept) else None) == shown.get(f"B{last}"), case


def test_excel_marks_whole_days_only_where_they_are_chosen() -> None:
    """Its menus and its object model alike: the dialog opens with the box not ticked."""
    from capture.pivot_whole_day_probe import MADE

    for name in MADE:
        with zipfile.ZipFile(MADE_DIR / f"{name}.xlsx") as z:
            _, marked = _filter_of(z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8"))
        assert marked == name.endswith(("_tick", "_on")), name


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


def test_a_timeline_keeps_the_whole_of_its_last_day() -> None:
    """``date_between`` on no axis, by whole days; by the moment it stops at midnight."""
    source = {
        "R": ["a", "b", "c"],
        "D": [dt.datetime(2026, 12, 8), dt.datetime(2026, 12, 9, 15), dt.datetime(2026, 12, 10)],
        "V": [1.0, 2.0, 4.0],
    }
    items = {"D": [Item(d, False, k) for k, d in enumerate(source["D"])]}
    ends = (dt.datetime(2026, 12, 8), dt.datetime(2026, 12, 9))
    for whole, kept in ((True, (True, True, False)), (False, (True, False, False))):
        span = Filter("date_between", *ends, whole_day=whole)
        result = compute(source, rows=["R"], values=[("V", "sum")], items=items,
                         shared_items={"D": source["D"]},
                         fields={"D": Field(filters=(span,))})  # fmt: skip
        assert result.kept_records == {"D": kept}
