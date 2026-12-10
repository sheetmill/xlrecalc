"""A grouping a refresh removes: ``compute`` against capture ``pivot_group_breaks``.

Each case's workbook before the refresh, grouped, gives ``compute``'s input, the source changed;
Excel's refreshed copy gives the lines, the values and the fields that are left.
"""

from __future__ import annotations

import ast
import datetime as dt
from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from xlrecalc.pivot import PivotResult

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_group_breaks.tsv",
    "mac": CAPTURES / "pivot_group_breaks_mac.tsv",
}
ARRIVED = {"blank": None, "text": "none", "logical": True, "error": "#N/A", "plain": 5.5,
           "plain_inside": 45400.0, "date": dt.datetime(2024, 4, 18),
           "number": dt.datetime(1900, 1, 4, 12)}  # fmt: skip


def _cases() -> list[str]:
    from capture.pivot_group_breaks_probe import CASES

    return list(CASES)


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook, a value of another kind in its grouped column."""
    from capture.pivot_group_breaks_probe import CASES, TABLES, case_file
    from capture.pivot_group_filters_probe import AUTO
    from capture.pivot_groups_probe import RECORDS

    table, change = CASES[case]
    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    fields = ("Date", "Num", "Amount") if table == "auto" else ("Date", "Short", "Num", "Amount")
    records: Any = AUTO if table == "auto" else RECORDS
    source: dict[str, list[Any]] = {
        f: list(c) for f, c in zip(fields, zip(*records, strict=True), strict=True)
    }
    column, row = TABLES[table]
    source[fields["ABCD".index(column)]][row - 2] = ARRIVED[change]
    return citem.compute_file(path, source, platform=platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_a_value_of_another_kind_removes_the_grouping(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    lines, cells, fields = citem._excel(case, platform)
    if case == "g_my_range_number":  # shown as a date, it is one: the grouping stays
        assert not result.ungrouped
        citem.compare(result, n, columns, lines, cells, fields)
        return
    assert result.ungrouped == (("Num",) if case.startswith("n10") else ("Date",))
    assert not result.groups
    assert set(result.items) == {name for name, found in fields.items() if found}
    if result.items:
        citem.compare(result, n, columns, lines, cells, fields)
    else:  # nothing left on the axes: the total alone, under the data field's name
        assert [line.kind for line in result.row_lines] == ["grand"]
        assert cells == {(3, 1): "Sum of Amount", (4, 1): result.values[(0, 0, 0)]}


def test_the_parts_lose_the_groups() -> None:
    """What a writer gives: no field of groups in the cache or the table, no ``fieldGroup``."""
    for platform in FILES:
        rows = [r.split("\t") for r in citem._body(FILES[platform])]
        for case in _cases():
            if case == "g_my_range_number":
                continue
            own = [(r[1], ast.literal_eval(r[4])) for r in rows if r[0] == case and r[4]]
            caches = [x for kind, x in own if kind == "cacheField"]
            assert len(caches) == len([x for kind, x in own if kind == "pivotField"])
            assert len(caches) == (3 if case.startswith("auto") else 4)
            assert not any("fieldGroup" in x for x in caches)
            assert [x for kind, x in own if kind == "again"] == ["same"]
