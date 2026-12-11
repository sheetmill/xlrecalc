"""Slicers and timelines: ``compute`` against capture ``pivot_slicer``, on both platforms.

A slicer is a manual filter on its field, on an axis or not: its cache's selection hides the
other items (the caller's mapping, as xlio's refresh makes it). A timeline is a ``date_between``
filter on its date field. Each case's workbook before the refresh gives ``compute``'s input;
Excel's refreshed copy gives every line, every value and each field's items.
"""

from __future__ import annotations

import ast
import dataclasses
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

from tests.test_pivot import _po_ours
from xlrecalc.pivot import Field, Filter, Item, PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_slicer.tsv",
    "mac": CAPTURES / "pivot_slicer_mac.tsv",
}


def _body(path: Path) -> list[str]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line for line in lines if line and not line.startswith("#")]


def test_pivot_slicer_is_the_same_on_both_platforms() -> None:
    assert _body(FILES["windows"]) == _body(FILES["mac"])


def _compute(case: str, tmp: Path) -> PivotResult:
    """``compute`` over the case's workbook before the refresh, slicers and timeline mapped."""
    from capture.pivot_slicer_probe import FIELDS, case_file, records, shared_values

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    with zipfile.ZipFile(path) as z:
        cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode("utf-8")
        table = z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8")
        slicers = {
            re.search(r'sourceName="([^"]*)"', x)[1]: x  # type: ignore[index]
            for n in z.namelist()
            if n.startswith("xl/slicerCaches/")
            for x in [z.read(n).decode("utf-8")]
        }
        timeline = (
            z.read("xl/timelineCaches/timelineCache1.xml").decode("utf-8")
            if "xl/timelineCaches/timelineCache1.xml" in z.namelist()
            else None
        )
    names = re.findall(r'<cacheField name="([^"]*)"', cache)
    shared = {n: shared_values(cache, n) for n in names}
    shared = {n: v for n, v in shared.items() if v}
    selected: dict[str, set[int]] = {}
    for field, xml in slicers.items():  # nothing selected reads as all selected
        chosen = {int(x) for x in re.findall(r'<i x="(\d+)"[^/]*\bs="1"', xml)}
        selected[field] = chosen or set(range(len(shared[field])))
    items: dict[str, list[Item]] = {}
    fields_xml = re.findall(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", table, re.S)
    for k, element in enumerate(fields_xml):
        xs = [int(x) for x in re.findall(r'<item x="(\d+)"', element)]
        if xs:
            name = names[k]
            items[name] = [
                Item(shared[name][x], False, x, name in selected and x not in selected[name])
                for x in xs
            ]
    fields: dict[str, Field] = {}
    if timeline is not None:  # a timeline's field gets items, as a slicer's does
        items.setdefault("Date", [])
        m = re.search(r'<selection startDate="([^"]*)" endDate="([^"]*)"', timeline)
        if m:
            start, end = dt.datetime.fromisoformat(m[1]), dt.datetime.fromisoformat(m[2])
            fields["Date"] = Field(filters=(Filter("date_between", start, end, whole_day=True),))
    for name in slicers:
        fields[name] = dataclasses.replace(fields.get(name, Field()), hidden_by_slicer=True)
    pages = {names[int(f)]: None for f in re.findall(r'<pageField fld="(\d+)"', table)}
    source: dict[str, list[Any]] = {
        name: [float(v) if isinstance(v, int) else v for v in column]
        for name, column in zip(FIELDS, zip(*records(case), strict=True), strict=True)
    }
    return compute(
        source, rows=["Region"], values=[("Amount", "sum")], items=items, shared_items=shared,
        fields=fields, pages=pages,
    )  # fmt: skip


def _excel(case: str, platform: str) -> tuple[list[Any], dict[str, list[Any]], dict[int, object]]:
    """Excel's rows (type, members), each field's items (value text, flags) and column B."""
    lines: list[Any] = []
    fields: dict[str, list[Any]] = {}
    cells: dict[int, object] = {}
    previous: tuple[int, ...] = ()
    for row in _body(FILES[platform]):
        name, kind, where, attrs, value = row.split("\t")
        if name != case:
            continue
        if kind == "cell" and where.startswith("B"):
            cells[int(where[1:])] = ast.literal_eval(value)
        elif kind == "field":
            fields[where] = [i for i in ast.literal_eval(value) if "t" not in i[1]]
        elif kind == "rowItems":
            at = json.loads(attrs)
            members = (*previous[: int(at.get("r", 0))], *ast.literal_eval(value))
            previous = members
            line_kind = at.get("t", "data")
            lines.append((line_kind, () if line_kind == "grand" else members))
    return lines, fields, cells


def _text(value: object) -> object:
    """A value as the capture's rows spell a shared item (``v``)."""
    if isinstance(value, dt.datetime):
        return value.isoformat()
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else repr(value)
    return value


def _active_slicers(case: str) -> set[str]:
    """The fields whose slicer selects some items and not others in ``case``."""
    from capture.pivot_slicer_probe import CASES

    return {c[1] for c in CASES[case][1] if c[0] == "select"}


def _cases() -> list[str]:
    from capture.pivot_slicer_probe import CASES

    return list(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_slicers_and_timelines(case: str, platform: str, tmp_path: Path) -> None:
    """Capture pivot_slicer: lines, values and every field's items after the refresh."""
    result = _compute(case, tmp_path)
    lines, fields, cells = _excel(case, platform)
    ours = _po_ours(result.row_lines)
    assert ours == lines
    for r in range(len(lines)):  # every table at Pivot!A3, its lines from row 4
        assert result.values[(r, 0, 0)] == cells.get(4 + r), r
    slicers = _active_slicers(case)
    for name, found in fields.items():
        if not found:
            continue
        expected = [(v, f.get("m") == "1", f.get("h") == "1") for v, f in found]
        got = [
            # the caller's: under a slicer's active selection a vanished item is unselected
            (_text(i.value), i.missing, i.hidden or (name in slicers and i.missing))
            for i in result.items[name]
        ]
        assert got == expected, name


def test_a_filter_on_no_axis_does_nothing_and_a_date_filter_over_other_values_is_refused() -> None:
    from xlrecalc import UnsupportedError

    day = dt.datetime(2024, 1, 1)
    source = {"R": ["a", "b"], "D": [day, "x"], "V": [1.0, 2.0]}
    plain = compute(source, rows=["R"], values=[("V", "sum")], order="build")
    off_axis = {"D": Field(filters=(Filter("label_contains", "a"),))}
    ignored = compute(source, rows=["R"], values=[("V", "sum")], order="build", fields=off_axis)
    assert ignored == plain
    with pytest.raises(UnsupportedError):
        compute(source, rows=["R"], values=[("V", "sum")], order="build",
                fields={"D": Field(filters=(Filter("date_between", day, day),))})  # fmt: skip
