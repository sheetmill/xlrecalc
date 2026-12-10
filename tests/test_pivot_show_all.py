"""Items with no data and sorted groups: ``compute`` against capture ``pivot_show_all``.

Each case's workbook before the refresh gives ``compute``'s input (items, flags, filters,
groupings, sorts, subtotals and "Show items with no data", the file's ``showAll`` left out);
Excel's refreshed copy gives every line, every value and each axis field's items.
"""

from __future__ import annotations

import ast
import json
import math
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

from tests.test_pivot import _po_ours
from tests.test_pivot_filter import _text
from xlrecalc import UnsupportedError
from xlrecalc.pivot import FILE_FILTER_KINDS, Field, Filter, Grouping, Item, PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_show_all.tsv",
    "mac": CAPTURES / "pivot_show_all_mac.tsv",
}


def _body(path: Path) -> list[str]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line for line in lines if line and not line.startswith("#")]


def test_pivot_show_all_is_the_same_on_both_platforms() -> None:
    """But the outer month groups' texts, in each platform's short date (sa_months), and the
    ranges sorted descending by their texts, in each platform's order of text (Windows puts
    1-1 before 10-10, the Mac after it)."""
    apart = {"sa_months", "sd_ranges", "sd_ranges_om", "sd_ranges_new"}

    def kept(rows: list[str]) -> list[str]:
        return [
            r for r in rows
            if r.split("\t")[0] not in apart and r.split("\t")[1:3] != ["field", "Months (Date)"]
        ]  # fmt: skip

    assert kept(_body(FILES["windows"])) == kept(_body(FILES["mac"]))


def _compute(case: str, tmp: Path, platform: str) -> PivotResult:
    from capture.pivot_filter_probe import FIELDS
    from capture.pivot_show_all_probe import CASES, case_file, records
    from capture.pivot_slicer_probe import shared_values

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    with zipfile.ZipFile(path) as z:
        cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode("utf-8")
        table = z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8")
    names = re.findall(r'<cacheField name="([^"]*)"', cache)
    blocks = dict(re.findall(r'<cacheField name="([^"]*)"[^>]*>(.*?)</cacheField>', cache, re.S))
    shared, groups, fields = {}, {}, {}
    for name in names:
        block = blocks.get(name, "")
        m = re.search(r'<fieldGroup base="(\d+)">(.*?)</fieldGroup>', block, re.S)
        if m:
            texts = list(re.findall(r'<s v="([^"]*)"', m[2]))
            groups[name] = [t.replace("&lt;", "<").replace("&gt;", ">") for t in texts]
            by = re.search(r'groupBy="(\w+)"', m[2])
            step = re.search(r'groupInterval="([^"]*)"', m[2])
            fields[name] = Grouping(
                names[int(m[1])],
                by[1] if by else "range",  # type: ignore[arg-type]
                interval=float(step[1]) if step else None,
            )
        values = shared_values(cache, name) if "<sharedItems" in block else []
        if values and name not in groups:
            shared[name] = values
    items: dict[str, list[Item]] = {}
    settings: dict[str, dict[str, Any]] = {}
    elements = re.findall(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", table, re.S)
    for k, element in enumerate(elements):
        name, head = names[k], re.match(r"<pivotField\b[^>]*>", element)[0]  # type: ignore[index]
        if 'axis="' not in head:
            continue
        values = groups.get(name) or shared.get(name, [])
        found = re.findall(r'<item x="(\d+)"( h="1")?', element)
        items[name] = [Item(values[int(x)], False, int(x), bool(h)) for x, h in found]
        attrs: dict[str, Any] = {"show_items_with_no_data": 'showAll="0"' not in head}
        if 'sortType="descending"' in head:
            attrs["sort"] = "descending"
        if 'subtotalTop="0"' in head:
            attrs["subtotal_top"] = False
        if 'defaultSubtotal="0"' in head:
            attrs["subtotals"] = False
        settings[name] = attrs

    def axis(tag: str) -> list[str]:
        m = re.search(rf"<{tag}\b[^>]*>(.*?)</{tag}>", table, re.S)
        xs = [int(x) for x in re.findall(r'<field x="(-?\d+)"', m[1])] if m else []
        return [names[x] for x in xs if x >= 0]

    filters: dict[str, list[Filter]] = {}
    for field, kind, v1, v2, options in CASES[case][1]:
        name = FILE_FILTER_KINDS[kind]
        if kind in ("count", "percent", "sum") and not options.get("top", True):
            name = name.replace("_top_", "_bottom_")  # type: ignore[assignment]
        filters.setdefault(field, []).append(Filter(name, v1, v2, options.get("measure")))
    out: dict[str, Field] = {}
    for name in {*settings, *fields, *filters}:
        out[name] = Field(
            grouping=fields.get(name), filters=tuple(filters.get(name, ())),
            **settings.get(name, {}),
        )  # fmt: skip
    source = {
        name: [float(v) if isinstance(v, int) else v for v in column]
        for name, column in zip(FIELDS, zip(*records(case), strict=True), strict=True)
    }
    data = [names[int(f)] for f in re.findall(r'<dataField [^>]*?fld="(\d+)"', table)]
    return compute(
        source, rows=axis("rowFields"), columns=axis("colFields"),
        values=[(d, "sum") for d in data], items=items, shared_items=shared, fields=out,
        platform=platform,
    )  # fmt: skip


def _excel(case: str, platform: str) -> dict[str, Any]:
    out: dict[str, Any] = {"rowItems": [], "colItems": [], "fields": {}, "cells": {}}
    previous: dict[str, tuple[int, ...]] = {"rowItems": (), "colItems": ()}
    for row in _body(FILES[platform]):
        name, kind, where, attrs, value = row.split("\t")
        if name != case:
            continue
        if kind == "cell":
            out["cells"][where] = ast.literal_eval(value)
        elif kind == "field":
            out["fields"][where] = [i for i in ast.literal_eval(value) if "t" not in i[1]]
        elif kind in ("rowItems", "colItems"):
            at = json.loads(attrs)
            members = (*previous[kind][: int(at.get("r", 0))], *ast.literal_eval(value))
            previous[kind] = members
            line_kind = at.get("t", "data")
            out[kind].append((line_kind, () if line_kind == "grand" else members))
    return out


def _letters(n: int) -> str:
    """Column ``n``'s letters (1 is A)."""
    out = ""
    while n:
        n, r = divmod(n - 1, 26)
        out = chr(ord("A") + r) + out
    return out


def _cases() -> list[str]:
    from capture.pivot_show_all_probe import CASES

    return list(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_items_with_no_data_and_sorted_groups(case: str, platform: str, tmp_path: Path) -> None:
    excel = _excel(case, platform)
    result = _compute(case, tmp_path, platform)
    assert _po_ours(result.row_lines) == excel["rowItems"]
    if result.column_lines and result.column_lines[0].members:
        assert _po_ours(result.column_lines) == excel["colItems"]
    labels = next(int(r[1:]) for r, v in excel["cells"].items() if v == "Row Labels")
    for (r, c, _d), value in result.values.items():
        where = f"{_letters(2 + c)}{labels + 1 + r}"
        assert excel["cells"].get(where) == value, where
    for name, found in excel["fields"].items():
        if found and name in result.items:
            expected = [(v, f.get("m") == "1", f.get("h") == "1") for v, f in found]
            got = [(_text(i.value), i.missing, i.hidden) for i in result.items[name]]
            assert got == expected, name


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_value_filter_keeps_records_by_their_own_outer_group(
    platform: str, tmp_path: Path
) -> None:
    """Case ``sa_top``: the top 2 names in each Cat; a name is kept in one and not in the other."""
    from capture.pivot_filter_probe import FIELDS
    from capture.pivot_show_all_probe import records

    cells = _excel("sa_top", platform)["cells"]
    result = _compute("sa_top", tmp_path, platform)
    assert set(result.kept_records) == {"Name"}
    column = {f: k for k, f in enumerate(FIELDS)}
    own = list(zip(records("sa_top"), result.kept_records["Name"], strict=True))
    by_name: dict[object, set[bool]] = {}
    for record, kept in own:
        by_name.setdefault(record[column["Name"]], set()).add(kept)
    assert {True, False} in by_name.values()
    labels = next(int(r[1:]) for r, v in cells.items() if v == "Row Labels")
    for r, line in enumerate(result.row_lines):
        named = [
            _text(result.items[f][m].value)
            for f, m in zip(("Cat", "Name"), line.members, strict=False)
        ]
        behind = [
            record[column["Amount"]] for record, kept in own
            if kept and [_text(record[column[f]]) for f in ("Cat", "Name")][: len(named)] == named
        ]  # fmt: skip
        assert behind
        assert cells[f"B{labels + 1 + r}"] == math.fsum(behind)


def test_an_ascending_sort_of_ranges_is_refused() -> None:
    source = {"Q": [1.0, 2.0, 15.0], "V": [1.0, 2.0, 3.0]}
    field = Field(grouping=Grouping("Q", "range", 0.0, 20.0, 10.0), sort="ascending")
    with pytest.raises(UnsupportedError):
        compute(source, rows=["Q"], values=[("V", "sum")], fields={"Q": field})
