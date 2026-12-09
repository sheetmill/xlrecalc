"""Field filters: ``compute`` against capture ``pivot_filter``, on both platforms.

Each case's workbook before the refresh gives ``compute``'s input: its pivot table's fields,
items and filters (the file's types through ``FILE_FILTER_KINDS``), and the day of the refresh as
Excel wrote it (``now``). Excel's refreshed copy gives every line, every value and each field's
items.
"""

from __future__ import annotations

import ast
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

from tests.test_pivot import _po_ours
from xlrecalc import UnsupportedError
from xlrecalc.pivot import FILE_FILTER_KINDS, Field, Filter, Grouping, Item, PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_filter.tsv",
    "mac": CAPTURES / "pivot_filter_mac.tsv",
}
# Cases compute refuses (UnsupportedError), on every platform or on the one named.
REFUSED = {
    "neg2_toppct50": None,  # Top 10 by percent over a negative total: one case
    # a text item gone from a field with a label filter: Excel drops it (two cases), why not known
    "r_label_new": None,
    "r_hidden_new": None,
    # the Mac's order of symbols in a label comparison is not known
    "sym_gt_hash": "mac",
    "sym_lt_under": "mac",
    "sym_gt_plus": "mac",
    "sym_lt_dash": "mac",
}
PLATFORM_CASES = {k for k, v in REFUSED.items() if v == "mac"}  # rows that differ by platform


def _body(path: Path) -> list[str]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line for line in lines if line and not line.startswith("#")]


def _refresh_day(platform: str) -> dt.datetime:
    text = FILES[platform].read_text(encoding="utf-8")
    m = re.search(r"^# refreshed on: (\d{4}-\d\d-\d\d)", text, re.M)
    assert m is not None
    return dt.datetime.fromisoformat(m[1])


def test_pivot_filter_is_the_same_on_both_platforms() -> None:
    """Every case but the symbol comparisons, those Excel did not open (on either platform, an
    error row of its own) and the texts of the outer month groups (each platform's short date)."""
    mac = _body(FILES["mac"])
    unopened = {r.split("\t")[0] for r in mac if r.split("\t")[1] == "error"}
    skip = PLATFORM_CASES | unopened

    def kept(rows: list[str]) -> list[str]:
        return [
            r for r in rows
            if r.split("\t")[0] not in skip and r.split("\t")[1:3] != ["field", "Months (Date)"]
        ]  # fmt: skip

    assert kept(_body(FILES["windows"])) == kept(mac)
    assert _refresh_day("windows") == _refresh_day("mac")


def _filters(case: str, axes: set[str], bases: set[str]) -> dict[str, list[Filter]]:
    """The case's filters as a caller gives them, in the file's order."""
    from capture.pivot_filter_probe import CASES

    out: dict[str, list[Filter]] = {}
    for field, kind, v1, v2, options in CASES[case][1]:
        name = FILE_FILTER_KINDS[kind]
        if kind in ("count", "percent", "sum") and not options.get("top", True):
            name = name.replace("_top_", "_bottom_")  # type: ignore[assignment]
        if name.startswith("date_"):
            v1 = dt.datetime.fromisoformat(v1) if v1 else None
            v2 = dt.datetime.fromisoformat(v2) if v2 else None
        if name == "date_between" and field not in axes and field not in bases:
            continue  # a timeline's filter applies on no axis; a pivot filter there is no timeline
        out.setdefault(field, []).append(Filter(name, v1, v2, options.get("measure")))
    return out


def _compute(case: str, tmp: Path, platform: str) -> PivotResult:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_filter_probe import CASES, case_file, fields_of, records
    from capture.pivot_slicer_probe import shared_values

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    with zipfile.ZipFile(path) as z:
        cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode("utf-8")
        table = z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8")
    names = re.findall(r'<cacheField name="([^"]*)"', cache)
    shared = {n: shared_values(cache, n) for n in names}
    shared = {n: v for n, v in shared.items() if v}
    items: dict[str, list[Item]] = {}
    fields_xml = re.findall(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", table, re.S)
    for k, element in enumerate(fields_xml):
        found = re.findall(r'<item x="(\d+)"( h="1")?', element)
        if found and 'axis="' in element:
            items[names[k]] = [
                Item(shared[names[k]][int(x)], False, int(x), bool(h)) for x, h in found
            ]

    def axis(tag: str) -> list[str]:
        m = re.search(rf"<{tag}\b[^>]*>(.*?)</{tag}>", table, re.S)
        xs = [int(x) for x in re.findall(r'<field x="(-?\d+)"', m[1])] if m else []
        return [names[x] for x in xs if x >= 0]

    rows, columns = axis("rowFields"), axis("colFields")
    data = [names[int(f)] for f in re.findall(r'<dataField [^>]*?fld="(\d+)"', table)]
    fields: dict[str, Field] = {}
    bases = set()
    blocks = re.findall(r'<cacheField name="([^"]*)"[^>]*>(.*?)</cacheField>', cache, re.S)
    for name, block in blocks:  # Excel for Windows' months grouping: a field of its own
        m = re.search(r'<fieldGroup base="(\d+)"><rangePr groupBy="(\w+)"', block)
        if m and names[int(m[1])] != name:
            fields[name] = Field(grouping=Grouping(names[int(m[1])], m[2]))  # type: ignore[arg-type]
            bases.add(names[int(m[1])])
    for name, given in _filters(case, {*rows, *columns}, bases).items():
        settings = fields.get(name, Field())
        fields[name] = Field(grouping=settings.grouping, filters=tuple(given))
    source: dict[str, list[Any]] = {
        name: [float(v) if isinstance(v, int) else v for v in column]
        for name, column in zip(
            fields_of(CASES[case][0]), zip(*records(case), strict=True), strict=True
        )
    }
    return compute(
        source, rows=rows, columns=columns, values=[(d, "sum") for d in data], items=items,
        shared_items=shared, fields=fields, platform=platform, now=_refresh_day(platform),
    )  # fmt: skip


def _excel(case: str, platform: str) -> dict[str, Any]:
    """Excel's row and column lines, each field's items (value text, flags) and cells."""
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


def _text(value: object) -> object:
    """A value as the capture's rows spell a shared item (``v``)."""
    if isinstance(value, dt.datetime):
        return value.isoformat()
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else repr(value)
    return value


def _column(k: int) -> str:
    return chr(ord("A") + k)


def _cases() -> list[str]:
    from capture.pivot_filter_probe import CASES

    return list(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_field_filters(case: str, platform: str, tmp_path: Path) -> None:
    """Capture pivot_filter: lines, values and every axis field's items after the refresh."""
    excel = _excel(case, platform)
    if not excel["rowItems"]:
        pytest.skip(f"Excel for {platform} did not open the case")
    if case in REFUSED and REFUSED[case] in (None, platform):
        with pytest.raises(UnsupportedError):
            _compute(case, tmp_path, platform)
        return
    result = _compute(case, tmp_path, platform)
    assert _po_ours(result.row_lines) == excel["rowItems"]
    if excel["colItems"] and result.column_lines and result.column_lines[0].members:
        assert _po_ours(result.column_lines) == excel["colItems"]
    labels = next(
        int(r[1:]) for r, v in excel["cells"].items() if v == "Row Labels" and r[0] == "A"
    )
    count = len(result.values) // max(1, len(result.row_lines) * len(result.column_lines))
    for (r, c, d), value in result.values.items():
        where = f"{_column(1 + c * count + d)}{labels + 1 + r}"
        assert excel["cells"].get(where) == value, where
    for name, found in excel["fields"].items():
        if not found or name not in result.items:
            continue
        expected = [(v, f.get("m") == "1", f.get("h") == "1") for v, f in found]
        got = [(_text(i.value), i.missing, i.hidden) for i in result.items[name]]
        assert got == expected, name


def test_kinds_are_the_file_s_types_one_to_one() -> None:
    """``FILE_FILTER_KINDS`` maps ST_PivotFilterType's 66 types but ``unknown``, each to a kind
    of its own; the bottom kinds come from the top ones and ``top10 top="0"``."""
    from xlrecalc._pivot_filters import KINDS

    assert len(FILE_FILTER_KINDS) == 65
    assert len(set(FILE_FILTER_KINDS.values())) == 65
    bottoms = {k.replace("_top_", "_bottom_") for k in FILE_FILTER_KINDS.values() if "_top_" in k}
    assert set(FILE_FILTER_KINDS.values()) | bottoms == KINDS


_SOURCE = {
    "R": ["a", "b", "c", "a"],
    "C": ["x", "y", "x", "y"],
    "D": [
        dt.datetime(2026, 12, 9, 15),
        dt.datetime(2026, 12, 8),
        dt.datetime(2026, 1, 1),
        dt.datetime(2025, 5, 5),
    ],
    "V": [1.0, 2.0, 3.0, 4.0],
}


_NEGATIVE = {**_SOURCE, "V": [1.0, -9.0, 1.0, 1.0]}
_ZEROS = {**_SOURCE, "V": [0.0, 2.0, 3.0, 0.0]}
_MIXED = {**_SOURCE, "D": [*_SOURCE["D"][:3], "x"]}


def _shown(**kwargs: Any) -> list[object]:
    result = compute(_SOURCE, values=[("V", "sum")], order="build", **kwargs)
    return [result.items["R"][line.members[0]].value for line in result.row_lines if line.members]


def test_one_clock_for_date_filters_and_today_in_calculated_fields() -> None:
    now = dt.datetime(2026, 12, 9, 8)
    rows = {"rows": ["R"], "now": now}
    assert _shown(fields={"D": Field(filters=(Filter("date_today"),))}, **rows) == ["a", "b", "c"]
    # D is on no axis: Excel keeps the filter and applies nothing
    assert _shown(rows=["R", "D"], now=now) != []
    on_axis = compute(_SOURCE, rows=["D"], values=[("V", "sum")], order="build", now=now,
                      fields={"D": Field(filters=(Filter("date_today"),))})  # fmt: skip
    assert [line.kind for line in on_axis.row_lines] == ["item", "grand"]
    calc = compute(_SOURCE, rows=["R"], values=[("T", "sum")], order="build", now=now,
                   calculated_fields={"T": "TODAY()"})  # fmt: skip
    assert calc.values[(0, 0, 0)] == 46365.0


@pytest.mark.parametrize(
    ("fields", "kwargs"),
    [
        ({"C": [Filter("value_greater_than", 1, data_field=0)]}, {"columns": ["C"]}),
        ({"C": [Filter("label_equals", "x")]}, {"pages": {"C": None}}),
        ({"R": [Filter("value_top_percent", 50, data_field=0)]}, {"source": _NEGATIVE}),
        ({"R": [Filter("value_top_sum", 2, data_field=0)]}, {"source": _ZEROS}),
        ({"D": [Filter("label_contains", "2")]}, {"rows": ["R", "D"], "source": _MIXED}),
    ],
)  # fmt: skip
def test_shapes_no_capture_settles_are_refused(fields: dict, kwargs: dict) -> None:
    source = kwargs.pop("source", _SOURCE)
    rows = kwargs.pop("rows", ["R"])
    given = {k: Field(filters=tuple(v)) for k, v in fields.items()}
    with pytest.raises(UnsupportedError):
        compute(source, rows=rows, values=[("V", "sum")], order="build", fields=given, **kwargs)


@pytest.mark.parametrize(
    "rule",
    [
        Filter("no_such_kind", 1),  # type: ignore[arg-type]
        Filter("label_between", "a"),
        Filter("value_greater_than", 1),
        Filter("value_top_items", 1.5, data_field=0),
        Filter("value_top_percent", 101, data_field=0),
        Filter("date_equals", "2026-12-09"),
    ],
)
def test_filters_without_the_values_their_kind_takes_are_errors(rule: Filter) -> None:
    field = "D" if rule.kind.startswith("date") else "R"
    with pytest.raises(ValueError, match="filter"):
        compute(_SOURCE, rows=["R", "D"] if field == "D" else ["R"], values=[("V", "sum")],
                order="build", fields={field: Field(filters=(rule,))})  # fmt: skip


def test_the_mac_refuses_a_comparison_two_symbols_decide() -> None:
    source = {"R": ["#a", "a", "~b"], "V": [1.0, 2.0, 3.0]}

    def shown(criterion: str, platform: str) -> list[object]:
        rule = Filter("label_greater_than", criterion)
        result = compute(source, rows=["R"], values=[("V", "sum")], order="build",
                         platform=platform, fields={"R": Field(filters=(rule,))})  # fmt: skip
        return [
            result.items["R"][line.members[0]].value for line in result.row_lines if line.members
        ]

    assert shown("_a", "windows") == ["~b", "a"]  # ~ after _ in Windows' order
    assert shown("b", "mac") == []  # a letter decides
    with pytest.raises(UnsupportedError):
        shown("_a", "mac")


def test_value_filters_on_two_fields_apply_in_the_order_of_fields() -> None:
    """As capture pivot_filter's e_default and e_elem_rev: the order of ``fields`` decides."""
    source = {
        "O": ["X", "X", "X", "Y", "Y", "Y"],
        "R": ["a", "b", "c", "d", "e", "f"],
        "V": [70.0, 50.0, 5.0, 60.0, 45.0, 25.0],
    }
    outer = Field(filters=(Filter("value_top_items", 1, data_field=0),))
    inner = Field(filters=(Filter("value_top_items", 2, data_field=0),))

    def shown(fields: dict[str, Field]) -> list[tuple[object, ...]]:
        result = compute(source, rows=["O", "R"], values=[("V", "sum")], order="build",
                         fields=fields)  # fmt: skip
        return [
            tuple(result.items[f][m].value for f, m in zip(["O", "R"], line.members, strict=True))
            for line in result.row_lines
            if len(line.members) == 2
        ]

    assert shown({"O": outer, "R": inner}) == [("Y", "d"), ("Y", "e")]  # Y 130 against X 125
    assert shown({"R": inner, "O": outer}) == [("X", "a"), ("X", "b")]  # then X 120 against Y 105
