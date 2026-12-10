"""Calculated items: ``compute`` against capture ``pivot_citem``, on both platforms.

Each case's workbook before the refresh (``capture.pivot_citem_probe.case_file``) gives
``compute``'s input; Excel's refreshed copy gives every line, every value cell and each field's
items, compared bit for bit. A case Excel refuses to refresh, ``compute`` refuses.
"""

from __future__ import annotations

import ast
import dataclasses
import datetime as dt
import functools
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Mapping, Sequence
from pathlib import Path
from typing import Any

import pytest
from xlformat import builtin_format

from tests.test_pivot import _po_split
from tests.test_pivot_discrete import _ours as _po_ours
from xlrecalc import ErrorValue, UnsupportedError
from xlrecalc.pivot import (
    ALL_ITEMS,
    FILE_DATA_FUNCTIONS,
    FILE_SHOW_AS,
    FILE_SUBTOTALS,
    CalculatedItem,
    DataField,
    Field,
    Filter,
    Grouping,
    Item,
    PivotResult,
    compute,
)

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_citem.tsv",
    "mac": CAPTURES / "pivot_citem_mac.tsv",
}
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
_ITEMED = {"percent_of", "difference_from", "percent_difference_from"}


def _body(path: Path) -> list[str]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line for line in lines if line and not line.startswith("#")]


def test_pivot_citem_is_the_same_on_both_platforms() -> None:
    assert _body(FILES["windows"]) == _body(FILES["mac"])


def _typed(x: ET.Element) -> object:
    tag, v = x.tag.split("}")[1], x.get("v") or ""
    if tag == "n":
        return float(v)
    if tag == "b":
        return v == "1"
    if tag == "e":
        return ErrorValue(v)
    if tag == "d":
        return dt.datetime.fromisoformat(v)
    return None if tag == "m" else v


def _value(v: object) -> object:
    if isinstance(v, str) and v.startswith("#"):
        return ErrorValue(v)
    if isinstance(v, bool) or v is None or isinstance(v, str | dt.datetime):
        return v
    return float(v)  # type: ignore[arg-type]


def _compute(case: str, tmp: Path) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh; data fields; column fields."""
    from capture.pivot_citem_probe import case_file, source

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    return compute_file(path, source(case))


def compute_file(
    path: Path,
    source: Mapping[str, Sequence[object]],
    filters: Mapping[str, tuple[Filter, ...]] | None = None,
    subtotals: Mapping[str, tuple[str, ...]] | None = None,
    values_at: tuple[str, int] | None = None,
    **kwargs: Any,
) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over a workbook's pivot table as it stands, with ``filters`` by field, and
    ``subtotals`` by function and the values field's axis and place where given.

    Gives the result, how many data fields there are, and the column fields (``"rows"`` first
    where the values field is on the rows).
    """
    with zipfile.ZipFile(path) as z:
        cache = ET.fromstring(z.read("xl/pivotCache/pivotCacheDefinition1.xml"))
        table = ET.fromstring(z.read("xl/pivotTables/pivotTable1.xml"))
        styles = ET.fromstring(z.read("xl/styles.xml"))
    formats = {
        str(n): builtin_format(n, platform=kwargs.get("platform", "windows"))
        for n in (2, 3, 4, 7, 9, 10, 11, 12, 14, 15, 20, 22, 44, 49)
    } | {f.get("numFmtId"): f.get("formatCode") for f in styles.iterfind(".//m:numFmt", _NS)}
    names, shared, groups, calculated = [], {}, {}, {}
    ranges: dict[str, tuple[int, Grouping]] = {}
    in_place: dict[str, list[Any]] = {}
    for f in cache.iterfind(".//m:cacheField", _NS):
        names.append(f.get("name") or "")
        values = [_typed(x) for x in f.iterfind("m:sharedItems/*", _NS)]
        if values:
            shared[names[-1]] = values
        if f.get("formula"):  # a calculated field
            calculated[names[-1]] = f.get("formula") or ""
        group = f.find("m:fieldGroup", _NS)
        if group is not None and group.find("m:discretePr", _NS) is not None:
            groups[names[-1]] = (
                int(group.get("base") or 0),
                [int(x.get("v") or 0) for x in group.iterfind("m:discretePr/m:x", _NS)],
                [_typed(x) for x in group.iterfind("m:groupItems/*", _NS)],
            )
        ranged = None if group is None else group.find("m:rangePr", _NS)
        if group is not None and ranged is not None:  # by periods or ranges of numbers
            own, a = len(names) - 1, ranged.attrib
            base, by = int(group.get("base") or own), a.get("groupBy", "range")
            ends: list[Any] = [a.get("startDate"), a.get("endDate")]
            ends = [e and dt.datetime.fromisoformat(e) for e in ends]
            if by == "range":
                ends = [float(a.get("startNum") or 0), float(a.get("endNum") or 0)]
            start, end = (
                None if a.get(auto) != "0" else e
                for auto, e in zip(("autoStart", "autoEnd"), ends, strict=True)
            )
            step = float(a.get("groupInterval", 1))
            ranges[names[-1]] = (base, Grouping("", by, start, end, step))  # type: ignore[arg-type]
            if base == own and any(isinstance(v, dt.datetime) for v in values):
                in_place[names[-1]] = values  # dates: their kinds tell whether the groups stay
            shared[names[-1]] = [_typed(x) for x in group.iterfind("m:groupItems/*", _NS)]
    citems = []
    for c in cache.iterfind(".//m:calculatedItem", _NS):
        ref = c.find(".//m:reference", _NS)
        assert ref is not None
        field = names[int(ref.get("field") or 0)]
        x = int(ref.find("m:x", _NS).get("v") or 0)  # type: ignore[union-attr]
        citems.append(CalculatedItem(field, str(shared[field][x]), c.get("formula") or ""))
    items: dict[str, list[Item]] = {}
    fields: dict[str, Field] = {
        name: Field(grouping=Grouping(names[base], "discrete", discrete=xs, items=texts))
        for name, (base, xs, texts) in groups.items()
    }
    for name, (base, grouping) in ranges.items():
        fields[name] = Field(grouping=dataclasses.replace(grouping, base=names[base]))
    for k, pf in enumerate(table.iterfind("m:pivotFields/m:pivotField", _NS)):
        xs = [i for i in pf.iterfind("m:items/m:item", _NS) if i.get("x") is not None]
        values = groups[names[k]][2] if names[k] in groups else shared.get(names[k], [])
        if xs:
            items[names[k]] = [
                Item(values[int(i.get("x") or 0)], False, int(i.get("x") or 0),
                     i.get("h") == "1", i.get("sd") != "0", i.get("n"))
                for i in xs
            ]  # fmt: skip
        own = fields.get(names[k], Field())
        if code := formats.get(pf.get("numFmtId") or "0"):
            own = dataclasses.replace(own, number_format=code)
            fields[names[k]] = own
        by_function = tuple(
            FILE_SUBTOTALS[a.removesuffix("Subtotal")]
            for a, v in pf.attrib.items()
            if a.endswith("Subtotal") and a != "defaultSubtotal" and v == "1"
        )
        if by_function:
            fields[names[k]] = dataclasses.replace(own, subtotals=by_function)
        if pf.get("axis") and pf.get("showAll") != "0":  # Show items with no data
            fields[names[k]] = dataclasses.replace(own, show_items_with_no_data=True)
        if pf.get("includeNewItemsInFilter") == "1":
            own = fields[names[k]] = dataclasses.replace(
                fields.get(names[k], Field()), include_new_items=True
            )
        if pf.get("sortType"):
            measure = pf.find(".//m:reference[@field='4294967294']/m:x", _NS)
            by = None if measure is None else int(measure.get("v") or 0)  # the data field
            at = {
                names[int(r.get("field") or 0)]: int(r.find("m:x", _NS).get("v") or 0)  # type: ignore[union-attr]
                for r in pf.iterfind(".//m:reference", _NS)
                if r.get("field") != "4294967294"
            }
            fields[names[k]] = dataclasses.replace(
                own, sort=pf.get("sortType"), sort_by=by, sort_at=at or None,  # type: ignore[arg-type]
            )  # fmt: skip

    shared |= in_place

    def axis(tag: str) -> list[str]:
        xs = [int(f.get("x") or 0) for f in table.iterfind(f"m:{tag}/m:field", _NS)]
        return [names[x] for x in xs if x >= 0]

    pages = {
        names[int(p.get("fld") or 0)]: (None if p.get("item") is None else int(p.get("item") or 0))
        for p in table.iterfind("m:pageFields/m:pageField", _NS)
    }
    data = []
    for d in table.iterfind("m:dataFields/m:dataField", _NS):
        x14 = d.find(".//{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}dataField")
        form = FILE_SHOW_AS[
            (x14.get("pivotShowAs") if x14 is not None else None) or d.get("showDataAs") or "normal"
        ]
        base = names[int(d.get("baseField") or 0)] if form != "no_calculation" else None
        item = int(d.get("baseItem") or 0) if form in _ITEMED else None
        function = FILE_DATA_FUNCTIONS[d.get("subtotal") or "sum"]
        data.append(DataField(names[int(d.get("fld") or 0)], function, form, base, item))  # type: ignore[arg-type]
    src = {name: [_value(v) for v in column] for name, column in source.items()}
    for name, given in (filters or {}).items():  # in the file's order, which value filters take
        fields[name] = dataclasses.replace(fields.pop(name, Field()), filters=given)
    for name, functions in (subtotals or {}).items():
        fields[name] = dataclasses.replace(fields.get(name, Field()), subtotals=functions)
    on = "rows" if table.get("dataOnRows") == "1" else "columns"
    if values_at is not None:
        on, kwargs["values_position"] = values_at
    result = compute(
        src, rows=axis("rowFields"), columns=axis("colFields"), values=data, items=items,
        shared_items=shared, fields=fields, pages=pages, calculated_items=citems, values_axis=on,
        calculated_fields=calculated, **kwargs,
    )  # fmt: skip
    return result, len(data), axis("colFields") if on == "columns" else ["rows", *axis("rowFields")]


def _excel(case: str, platform: str) -> tuple[dict[str, list[Any]], dict[tuple[int, int], object],
                                              dict[str, list[Any]]]:  # fmt: skip
    """Excel's row and column items, the cells and each field's items of a case."""
    lines: dict[str, list[Any]] = {"rowItems": [], "colItems": []}
    cells: dict[tuple[int, int], object] = {}
    fields: dict[str, list[Any]] = {}
    previous: tuple[int, ...] = ()
    for row in _body(FILES[platform]):
        name, kind, where, attrs, value = row.split("\t")
        if name != case:
            continue
        if kind == "cell":
            m = re.fullmatch(r"([A-Z]+)(\d+)", where)
            assert m is not None
            column = functools.reduce(lambda n, c: 26 * n + ord(c) - 64, m[1], 0)
            cells[(int(m[2]), column)] = ast.literal_eval(value)
        elif kind == "field":
            fields[where] = [i for i in ast.literal_eval(value) if "t" not in i[1]]
        elif kind in lines:
            at = json.loads(attrs)
            xs = tuple(ALL_ITEMS if x == 1048832 else x for x in ast.literal_eval(value))
            members = (*previous[: int(at.get("r", 0))], *xs)
            previous = members
            line_kind = at.get("t", "data")
            members = () if line_kind == "grand" else members
            lines[kind].append((line_kind, members, int(at.get("i", 0))))
    return lines, cells, fields


def _text(value: object) -> object:
    if isinstance(value, bool):
        return str(int(value))
    if isinstance(value, ErrorValue):
        return str(value)
    if isinstance(value, dt.datetime):
        return value.isoformat()
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else repr(value)
    return value


def _shortest(text: object) -> object:
    """An item's text in the file, a number of 17 digits in its shortest form."""
    if isinstance(text, str) and re.fullmatch(r"-?\d+\.\d{12,}", text):
        return repr(float(text))
    return text


def compare(
    result: PivotResult,
    n: int,
    columns_of: list[str],
    lines: dict[str, list[Any]],
    cells: dict[tuple[int, int], object],
    fields: dict[str, list[Any]],
) -> None:
    """Every line, value and field item Excel shows against ``compute``'s."""
    on_rows = columns_of[:1] == ["rows"]
    at = len(columns_of) - 1 if on_rows else len(columns_of) if n > 1 else None  # Σ Values last
    rows = _po_split(lines["rowItems"], at if on_rows else None)
    columns = _po_split(lines["colItems"], None if on_rows else at)
    columns_of = [] if on_rows else columns_of
    ours = {"rows": _po_ours(result.row_lines), "columns": _po_ours(result.column_lines)}
    assert ours["rows"] == list(dict.fromkeys((k, m) for k, m, _ in rows))
    if columns_of:
        assert ours["columns"] == list(dict.fromkeys((k, m) for k, m, _ in columns))
    first_row = max(r for r, _ in cells) - len(rows) + 1
    first_column = max(c for _, c in cells) - len(columns) + 1
    for y, (kind, m, _) in enumerate(rows):
        r = ours["rows"].index((kind, m))
        for x, (ckind, cm, d) in enumerate(columns):
            c = ours["columns"].index((ckind, cm)) if columns_of else 0
            d = rows[y][2] if on_rows else d
            if d < 0:  # a label line above the values field's lines
                continue
            value = result.values[(r, c, d)]
            got = str(value) if isinstance(value, ErrorValue) else value
            assert got == cells.get((first_row + y, first_column + x)), (y, x, r, c, d)
    for name, found in fields.items():
        if found:
            expected = [(_shortest(v), f.get("m") == "1", f.get("h") == "1") for v, f in found]
            got_items = [(_text(i.value), i.missing, i.hidden) for i in result.items[name]]
            assert got_items == expected, name


def _cases() -> list[str]:
    from capture.pivot_citem_probe import CASES

    return list(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_calculated_items(case: str, platform: str, tmp_path: Path) -> None:
    """Capture pivot_citem: every line, value and field item of a pivot with calculated items."""
    from capture.pivot_citem_probe import REFUSED

    if case in REFUSED:
        assert any(r.split("\t")[:2] == [case, "refused"] for r in _body(FILES[platform]))
        with pytest.raises(UnsupportedError):
            _compute(case, tmp_path)
        return
    result, n, columns_of = _compute(case, tmp_path)
    found = _excel(case, platform)
    compare(result, n, columns_of, *found)
    if case == "z_offaxis":  # a field on no axis, no slicer's or grouping's: Excel drops its items
        assert found[2]["Item"] == []


@pytest.mark.parametrize(
    ("data", "fields", "calculated_fields"),
    [
        ([("Q", "sum")], {"R": Field(subtotals=("sum",))}, {}),
        ([("Q", "sum"), ("Q", "count")], {}, {}),
    ],
)
def test_what_no_capture_settles_beside_calculated_items_is_refused(
    data: list[tuple[str, str]], fields: dict[str, Field], calculated_fields: dict[str, str]
) -> None:
    source = {"R": ["a", "b"], "I": ["x", "y"], "Q": [1.0, 2.0]}
    with pytest.raises(UnsupportedError):
        compute(
            source, rows=["R", "I"], values=data, fields=fields,
            items={"R": [Item("a", shared=0), Item("b", shared=1), Item("ab", shared=2)]},
            shared_items={"R": ["a", "b", "ab"]}, calculated_fields=calculated_fields,
            calculated_items=[CalculatedItem("R", "ab", "R[a]+R[b]")],
        )  # fmt: skip
