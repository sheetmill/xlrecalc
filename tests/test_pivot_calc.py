"""Calculated fields: ``compute`` against capture ``pivot_calc``, on both platforms.

Each case's workbook before the refresh (``capture.pivot_calc_probe.case_file``) gives
``compute``'s input; Excel's refreshed copy gives every line and every value cell, compared bit
for bit.
"""

from __future__ import annotations

import ast
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import pytest

from tests.test_pivot import _po_ours, _po_split
from xlrecalc import ErrorValue
from xlrecalc.pivot import (
    ALL_ITEMS,
    FILE_DATA_FUNCTIONS,
    FILE_SHOW_AS,
    FILE_SUBTOTALS,
    DataField,
    Field,
    Item,
    PivotResult,
    compute,
)

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_calc.tsv",
    "mac": CAPTURES / "pivot_calc_mac.tsv",
}
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def _body(path: Path) -> list[str]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line for line in lines if line and not line.startswith("#")]


def test_pivot_calc_is_the_same_on_both_platforms() -> None:
    assert _body(FILES["windows"]) == _body(FILES["mac"])


def _typed(x: ET.Element) -> object:
    tag, v = x.tag.split("}")[1], x.get("v") or ""
    if tag == "n":
        return float(v)
    if tag == "b":
        return v == "1"
    if tag == "e":
        return ErrorValue(v)
    return None if tag == "m" else v


def _value(v: object) -> object:
    if isinstance(v, str) and v.startswith("#"):
        return ErrorValue(v)
    if isinstance(v, bool) or v is None or isinstance(v, str):
        return v
    return float(v)  # type: ignore[arg-type]


def _compute(case: str, tmp: Path) -> tuple[PivotResult, int]:
    """``compute`` over the case's workbook before the refresh; the number of data fields."""
    from capture.pivot_calc_probe import case_file, source

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    with zipfile.ZipFile(path) as z:
        cache = ET.fromstring(z.read("xl/pivotCache/pivotCacheDefinition1.xml"))
        table = ET.fromstring(z.read("xl/pivotTables/pivotTable1.xml"))
    names, formulas, shared = [], {}, {}
    for f in cache.iterfind(".//m:cacheField", _NS):
        name = f.get("name") or ""
        names.append(name)
        if f.get("formula") is not None:
            formulas[name] = f.get("formula") or ""
        values = [_typed(x) for x in f.iterfind("m:sharedItems/*", _NS)]
        if values:
            shared[name] = values
    items: dict[str, list[Item]] = {}
    fields: dict[str, Field] = {}
    for k, pf in enumerate(table.iterfind("m:pivotFields/m:pivotField", _NS)):
        xs = [i for i in pf.iterfind("m:items/m:item", _NS) if i.get("x") is not None]
        if xs:
            items[names[k]] = [
                Item(shared[names[k]][int(i.get("x") or 0)], False, int(i.get("x") or 0),
                     i.get("h") == "1")
                for i in xs
            ]  # fmt: skip
        functions = tuple(
            FILE_SUBTOTALS[a[: -len("Subtotal")]]
            for a in pf.attrib
            if a.endswith("Subtotal") and a != "defaultSubtotal" and pf.get(a) == "1"
        )
        if functions:
            fields[names[k]] = Field(subtotals=functions)

    def axis(tag: str) -> list[str]:
        xs = [int(f.get("x") or 0) for f in table.iterfind(f"m:{tag}/m:field", _NS)]
        return [names[x] for x in xs if x >= 0]

    pages = {
        names[int(p.get("fld") or 0)]: (None if p.get("item") is None else int(p.get("item") or 0))
        for p in table.iterfind("m:pageFields/m:pageField", _NS)
    }
    data = []
    for d in table.iterfind("m:dataFields/m:dataField", _NS):
        form = FILE_SHOW_AS[d.get("showDataAs") or "normal"]
        base = names[int(d.get("baseField") or 0)]
        item = int(d.get("baseItem") or 0) if form == "percent_of" else None
        function = FILE_DATA_FUNCTIONS[d.get("subtotal") or "sum"]
        data.append(DataField(names[int(d.get("fld") or 0)], function, form, base, item))  # type: ignore[arg-type]
    src = {name: [_value(v) for v in column] for name, column in source(case).items()}
    result = compute(
        src, rows=axis("rowFields"), columns=axis("colFields"), values=data, items=items,
        shared_items=shared, fields=fields, pages=pages, calculated_fields=formulas,
    )  # fmt: skip
    return result, len(data)


def _excel(case: str, platform: str) -> tuple[dict[str, list[Any]], dict[tuple[int, int], object]]:
    """Excel's row and column items (type, members, data field) and the cells of a case."""
    lines: dict[str, list[Any]] = {"rowItems": [], "colItems": []}
    cells: dict[tuple[int, int], object] = {}
    previous: tuple[int, ...] = ()
    for row in _body(FILES[platform]):
        name, kind, where, attrs, value = row.split("\t")
        if name != case:
            continue
        if kind == "cell":
            m = re.fullmatch(r"([A-Z]+)(\d+)", where)
            assert m is not None
            column = 0
            for ch in m[1]:
                column = column * 26 + ord(ch) - 64
            cells[(int(m[2]), column)] = ast.literal_eval(value)
        elif kind in lines:
            at = json.loads(attrs)
            xs = tuple(ALL_ITEMS if x == 1048832 else x for x in ast.literal_eval(value))
            members = (*previous[: int(at.get("r", 0))], *xs)
            previous = members
            line_kind = at.get("t", "data")
            members = () if line_kind == "grand" else members
            lines[kind].append((line_kind, members, int(at.get("i", 0))))
    return lines, cells


def _cases() -> list[str]:
    from capture.pivot_calc_probe import CASES

    return list(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_calculated_fields(case: str, platform: str, tmp_path: Path) -> None:
    """Capture pivot_calc: every line and every value of a pivot with calculated fields."""
    from capture.pivot_calc_probe import BASES, CASES

    result, n = _compute(case, tmp_path)
    lines, cells = _excel(case, platform)
    columns_of = BASES[CASES[case][0]].get("columns", [])
    at = len(columns_of) if n > 1 else None  # Σ Values last on the columns
    rows = _po_split(lines["rowItems"], None)
    columns = _po_split(lines["colItems"], at)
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
            value = result.values[(r, c, d)]
            got = str(value) if isinstance(value, ErrorValue) else value
            assert got == cells.get((first_row + y, first_column + x)), (y, x, r, c, d)


def test_a_formula_with_or_without_its_equals_sign() -> None:
    source = {"R": ["a", "a", "b"], "P": [2.0, 3.0, 4.0], "Q": [5.0, 1.0, 2.0]}
    for formula in ("P*Q", "=P*Q", "=p * q"):
        result = compute(source, rows=["R"], values=[("PQ", "sum")], items={},
                         calculated_fields={"PQ": formula}, order="build")  # fmt: skip
        assert [result.values[(r, 0, 0)] for r in range(3)] == [
            30.0,
            8.0,
            72.0,
        ]  # (2+3)*(5+1), 4*2, 9*8


def test_calculated_fields_naming_each_other_in_a_cycle_are_refused() -> None:
    from xlrecalc import UnsupportedError

    source = {"R": ["a"], "P": [2.0]}
    with pytest.raises(UnsupportedError):
        compute(source, rows=["R"], values=[("A", "sum")], order="build",
                calculated_fields={"A": "B*2", "B": "A+P"})  # fmt: skip
