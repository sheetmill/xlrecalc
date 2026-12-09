"""Items by kind and name: ``compute`` against capture ``pivot_keys``, on both platforms.

Each case's workbook before the refresh gives ``compute``'s input; Excel's refreshed copy gives
the lines, the values, the items, the shared items and each calculated item's formula. A
formula Excel does not open, ``compute`` refuses.
"""

from __future__ import annotations

import ast
import datetime as dt
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

import pytest

from tests.test_pivot_discrete import _ours as _po_ours
from xlrecalc import ErrorValue, UnsupportedError
from xlrecalc.pivot import CalculatedItem, Field, Filter, Item, PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_keys.tsv",
    "mac": CAPTURES / "pivot_keys_mac.tsv",
}
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REFUSED = {"c_up", "c_down"}  # names of two custom lists: in no order of their own


def _body(path: Path) -> list[str]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line for line in lines if line and not line.startswith("#")]


def test_pivot_keys_is_the_same_on_both_platforms() -> None:
    assert _body(FILES["windows"]) == _body(FILES["mac"])


def _typed(tag: str, v: str | None) -> Any:
    """A shared item as ``compute`` takes it."""
    if tag == "m" or v is None:
        return None
    if tag == "n":
        return float(v)
    if tag == "b":
        return v == "1"
    if tag == "e":
        return ErrorValue(v)
    return dt.datetime.fromisoformat(v) if tag == "d" else v


def _value(v: Any) -> Any:
    from capture.pivot_keys_probe import Error

    if isinstance(v, Error):
        return ErrorValue(str(v))
    return float(v) if isinstance(v, int) and not isinstance(v, bool) else v


def _pivot(path: Path) -> dict[str, Any]:
    """What ``compute`` needs of a workbook's pivot table."""
    with zipfile.ZipFile(path) as z:
        cache = ET.fromstring(z.read("xl/pivotCache/pivotCacheDefinition1.xml"))
        table = ET.fromstring(z.read("xl/pivotTables/pivotTable1.xml"))
    names, shared = [], {}
    for f in cache.iterfind(".//m:cacheField", _NS):
        names.append(f.get("name") or "")
        values = [
            _typed(x.tag.split("}")[1], x.get("v")) for x in f.iterfind("m:sharedItems/*", _NS)
        ]
        if values:
            shared[names[-1]] = values
    citems = []
    for c in cache.iterfind(".//m:calculatedItem", _NS):
        ref = c.find(".//m:reference", _NS)
        assert ref is not None
        field, x = names[int(ref.get("field") or 0)], ref.find("m:x", _NS)
        name = shared[field][int(x.get("v") or 0)]  # type: ignore[union-attr]
        citems.append(CalculatedItem(field, name, c.get("formula") or ""))
    items, sorts = {}, {}
    for k, pf in enumerate(table.iterfind("m:pivotFields/m:pivotField", _NS)):
        xs = [i for i in pf.iterfind("m:items/m:item", _NS) if i.get("x") is not None]
        if xs:
            at = [int(i.get("x") or 0) for i in xs]
            items[names[k]] = [
                Item(shared[names[k]][x], False, x, i.get("h") == "1")
                for x, i in zip(at, xs, strict=True)
            ]
            sorts[names[k]] = pf.get("sortType") or "manual"

    def axis(tag: str) -> list[str]:
        xs = [int(f.get("x") or 0) for f in table.iterfind(f"m:{tag}/m:field", _NS)]
        return [names[x] for x in xs if x >= 0]

    return {
        "rows": axis("rowFields"), "columns": axis("colFields"), "items": items,
        "shared_items": shared, "calculated_items": citems, "sorts": sorts,
        "use_custom_lists_when_sorting": table.get("customListSort") != "0",
    }  # fmt: skip


def _source(fields: tuple[str, ...], records: list[tuple[Any, ...]]) -> dict[str, list[Any]]:
    columns = zip(*records, strict=True)
    return {f: [_value(v) for v in c] for f, c in zip(fields, columns, strict=True)}


def _compute(case: str, tmp: Path, platform: str) -> PivotResult:
    from capture.pivot_keys_probe import CASES, TABLES, case_file, records

    base, changes = CASES[case]
    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    given = _pivot(path)
    filters = tuple(Filter("label_begins_with", c[1]) for c in changes if c[0] == "label")
    fields = {f: Field(sort=sort, filters=filters) for f, sort in given.pop("sorts").items()}
    return compute(
        _source(TABLES[base][0], records(case)), values=[("Qty", "sum")], fields=fields,
        platform=platform, **given,
    )  # fmt: skip


def _cases() -> list[str]:
    from capture.pivot_keys_probe import CASES

    return list(CASES)


def _found(values: Any) -> list[tuple[Any, ...]]:
    """Values with their kinds (1 and TRUE apart)."""
    return [(type(v).__name__, str(v)) for v in values]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_items_by_kind_and_name(case: str, platform: str, tmp_path: Path) -> None:
    rows = [r.split("\t")[1:] for r in _body(FILES[platform]) if r.startswith(f"{case}\t")]
    if rows[0][0] == "error" or case in REFUSED:
        with pytest.raises(UnsupportedError):
            _compute(case, tmp_path, platform)
        return
    result = _compute(case, tmp_path, platform)
    formulas = [ast.literal_eval(r[3]) for r in rows if r[0] == "formula"]
    assert [c.formula for c in result.calculated_items] == formulas
    for _, name, _, value in [r for r in rows if r[0] == "shared"]:
        shared = [_typed(tag, v) for tag, v, _ in ast.literal_eval(value)]
        assert _found(result.shared_items[name]) == _found(shared)
        flags = next(ast.literal_eval(r[3]) for r in rows if r[:2] == ["field", name])
        assert [(i.missing, i.hidden) for i in result.items[name]] == [
            (f.get("m") == "1", f.get("h") == "1") for _, f in flags if "t" not in f
        ]
    lines: dict[str, list[Any]] = {"rowItems": [], "colItems": []}
    for kind, made in lines.items():
        members: tuple[int, ...] = ()
        for r in [r for r in rows if r[0] == kind]:
            at = json.loads(r[2])
            members = (*members[: int(at.get("r", 0))], *ast.literal_eval(r[3]))
            made.append((at.get("t", "data"), () if at.get("t") == "grand" else members))
    assert _po_ours(result.row_lines) == lines["rowItems"]
    if result.column_lines[0].members:
        assert _po_ours(result.column_lines) == lines["colItems"]
    cells = {r[1]: ast.literal_eval(r[3]) for r in rows if r[0] == "cell"}
    top = next(int(k[1:]) for k, v in cells.items() if v == "Row Labels") + 1
    for (r, c, _), value in result.values.items():
        got = str(value) if isinstance(value, ErrorValue) else value
        assert cells.get(f"{'BCDEFG'[c]}{top + r}") == got, (r, c)


_BUILT = (
    "texts", "text_number", "text_bool", "text_error", "text_blank", "number_bool",
    "number_error", "days", "months", "may",
)  # fmt: skip


@pytest.mark.parametrize("base", _BUILT)
def test_a_build_orders_items_as_excel_s_does(base: str) -> None:
    from capture.pivot_keys_probe import TABLES, TEMPLATES

    fields, records, _ = TABLES[base]
    excel = _pivot(TEMPLATES / f"{base}.xlsx")
    built = compute(_source(fields, records), rows=["Key"], values=[("Qty", "sum")], order="build")
    assert _found(i.value for i in built.items["Key"]) == _found(
        i.value for i in excel["items"]["Key"]
    )


def test_names_of_two_lists_are_refused_unless_lists_are_off() -> None:
    source = {"K": ["Mon", "Jan", "Ant"], "V": [1.0, 2.0, 3.0]}
    with pytest.raises(UnsupportedError):
        compute(source, rows=["K"], values=[("V", "sum")], order="build")
    plain = compute(source, rows=["K"], values=[("V", "sum")], order="build",
                    use_custom_lists_when_sorting=False)  # fmt: skip
    assert [i.value for i in plain.items["K"]] == ["Ant", "Jan", "Mon"]


def test_a_position_given_in_the_old_items_follows_a_dropped_one() -> None:
    """A page's chosen item keeps its place's item; a dropped one is refused."""
    source = {"K": [3.0, "e", 1.0], "R": ["x", "x", "x"], "V": [1.0, 2.0, 4.0]}
    old: list[Any] = ["a", 1.0, 3.0]
    given: dict[str, Any] = {
        "rows": ["R"], "values": [("V", "sum")], "shared_items": {"K": old},
        "items": {"K": [Item(v, shared=k) for k, v in enumerate(old)]},
    }  # fmt: skip
    assert compute(source, pages={"K": 2}, **given).values[(0, 0, 0)] == 1.0
    with pytest.raises(UnsupportedError):
        compute(source, pages={"K": 0}, **given)


def test_names_are_written_as_read() -> None:
    from xlrecalc._pivot_citems import spelled

    assert [spelled(n) for n in ("East", "A.B", "x?", "é1", "_x")] == [
        "East",
        "A.B",
        "x?",
        "é1",
        "_x",
    ]
    assert [spelled(n) for n in ("New York", "2024", "O'Brien", "true")] == [
        "'New York'", "'2024'", "'O''Brien'", "'true'",
    ]  # fmt: skip
    assert not re.fullmatch(r"\w+", spelled("a-b"))
