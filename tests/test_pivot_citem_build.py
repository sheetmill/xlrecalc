"""Calculated items in a build: ``compute`` against capture ``pivot_citem_build``.

Excel adds a calculated item to a table that exists, so ``compute(order="build")`` gives what a
build and then adding each item in turn do; ``compute`` as a refresh of the result changes nothing.
"""

from __future__ import annotations

import ast
from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from xlrecalc.pivot import CalculatedItem, DataField, Field, PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_citem_build.tsv",
    "mac": CAPTURES / "pivot_citem_build_mac.tsv",
}


def computed(case: str, platform: str) -> tuple[PivotResult, PivotResult, int, list[str]]:
    """The build, the refresh of what it gives, how many data fields, and the column fields."""
    from capture.pivot_calc_probe import FIELDS, RECORDS
    from capture.pivot_citem_build_probe import BASES, CASES

    base, added = CASES[case]
    spec, settings = BASES[base]
    source = {
        f: [citem._value(v) for v in c]
        for f, c in zip(FIELDS, zip(*RECORDS, strict=True), strict=True)
    }
    fields = {}
    for setting in settings:
        sort: dict[str, str] = setting["auto_sort"]  # type: ignore[assignment]
        by = 0 if sort["by"] == "Sum of Qty" else None
        fields[str(setting["field"])] = Field(sort=sort["order"], sort_by=by)  # type: ignore[arg-type]
    values: Any = spec.get("values", [{"field": "Qty", "function": "sum"}])
    columns: Any = spec.get("columns", [])
    given: dict[str, Any] = {
        "rows": spec["rows"], "columns": columns, "fields": fields, "platform": platform,
        "values": [DataField(v["field"], v["function"]) for v in values],
        "pages": dict.fromkeys(spec.get("filters", [])),  # type: ignore[call-overload]
    }  # fmt: skip
    items = [CalculatedItem(field, name, formula) for _, field, name, formula in added]
    built = compute(source, order="build", calculated_items=items, **given)
    again = compute(
        source, items=built.items, shared_items=built.shared_items,
        calculated_items=built.calculated_items, **given,
    )  # fmt: skip
    return built, again, len(values), list(columns)


def _cases() -> list[str]:
    from capture.pivot_citem_build_probe import CASES

    return list(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_a_build_with_calculated_items(
    case: str, platform: str, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(citem, "FILES", FILES)
    built, again, n, columns = computed(case, platform)
    citem.compare(built, n, columns, *citem._excel(case, platform))
    rows = [r.split("\t") for r in citem._body(FILES[platform]) if r.startswith(f"{case}\t")]
    stored = [ast.literal_eval(r[4]) for r in rows if r[1] == "formula"]
    assert [i.formula for i in built.calculated_items] == stored
    assert [r[4] for r in rows if r[1] == "again"] == ["'same'"]
    assert (again.items, again.row_lines, again.column_lines, again.values) == (
        built.items, built.row_lines, built.column_lines, built.values,
    )  # fmt: skip
