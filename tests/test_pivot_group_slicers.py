"""Slicers and timelines on grouped fields: ``compute`` against capture ``pivot_group_slicers``.

Each case's workbook before the refresh gives ``compute``'s input: the items a slicer leaves out
hidden, on an axis or not, the filters on the fields the file puts them on. On an axis ``compute``
takes hidden items as hidden by hand, so ``_mapped`` tells it what a slicer there still chooses, as
a caller does. Excel's refreshed copy gives every line, value and field item.
"""

from __future__ import annotations

import ast
import dataclasses
import datetime as dt
from pathlib import Path
from typing import Any

import pytest
from capture.pivot_group_slicers_probe import CASES

from tests import test_pivot_citem as citem
from tests.test_pivot_group_filters import filters_in
from xlrecalc import UnsupportedError
from xlrecalc.pivot import CalculatedItem, Field, Grouping, Item, PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_group_slicers.tsv",
    "mac": CAPTURES / "pivot_group_slicers_mac.tsv",
}


def _cases() -> list[str]:
    return list(CASES)


def _mapped(case: str, given: dict[str, Any]) -> dict[str, Any]:
    """``compute``'s arguments with the choice of each slicer on an axis over the new records.

    A slicer chooses no item without a record: with none of its items left it shows them all.
    """
    from capture.pivot_group_slicers_probe import BASES, field_name

    base = CASES[case][0]
    axes = {*given["rows"], *given["columns"], *given["pages"]}
    items = dict(given["items"])
    for name in (field_name(base, f) for f in BASES[base][3]):
        if name not in axes or not any(i.hidden for i in items[name]):
            continue
        grouping = given["fields"].get(name, Field()).grouping
        if grouping is not None and grouping.by == "discrete":
            continue  # a group by hand stays, with or without records
        now = given["source"].get(name)
        if grouping is not None:  # its groups over the new records
            alone = {"fields": {name: Field(grouping=grouping)}, "platform": given["platform"]}
            column = {grouping.base: given["source"][grouping.base]}
            held = compute(column, rows=[], values=[(grouping.base, "count")], **alone)
            now = held.groups[name].items if name in held.groups else ()
        left = {i.value for i in items[name] if not i.hidden and i.value in now}
        items[name] = [
            dataclasses.replace(i, hidden=bool(left) and i.value not in left) for i in items[name]
        ]
    return {**given, "items": items}


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_group_slicers_probe import FIELDS, case_file, records

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    columns: Any = zip(*records(case), strict=True)
    source = {name: list(column) for name, column in zip(FIELDS, columns, strict=True)}
    with pytest.MonkeyPatch.context() as patch:
        patch.setattr(
            citem,
            "compute",
            lambda src, **given: _computed(_mapped(case, {"source": src, **given})),
        )
        return citem.compute_file(path, source, filters_in(path), platform=platform)


def _computed(given: dict[str, Any]) -> PivotResult:
    return compute(given.pop("source"), **given)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_slicers_on_grouped_fields(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    lines, cells, fields = citem._excel(case, platform)
    if result.ungrouped:  # its field's items are given where some are hidden (``compute``)
        assert case in ("p_text", "n_text", "p_text_date")
        fields = {name: found for name, found in fields.items() if name in result.items}
    citem.compare(result, n, columns, lines, cells, fields)


def test_the_second_refresh_changes_nothing() -> None:
    for platform in FILES:
        rows = [r.split("\t") for r in citem._body(FILES[platform])]
        again = {r[0]: ast.literal_eval(r[4]) for r in rows if r[1] == "again"}
        assert again == dict.fromkeys(_cases(), "same")


D = dt.datetime
SOURCE: dict[str, list[Any]] = {
    "Region": ["East", "West", "East", "West"],
    "Item": ["ant", "ant", "bee", "cat"],
    "Date": [D(2024, 1, 5), D(2024, 3, 9), D(2025, 1, 5), D(2025, 3, 9)],
    "Amount": [1.0, 2.0, 4.0, 8.0],
}


def _total(**given: Any) -> object:
    result = compute(SOURCE, rows=["Region"], values=[("Amount", "sum")], **given)
    return result.values[(len(result.row_lines) - 1, 0, 0)]


def _chosen(values: list[Any], *shown: object) -> list[Item]:
    return [Item(v, False, k, v not in shown) for k, v in enumerate(values)]


def test_groups_chosen_off_the_table_need_their_grouping() -> None:
    """A choice ``compute`` cannot apply is refused, never ignored."""
    years = {"Years": _chosen(["2024", "2025"], "2024")}
    grouped = {"Years": Field(grouping=Grouping("Date", "years"))}
    assert _total() == 15.0
    assert _total(items=years, fields=grouped) == 3.0
    with pytest.raises(UnsupportedError, match="items of 'Years'"):
        _total(items=years)
    with pytest.raises(UnsupportedError, match="items of 'Reigon'"):
        _total(items={"Reigon": _chosen(["East", "West"], "East")})


def test_groups_off_the_table_are_given_without_items() -> None:
    """A pivot table's cache holds the groups of every grouped field."""
    fields = {"Years": Field(grouping=Grouping("Date", "years"))}
    result = compute(SOURCE, rows=["Region"], values=[("Amount", "sum")], fields=fields)
    assert result.groups["Years"].items == ("<1/5/2024", "2024", "2025", ">3/10/2025")
    assert "Years" not in result.items


def test_hidden_groups_of_a_field_with_calculated_items_are_refused() -> None:
    hand = Field(
        grouping=Grouping(
            "Item", "discrete", discrete=(0, 0, 1, 2), items=("Group1", "cat", "Both")
        )
    )
    kept = _chosen(["ant", "bee", "cat", "Both"], "ant", "bee", "cat", "Both")
    with pytest.raises(UnsupportedError, match="'Item2' hidden on no axis"):
        compute(
            SOURCE, rows=["Item"], values=[("Amount", "sum")], fields={"Item2": hand},
            items={"Item": kept, "Item2": _chosen(["Group1", "cat", "Both"], "cat", "Both")},
            shared_items={"Item": ["ant", "bee", "cat", "Both"]},
            calculated_items=[CalculatedItem("Item", "Both", "=ant+bee")],
        )  # fmt: skip
