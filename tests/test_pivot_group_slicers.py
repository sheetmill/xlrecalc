"""Slicers and timelines on grouped fields: ``compute`` against capture ``pivot_group_slicers``.

Each case's workbook before the refresh gives ``compute``'s input: the items a slicer leaves out
hidden, on an axis or not, each field with a slicer named as such (``Field.hidden_by_slicer``), the
filters on the fields the file puts them on. Excel's refreshed copy gives every line, value and
field item.
"""

from __future__ import annotations

import ast
import dataclasses
import datetime as dt
from pathlib import Path
from typing import Any

import pytest
from capture.pivot_group_slicers_probe import CASES, HIDDEN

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


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh, as the file has it."""
    from capture.pivot_group_slicers_probe import BASES, FIELDS, case_file, field_name, records

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    columns: Any = zip(*records(case), strict=True)
    source = {name: list(column) for name, column in zip(FIELDS, columns, strict=True)}
    base = CASES[case][0]

    def told(source: Any, *, fields: dict[str, Field], **given: Any) -> PivotResult:
        """``compute``, told which fields have a slicer; off the table, only those hide items."""
        sliced = {
            name: dataclasses.replace(fields.get(name, Field()), hidden_by_slicer=True)
            for name in (field_name(base, f) for f in BASES[base][3])
        }
        table = {*given["rows"], *given["columns"], *given["pages"], *sliced}
        given["items"] = {
            name: items if name in table else [dataclasses.replace(i, hidden=False) for i in items]
            for name, items in given["items"].items()
        }
        return compute(source, fields={**fields, **sliced}, **given)

    with pytest.MonkeyPatch.context() as patch:
        patch.setattr(citem, "compute", told)
        return citem.compute_file(path, source, filters_in(path), platform=platform)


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
    if case.removesuffix("_new") in HIDDEN:  # Excel keeps the groups hidden there, to no effect
        fields = {name: [(v, {}) for v, _ in found] for name, found in fields.items()}
        fields = {name: found for name, found in fields.items() if name in result.items and found}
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


def test_who_hid_the_items_tells_what_shows_once_all_shown_is_gone() -> None:
    items = {"Item": _chosen(["ant", "dog", "bee", "cat"], "dog")}  # no record of dog
    source = {name: SOURCE[name] for name in ("Item", "Amount")}
    given: Any = {"rows": ["Item"], "values": [("Amount", "sum")], "items": items}
    by_hand = compute(source, **given)
    assert [line.kind for line in by_hand.row_lines] == ["grand"]  # dog stays, missing
    sliced = compute(source, **given, fields={"Item": Field(hidden_by_slicer=True)})
    assert [i.hidden for i in sliced.items["Item"]] == [False] * 4
    assert sliced.values[(3, 0, 0)] == 15.0


def test_a_calculated_item_still_chosen_keeps_a_slicers_choice() -> None:
    kept = _chosen(["ant", "dog", "bee", "cat", "Both"], "dog", "Both")
    result = compute(
        SOURCE, rows=["Item"], values=[("Amount", "sum")],
        fields={"Item": Field(hidden_by_slicer=True)}, items={"Item": kept},
        shared_items={"Item": ["ant", "dog", "bee", "cat", "Both"]},
        calculated_items=[CalculatedItem("Item", "Both", "=ant+bee")],
    )  # fmt: skip
    assert {i.value for i in result.items["Item"] if not i.hidden} == {"Both"}


def test_a_sort_at_an_item_past_the_items_is_refused() -> None:
    items = {"Item": [Item(v, False, k) for k, v in enumerate(["ant", "bee", "cat"])]}
    with pytest.raises(ValueError, match="'Region' is sorted at 'Item''s item 5, of 3"):
        compute(
            SOURCE, rows=["Region"], columns=["Item"], values=[("Amount", "sum")], items=items,
            fields={"Region": Field(sort="descending", sort_by=0, sort_at={"Item": 5})},
        )  # fmt: skip
