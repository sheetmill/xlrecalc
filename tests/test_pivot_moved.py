"""Fields moved on a pivot table that exists: ``compute`` against ``pivot_moved``.

A case's steps are replayed as a caller replays them: ``compute`` over the cache's records after
each, the items it gives kept for the next; a refresh reads the source and drops the items of a
field that is off the table, as Excel does. The last one gives every line, value and field item
of Excel's copy (both platforms).
"""

from __future__ import annotations

import ast
import dataclasses
import datetime as dt
from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from tests.test_pivot import _po_ours, _po_source, _po_split, _po_template
from xlrecalc import ErrorValue
from xlrecalc.pivot import (
    FILE_DATA_FUNCTIONS,
    FILE_SHOW_AS,
    FILE_SUBTOTALS,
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
    "windows": CAPTURES / "windows" / "pivot_moved.tsv",
    "mac": CAPTURES / "pivot_moved_mac.tsv",
}


def _cases() -> list[str]:
    from capture.pivot_moved_probe import CASES

    return list(CASES)


def _source(case: str) -> dict[str, list[Any]]:
    """The records a case's refresh reads, as ``compute`` takes them."""
    from capture.pivot_moved_probe import CASES, records

    source: dict[str, list[Any]] = _po_source(CASES[case][0])
    if CASES[case][1]:
        errors = {str(e): e for e in (ErrorValue.NA, ErrorValue.DIV0)}
        source["Product"] = [
            errors.get(r[1], r[1]) if isinstance(r[1], str) else r[1] for r in records(case)
        ]
        source["Amount"] = [r[3] for r in records(case)]
    return source


SIGMA = "Σ Values"


class Table:
    """A pivot table's definition, and the steps of a case taken on it."""

    def __init__(self, case: str, platform: str) -> None:
        from capture.pivot_moved_probe import CASES
        from capture.pivot_options_probe import BASES, PREV

        base, _, changes, _ = CASES[case]
        spec: dict[str, Any] = BASES[base]
        self.axes: dict[str, list[str]] = {
            "rows": list(spec["rows"]), "columns": [*spec["columns"], SIGMA], "filters": [],
        }  # fmt: skip
        self.values = [DataField("Amount", v["function"]) for v in spec["values"]]
        self.items, self.shared = _po_template(base)
        self.fields: dict[str, Field] = {}
        self.platform = platform
        self.cached: dict[str, list[Any]] = _po_source(base)
        self.source = _source(case)
        for kind, *args in changes:
            if kind == "show":
                d, form, field, item = args
                item = "previous" if item == PREV else item
                self.values[d] = dataclasses.replace(
                    self.values[d], show_as=FILE_SHOW_AS[form], base_field=field, base_item=item
                )
            elif kind == "sort":
                self._set(args[0], sort=args[1], sort_by=args[2])
            elif kind == "sorted":
                self._set(args[0], sort=args[1])
            elif kind == "data_function":
                self.values[args[0]] = DataField("Amount", FILE_DATA_FUNCTIONS[args[1]])
            elif kind == "subtotals":
                self._set(args[0], subtotals=tuple(FILE_SUBTOTALS[f] for f in args[1]))
            elif kind == "collapsed":
                self.items[args[0]] = [
                    dataclasses.replace(i, show_details=False) if i.shared == args[1] else i
                    for i in self.items[args[0]]
                ]
            elif kind == "hidden":
                self.items[args[0]] = [
                    dataclasses.replace(i, hidden=i.shared == args[1]) for i in self.items[args[0]]
                ]
            else:
                assert kind == "value_filter"
                test = Filter("value_greater_than", args[2], data_field=args[3])
                self._set(args[0], filters=[test])

    def _set(self, name: str, **settings: Any) -> None:
        self.fields[name] = dataclasses.replace(self.fields.get(name, Field()), **settings)

    def step(self, what: str, *args: str) -> None:
        if what == "refresh":
            self.cached = self.source
            on = {name for axis in self.axes.values() for name in axis}
            self.items = {n: i for n, i in self.items.items() if n in on}
            self.shared = {n: s for n, s in self.shared.items() if n in on}
        elif what == "drop":
            d = {"Sum of Amount": 0, "Count of Amount2": 1}[args[0]]
            del self.values[d]
            for name, field in self.fields.items():  # what sorts or filters by it goes with it
                if field.sort_by == d:
                    self._set(name, sort="manual", sort_by=None)
                elif field.sort_by is not None and field.sort_by > d:
                    self._set(name, sort_by=field.sort_by - 1)
                self._set(name, filters=[f for f in field.filters if f.data_field != d])
        elif what == "add":
            self.values.append(DataField(args[0]))
        else:  # a field moved to the columns goes after the values field
            for axis in self.axes.values():
                if args[0] in axis:
                    axis.remove(args[0])
            if what != "hide":
                self.axes[what].append(args[0])

    def compute(self) -> PivotResult:
        on = [name for axis in self.axes.values() for name in axis if name != SIGMA]
        result = compute(
            self.cached,
            rows=self.axes["rows"],
            columns=[n for n in self.axes["columns"] if n != SIGMA],
            values_position=self.axes["columns"].index(SIGMA) if len(self.values) > 1 else None,
            pages=dict.fromkeys(self.axes["filters"]),
            values=self.values,
            items={n: i for n, i in self.items.items() if n in on},
            shared_items={n: s for n, s in self.shared.items() if n in on},
            fields=self.fields,
            platform=self.platform,
        )
        self.items |= {n: list(i) for n, i in result.items.items()}
        self.shared |= {n: list(s) for n, s in result.shared_items.items()}
        return result


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_a_moved_field(case: str, platform: str, monkeypatch: pytest.MonkeyPatch) -> None:
    from capture.pivot_moved_probe import CASES

    monkeypatch.setattr(citem, "FILES", FILES)
    table = Table(case, platform)
    result = None
    for step in CASES[case][3]:
        table.step(*step)
        result = table.compute()
    assert result is not None
    lines, cells, fields = citem._excel(case, platform)
    columns = [n for n in table.axes["columns"] if n != SIGMA]
    at = table.axes["columns"].index(SIGMA) if len(table.values) > 1 else None
    rows = _po_split(lines["rowItems"], None)
    across = _po_split(lines["colItems"], at)
    ours = _po_ours(result.row_lines), _po_ours(result.column_lines)
    if any(c[0] == "collapsed" for c in CASES[case][2]):  # its line is an item's in the file
        ours = [(k.replace("default", "data"), m) for k, m in ours[0]], ours[1]
    if table.axes["rows"]:
        assert ours[0] == list(dict.fromkeys((k, m) for k, m, _ in rows))
    if columns:
        assert ours[1] == list(dict.fromkeys((k, m) for k, m, _ in across if _ >= 0))
    first = [max(x) - n + 1 for x, n in zip(zip(*cells, strict=True), (len(rows), len(across)),
                                            strict=True)]  # fmt: skip
    for y, (kind, m, _) in enumerate(rows):
        r = ours[0].index((kind, m)) if table.axes["rows"] else 0
        for x, (ckind, cm, d) in enumerate(across):
            if d < 0:  # a label line above the values field's lines
                continue
            c = ours[1].index((ckind, cm)) if columns else 0
            value = result.values[(r, c, d)]
            got = str(value) if isinstance(value, ErrorValue) else value
            assert got == cells.get((first[0] + y, first[1] + x)), (y, x, r, c, d)
    for name, held in fields.items():
        if name not in result.items:  # off the table, its items kept until a refresh
            assert not held or name in table.items
            continue
        expected = [(citem._shortest(v), f.get("m") == "1", f.get("h") == "1") for v, f in held]
        assert [(citem._text(i.value), i.missing, i.hidden)
                for i in result.items[name]] == expected  # fmt: skip
    assert not result.unverified


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_second_refresh_empties_the_fields_off_the_table(platform: str) -> None:
    """It changes nothing else. A base field has items while a data field shown by a form with a
    base item (``difference``, ``percent``, ``percentDiff``) names one of them: listed anew, which
    over the same source gives the same (xlio's capture ``pivot_off_base``: the source's alone)."""
    from capture.pivot_moved_probe import CASES

    first: dict[str, list[str]] = {}
    for row in citem._body(FILES[platform]):
        case, kind, *_, value = row.split("\t")
        if kind != "again":
            first.setdefault(case, []).append(row)
            continue
        again = first[case] if value == "'same'" else ast.literal_eval(value)
        changed = [(a.split("\t"), b.split("\t"))
                   for a, b in zip(first[case], again, strict=True) if a != b]  # fmt: skip
        assert all(a[1] == "field" and a[3] == b[3] == "{}" and b[4] == "[]" for a, b in changed)
        based = {c[3] for c in CASES[case][2] if c[0] == "show" and c[4] is not None}
        held = {r.split("\t")[2] for r in again
                if "\tfield\t" in r and "\t{}\t[(" in r}  # fmt: skip
        assert held <= based, case


def test_a_base_field_off_the_table_whose_base_item_went() -> None:
    """xlio's capture ``pivot_off_base``, ``difference_gone``: the difference from East, the first
    region; Region off the table, every value is ``#N/A``; East gone from the source, the field
    back has the source's regions, sorted, and the first of them, Alpha, is the base item."""
    before = ["West", "East", "South", "North"]
    source = {
        "Region": ["Alpha" if v == "East" else v for v in before],
        "Product": ["pear", "pear", "cherry", "cherry"],
        "Amount": [10.0, 4.0, 20.0, 30.0],
    }
    shown = DataField("Amount", "sum", "difference_from", base_field="Region", base_item=0)
    off = compute(source, rows=["Product"], values=[shown])
    assert {str(v) for v in off.values.values()} == {"#N/A"}
    back = compute(source, rows=["Region"], values=[shown])
    assert [(i.value, i.missing) for i in back.items["Region"]] == [
        ("Alpha", False), ("North", False), ("South", False), ("West", False),
    ]  # fmt: skip
    assert [back.values[(r, 0, 0)] for r in range(5)] == [None, 26.0, 16.0, 6.0, None]


def test_a_grouping_removed_keeps_first_seen_order() -> None:
    """A field grouped in place holds its groups, not its values: those come as first seen."""
    source = {"Key": [3.0, 1.0, "x", 2.0], "Qty": [1.0, 2.0, 4.0, 8.0]}
    field = Field(grouping=Grouping("Key", "range", 1, 3, 1))
    result = compute(source, rows=["Key"], values=[("Qty", "sum")], fields={"Key": field},
                     shared_items={"Key": [3.0, 1.0, 2.0]})  # fmt: skip
    assert [i.value for i in result.items["Key"]] == [3.0, 1.0, "x", 2.0]


def test_a_field_with_items_takes_new_ones_as_first_seen() -> None:
    source = {"Key": ["c", "b", "a"], "Qty": [1.0, 2.0, 4.0]}
    held = compute(source, rows=["Key"], values=[("Qty", "sum")], items={"Key": [Item("b")]},
                   shared_items={"Key": ["b"]})  # fmt: skip
    assert [i.value for i in held.items["Key"]] == ["b", "c", "a"]
    new = compute(source, rows=["Key"], values=[("Qty", "sum")])
    assert [i.value for i in new.items["Key"]] == ["a", "b", "c"]
    assert new.shared_items["Key"] == ("c", "b", "a")
    unlisted = compute(source, rows=["Key"], values=[("Qty", "sum")], items={"Key": []})
    assert [i.value for i in unlisted.items["Key"]] == ["c", "b", "a"]


def test_a_base_field_must_be_a_field() -> None:
    source: dict[str, list[Any]] = {"Key": ["a", "b"], "On": [dt.datetime(2026, 1, 1)] * 2,
                                    "Qty": [1.0, 2.0]}  # fmt: skip
    for base in (None, "Nope"):
        with pytest.raises(ValueError, match="base field"):
            compute(source, rows=["Key"],
                    values=[DataField("Qty", "sum", "running_total_in", base)])  # fmt: skip
    months = {"Months": Field(grouping=Grouping("On", "months"))}
    shown = compute(source, rows=["Key"], fields=months,
                    values=[DataField("Qty", "sum", "running_total_in", "Months")])  # fmt: skip
    assert set(shown.values.values()) == {ErrorValue.NA}
