"""Fields grouped by hand: ``compute`` against capture ``pivot_discrete``, on both platforms.

Each case's state before the refresh (Excel's grouped copy, or a grouped copy changed in file
form) is ``compute``'s input; Excel's refreshed copy is the expected result: every item and its
flags, the base's shared items, the groups and their mapping, the lines and every cell.
"""

from __future__ import annotations

import ast
import datetime as dt
import json
import re
from pathlib import Path
from typing import Any

import pytest

from xlrecalc import ErrorValue, UnsupportedError
from xlrecalc.pivot import Field, Grouping, Item, Line, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_discrete.tsv",
    "mac": CAPTURES / "pivot_discrete_mac.tsv",
}


def _rows(lines: list[str]) -> dict[tuple[str, str], list[tuple[str, str, str, str]]]:
    out: dict[tuple[str, str], list[tuple[str, str, str, str]]] = {}
    for line in lines:
        if line.startswith("#") or not line:
            continue
        case, copy, kind, where, attrs, value = line.split("\t")
        out.setdefault((case, copy), []).append((kind, where, attrs, value))
    return out


def _captured(platform: str) -> dict[tuple[str, str], list[tuple[str, str, str, str]]]:
    return _rows(FILES[platform].read_text(encoding="utf-8").splitlines())


def test_pivot_discrete_is_the_same_on_both_platforms() -> None:
    def body(path: Path) -> list[str]:
        return [r for r in path.read_text(encoding="utf-8").splitlines() if not r.startswith("#")]

    assert body(FILES["windows"]) == body(FILES["mac"])


def _typed(value: Any) -> Any:
    """A captured value as ``compute`` takes it: ``e:``/``d:`` texts as an error or a date."""
    if isinstance(value, str) and value[:2] == "e:":
        return ErrorValue(value[2:])
    if isinstance(value, str) and value[:2] == "d:":
        return dt.datetime.fromisoformat(value[2:])
    return value


class _State:
    """A copy's cache fields, pivot fields, axes, lines and cells, from its rows."""

    def __init__(self, rows: list[tuple[str, str, str, str]]) -> None:
        self.cache: dict[str, tuple[dict[str, Any], list[tuple[Any, dict[str, str]]]]] = {}
        self.fields: dict[str, tuple[dict[str, str], list[tuple[Any, Any, dict[str, str]]]]] = {}
        self.axes: dict[str, list[str]] = {}
        self.lines: dict[str, list[tuple[str, tuple[int, ...]]]] = {"rowItems": [], "colItems": []}
        self.cells: dict[tuple[int, int], object] = {}
        previous: dict[str, tuple[int, ...]] = {"rowItems": (), "colItems": ()}
        for kind, where, attrs, value in rows:
            if kind == "cache_field":
                attributes = json.loads(attrs)
                if "groupItems" in attributes:
                    attributes["groupItems"] = [_typed(v) for v in attributes["groupItems"]]
                shared = [(_typed(v), f) for v, f in ast.literal_eval(value)]
                self.cache[where] = (attributes, shared)
            elif kind == "pivot_field":
                found = [(x, _typed(v), f) for x, v, f in ast.literal_eval(value) if x is not None]
                self.fields[where] = (json.loads(attrs), found)
            elif kind in ("rowFields", "colFields"):
                self.axes[kind] = ast.literal_eval(value)
            elif kind in self.lines:
                at = json.loads(attrs)
                xs = ast.literal_eval(value)
                members = (*previous[kind][: int(at.get("r", 0))], *xs)
                previous[kind] = members
                line_kind = at.get("t", "data")
                self.lines[kind].append((line_kind, () if line_kind == "grand" else members))
            elif kind == "cell":
                m = re.fullmatch(r"([A-Z]+)(\d+)", where)
                assert m is not None
                self.cells[(int(m[2]), ord(m[1]) - 64)] = ast.literal_eval(value)


def _source(records: list[tuple[object, ...]]) -> dict[str, list[Any]]:
    from capture.pivot_discrete_probe import FIELDS

    def value(v: object) -> object:  # a text starting with # is the error (the probe's build)
        return ErrorValue(v) if isinstance(v, str) and v.startswith("#") else v

    return {name: [value(r[k]) for r in records] for k, name in enumerate(FIELDS)}


def _inputs(state: _State, records: list[tuple[object, ...]]) -> dict[str, Any]:
    """``compute``'s arguments for a refresh of the copy ``state`` over ``records``."""
    items: dict[str, list[Item]] = {}
    shared: dict[str, list[Any]] = {}
    fields: dict[str, Field] = {}
    names = list(state.cache)
    for name, (attrs, values) in state.cache.items():
        if attrs["databaseField"] == "1" and values:
            shared[name] = [v for v, _ in values]
        if "discretePr" in attrs:
            base = names[int(attrs["base"])]
            grouping = Grouping(base, "discrete", None, None, None, attrs["discretePr"],
                                attrs["groupItems"])  # fmt: skip
            sort = state.fields[name][0].get("sortType", "manual")
            fields[name] = Field(grouping=grouping, sort=sort)  # type: ignore[arg-type]
    for name, (attrs, found) in state.fields.items():
        if found:
            items[name] = [
                Item(v, f.get("m") == "1", x, f.get("h") == "1", f.get("sd") != "0")
                for x, v, f in found
            ]
        if "sortType" in attrs and name not in fields:
            fields[name] = Field(sort=attrs["sortType"])  # type: ignore[arg-type]
    return {
        "source": _source(records),
        "rows": state.axes.get("rowFields", []),
        "columns": state.axes.get("colFields", []),
        "values": [("Amount", "sum")],
        "items": items,
        "shared_items": shared,
        "fields": fields,
    }


def _ours(lines: tuple[Line, ...]) -> list[tuple[str, tuple[int, ...]]]:
    """Our lines as Excel types them: a parent's line above its children, or a collapsed one
    (a subtotal with no children above it), is a data line."""
    out = []
    for k, line in enumerate(lines):
        m = line.members
        after = lines[k + 1].members if k + 1 < len(lines) else ()
        before = lines[k - 1].members if k else ()
        above = bool(m) and len(after) > len(m) and after[: len(m)] == m
        above = above or (line.kind == "subtotal" and before[: len(m)] != m)
        if line.kind == "grand":
            out.append(("grand", ()))
        else:
            out.append(("data" if line.kind == "item" or above else "default", m))
    return out


_REFUSED = {"d_mid"}
"""A refresh dropping a grouped date from a field of dates alone: Excel removes the grouping."""
_CAPTIONS = {"r_rename_asc", "r_rename_desc", "r_caption_value", "r_caption_base"}
"""A renamed item, a group or not, sorts by its caption (``n``), which compute is not told."""


def _cases() -> list[tuple[str, str]]:
    from capture.pivot_discrete_probe import CASES, REFRESHES

    return [(c, "grouped") for c in CASES] + [(c, "file") for c in REFRESHES]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("case", "before"), _cases())
def test_a_refresh_of_groups_by_hand(case: str, before: str, platform: str, tmp_path: Path) -> None:
    """Capture pivot_discrete: compute gives Excel's refresh of a field grouped by hand."""
    from capture.pivot_discrete_probe import next_records, refresh_file, rows

    if case in _CAPTIONS:
        pytest.skip("a renamed item sorts by its caption, which compute is not told")
    captured = _captured(platform)
    if before == "grouped":
        state = _State(captured[(case, "grouped")])
    else:
        path = tmp_path / f"{case}.xlsx"
        refresh_file(case, path)
        state = _State([tuple(r.split("\t")[2:]) for r in rows(case, "in", path)])  # type: ignore[misc]
    records = next_records(case)
    excel = _State(captured[(case, "refreshed")])
    if case in _REFUSED:
        assert "Item2" not in excel.cache  # Excel removed the grouping
        with pytest.raises(UnsupportedError):
            compute(**_inputs(state, records))
        return
    result = compute(**_inputs(state, records))
    for name, (_, found) in excel.fields.items():
        if found:
            expected = [
                (v, f.get("m") == "1", f.get("h") == "1", f.get("sd") != "0") for _, v, f in found
            ]
            got = [(i.value, i.missing, i.hidden, i.show_details) for i in result.items[name]]
            assert got == expected, name
    for name, (attrs, values) in excel.cache.items():
        if "discretePr" in attrs:
            group = result.groups[name]
            assert list(group.items) == attrs["groupItems"]
            assert list(group.discrete) == attrs["discretePr"]
        elif values:
            assert list(result.shared_items[name]) == [v for v, _ in values], name
    rows_ = _ours(result.row_lines)
    columns = _ours(result.column_lines)
    assert rows_ == excel.lines["rowItems"]
    if excel.axes.get("colFields"):
        assert columns == excel.lines["colItems"]
    first_row = max(r for r, _ in excel.cells) - len(rows_) + 1
    first_column = max(c for _, c in excel.cells) - len(excel.lines["colItems"]) + 1
    for r in range(len(rows_)):
        for c in range(len(excel.lines["colItems"])):
            value = result.values.get((r, c, 0))
            assert value == excel.cells.get((first_row + r, first_column + c)), (r, c)


def test_a_group_by_hand_over_ranges_is_refused() -> None:
    """Excel's Group on a field grouped by ranges regroups the ranges (the Grouping dialog on
    Windows; the Mac's ``group`` leaves them as they were): it makes no group by hand over them."""
    source = {"N": [1.0, 12.0, 25.0], "V": [1.0, 2.0, 4.0]}
    fields = {
        "N": Field(grouping=Grouping("N", "range", 0.0, 30.0, 10.0)),
        "N2": Field(grouping=Grouping("N", "discrete", discrete=(0, 0, 1), items=("G", 25.0))),
    }
    with pytest.raises(UnsupportedError):
        compute(source, rows=["N2", "N"], values=[("V", "sum")], fields=fields,
                shared_items={"N": [1.0, 12.0, 25.0]})  # fmt: skip
