"""``xlrecalc.pivot.compute`` against capture ``pivot_values`` and the refresh rules it states."""

from __future__ import annotations

import ast
import datetime as dt
from pathlib import Path

import pytest
from capture.pivot_probe import KEYS, SUMS

from xlrecalc import ErrorValue, UnsupportedError
from xlrecalc.pivot import Item, Line, compute

CAPTURE = Path(__file__).with_name("captures") / "windows" / "pivot_values.tsv"


def _cells() -> dict[str, object]:
    out = {}
    for line in CAPTURE.read_text(encoding="utf-8").splitlines():
        if line.startswith("cell\t"):
            _, where, _kind, text = line.split("\t")
            out[where] = ast.literal_eval(text)
    return out


def _labels(result, field: str) -> list[object]:
    return [result.items[field][line.members[-1]].value for line in result.row_lines[:-1]]


def test_one_item_by_each_letters_simple_upper_case() -> None:
    cells = _cells()
    excel = {cells[f"A{r}"]: cells[f"B{r}"] for r in range(2, 23)}
    result = compute({"K": KEYS, "V": [1.0] * len(KEYS)}, rows=["K"], values=[("V", "sum")])
    ours = {lab: result.values[(r, 0, 0)] for r, lab in enumerate(_labels(result, "K"))}
    assert ours == excel  # the items in their first-seen spelling, and how many each took
    assert result.values[(len(result.row_lines) - 1, 0, 0)] == cells["B23"] == 36.0


def _sums_source() -> dict[str, list[object]]:
    return {"G": [g for g, _, _ in SUMS], "C": [c for _, c, _ in SUMS], "N": [n for *_, n in SUMS]}


BUILT = {"G": [Item(v) for v in "vwxyz"], "C": [Item("p"), Item("q")]}  # the order a build sorts


def test_a_cell_adds_its_records_with_snapping_a_total_adds_the_cells() -> None:
    cells = _cells()
    result = compute(_sums_source(), rows=["G"], values=[("N", "sum")], items=BUILT)
    got = [result.values[(r, 0, 0)] for r in range(len(result.row_lines))]
    assert got == [cells[f"F{r}"] for r in range(2, 8)]
    result = compute(_sums_source(), rows=["G"], columns=["C"], values=[("N", "sum")], items=BUILT)
    assert [line.kind for line in result.column_lines] == ["item", "item", "grand"]
    for r in range(len(result.row_lines)):
        for c, col in enumerate("JKL"):
            assert result.values[(r, c, 0)] == cells[f"{col}{r + 3}"], (r, c)


def test_refresh_keeps_items_marks_gone_ones_and_appends_new_ones() -> None:
    old = [Item("East", shared=0), Item("West", shared=1), Item("North", shared=2)]
    source = {"R": ["east", "South", "West", "south"], "V": [1.0, 2.0, 3.0, 4.0]}
    result = compute(
        source,
        rows=["R"],
        values=[("V", "sum")],
        items={"R": old},
        shared_items={"R": ["East", "West", "North"]},
    )
    assert result.items["R"] == (
        Item("east", False, 0),
        Item("West", False, 2),
        Item("North", True, 3),
        Item("South", False, 1),
    )
    assert result.shared_items["R"] == ("east", "South", "West", "North")
    assert [line.members for line in result.row_lines] == [(0,), (1,), (3,), ()]
    assert [result.values[(r, 0, 0)] for r in range(4)] == [1.0, 3.0, 6.0, 10.0]


def test_errors_counts_blanks_and_text() -> None:
    na, div0 = ErrorValue.NA, ErrorValue.DIV0
    source = {
        "R": ["a", "a", "b", "b", "c", "d"],
        "V": [1.0, na, div0, 2.0, None, "x"],
    }
    both = compute(source, rows=["R"], values=[("V", "sum"), ("V", "count")])
    rows = len(both.row_lines)
    sums = [both.values[(r, 0, 0)] for r in range(rows)]
    counts = [both.values[(r, 0, 1)] for r in range(rows)]
    assert sums == [na, div0, None, 0.0, na]  # the first error in record order; a blank cell
    assert counts == [2.0, 2.0, None, 1.0, na]  # a Sum beside it: the total is the first error
    alone = compute(source, rows=["R"], values=[("V", "count")])
    assert alone.values[(rows - 1, 0, 0)] == 5.0  # without a Sum field, the count
    assert not alone.unverified
    cols = compute(
        {**source, "C": ["p"] * 6}, rows=["R"], columns=["C"], values=[("V", "sum"), ("V", "count")]
    )
    assert cols.unverified  # Count totals over errors with column fields: one case


def test_nested_rows_and_columns_lines() -> None:
    source = {
        "A": ["x", "x", "y"],
        "B": ["1", "2", "1"],
        "C": ["p", "q", "p"],
        "V": [1.0, 2.0, 4.0],
    }
    result = compute(source, rows=["A", "B"], columns=["A", "C"], values=[("V", "sum")])
    assert [(line.members, line.kind) for line in result.row_lines] == [
        ((0,), "subtotal"),
        ((0, 0), "item"),
        ((0, 1), "item"),
        ((1,), "subtotal"),
        ((1, 0), "item"),
        ((), "grand"),
    ]
    assert result.column_lines[-1] == Line((), "grand")
    assert [line.kind for line in result.column_lines] == [
        "item", "item", "subtotal", "item", "subtotal", "grand"
    ]  # fmt: skip


def test_dates_sum_as_serials_and_outside_the_subset() -> None:
    source = {"R": ["a", "a"], "D": [dt.datetime(2024, 1, 1), dt.datetime(1900, 1, 2)]}
    result = compute(source, rows=["R"], values=[("D", "sum")])
    assert result.values[(0, 0, 0)] == 45292.0 + 2.0  # 1900-01-02 is 2, as Excel counts
    with pytest.raises(UnsupportedError):
        compute(source, rows=["R"], values=[("D", "average")])
    with pytest.raises(ValueError, match="no source column"):
        compute(source, rows=["Z"], values=[("D", "sum")])
