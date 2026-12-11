"""Pivot tables of many lines: ``compute``'s cost follows the records, and it stops by name."""

from __future__ import annotations

import copy
import itertools
import pickle
from collections.abc import Callable
from typing import Any

import pytest

from tests.watchdog import bounded
from xlrecalc import UnsupportedError
from xlrecalc.pivot import CalculatedItem, DataField, compute


@bounded(seconds=60)
def test_a_wide_table_of_few_records() -> None:
    """3,000 rows by 300 columns, 6,000 records."""
    n = 6000
    source = {
        "R": [f"r{k % 3000}" for k in range(n)],
        "C": [f"c{k % 300 if k < 3000 else (k * 7) % 300}" for k in range(n)],
        "V": [float(k % 97) for k in range(n)],
    }
    result = compute(source, rows=["R"], columns=["C"], values=[("V", "sum")], order="build")
    assert (len(result.row_lines), len(result.column_lines)) == (3001, 301)
    assert sum(result.values[(r, 300, 0)] for r in range(3000)) == result.values[(3000, 300, 0)]
    assert result.values[(3000, 300, 0)] == sum(source["V"])


@bounded(seconds=60)
def test_a_table_of_thousands_of_rows_and_columns_holds_its_values_alone() -> None:
    n = 4000
    source = {"R": [float(k) for k in range(n)], "C": [float(-k) for k in range(n)], "V": [1.0] * n}
    result = compute(source, rows=["R"], columns=["C"], values=[("V", "sum")], order="build")
    assert (len(result.row_lines), len(result.column_lines)) == (n + 1, n + 1)
    assert len(result.values) == 3 * n + 1  # a cell, a row's total and a column's for each record
    assert result.values[(n, n, 0)] == float(n)
    assert result.values[(0, 0, 0)] is None


def test_a_table_past_the_limit_is_refused_by_its_size() -> None:
    """Shown as a percent, an empty cell is 0: every cell holds a value."""
    n = 4000
    source = {"R": [float(k) for k in range(n)], "C": [float(-k) for k in range(n)], "V": [1.0] * n}
    shown = DataField("V", "sum", "percent_of_grand_total")
    with pytest.raises(UnsupportedError, match=r"4,001 rows by 4,001 columns: more than 10,000,00"):
        compute(source, rows=["R"], columns=["C"], values=[shown], order="build")


SOURCE = {"R": ["a", "b"], "C": ["x", "y"], "V": [1.0, 2.0], "W": [3.0, 4.0]}
"""Two rows by two columns, and a grand total on each axis: the cells off the diagonal are empty."""


@pytest.mark.parametrize("calculated", [False, True], ids=["plain", "calculated_item"])
def test_an_empty_cell_is_none_and_a_place_outside_the_table_a_key_error(calculated: bool) -> None:
    more = {"calculated_items": [CalculatedItem("R", "z", "=a*2")]} if calculated else {}
    values = compute(
        SOURCE,
        rows=["R"],
        columns=["C"],
        values=[("V", "sum"), ("W", "max")],
        order="build",
        **more,
    ).values
    rows = 4 if calculated else 3
    table = set(itertools.product(range(rows), range(3), range(2)))
    empty = {place for place in table if values[place] is None}
    assert empty >= {(0, 1, 0), (0, 1, 1), (1, 0, 0), (1, 0, 1)}
    assert set(values) == table - empty  # looping gives the cells with a value alone
    assert None not in values.values()
    assert len(values) == len(table) - len(empty)
    assert (0, 1, 0) not in values
    assert values.get((0, 1, 0), "empty") == "empty"
    outside: list[Any] = [
        (rows, 0, 0), (0, 3, 0), (0, 0, 2), (-1, 0, 0), (0, 1), (0, 1, 0, 0), (0, "x", 0),
        (0, None, 0), (0, 1.5, 0), 0, "a", None,
    ]  # fmt: skip
    for place in outside:
        with pytest.raises(KeyError):
            values[place]
        assert values.get(place, "outside") == "outside"


@pytest.mark.parametrize(
    "copied", [copy.copy, copy.deepcopy, lambda x: pickle.loads(pickle.dumps(x))]
)
def test_a_copied_result_tells_the_same_places(copied: Callable[[Any], Any]) -> None:
    result = compute(SOURCE, rows=["R"], columns=["C"], values=[("V", "sum")], order="build")
    values = copied(result).values
    assert values == result.values
    assert values[(0, 1, 0)] is None
    with pytest.raises(KeyError):
        values[(3, 0, 0)]
