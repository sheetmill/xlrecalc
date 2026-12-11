"""Pivot tables of many lines: ``compute``'s cost follows the records, and it stops by name."""

from __future__ import annotations

import pytest

from tests.watchdog import bounded
from xlrecalc import UnsupportedError
from xlrecalc.pivot import compute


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


def test_a_table_past_the_limit_is_refused_by_its_size() -> None:
    n = 4000
    source = {
        "R": [float(k) for k in range(n)],
        "C": [float(-k) for k in range(n)],
        "V": [1.0] * n,
    }
    with pytest.raises(UnsupportedError, match=r"4,001 rows by 4,001 columns: more than 10,000,00"):
        compute(source, rows=["R"], columns=["C"], values=[("V", "sum")], order="build")
