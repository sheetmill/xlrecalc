"""Subtotals by function with the values field first: ``compute`` against ``pivot_values_first``.

Each case's template gives ``compute``'s input, with the values field and the subtotals the case
sets; Excel's copy, laid out by Excel itself, gives every line and value (both platforms).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from tests.test_pivot import _po_split
from xlrecalc import ErrorValue, Quirks
from xlrecalc.pivot import PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_values_first.tsv",
    "mac": CAPTURES / "pivot_values_first_mac.tsv",
}
_NAMES = {"count_nums": "count_numbers"}  # the job format's name to compute's


def _cases() -> list[str]:
    from capture.pivot_values_first_probe import CASES

    return list(CASES)


def computed(
    case: str, tmp: Path, platform: str, **kwargs: Any
) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case as Excel lays it out."""
    from capture.pivot_values_first_probe import CASES, FIELDS, RECORDS, case_file

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    _, place, subtotals, _ = CASES[case]
    source = {f: list(c) for f, c in zip(FIELDS, zip(*RECORDS, strict=True), strict=True)}
    return citem.compute_file(
        path, source, platform=platform,
        subtotals={f: tuple(_NAMES.get(x, x) for x in fs) for f, fs in subtotals.items()},
        values_at=None if place is None else (place[0], place[1] - 1), **kwargs,
    )  # fmt: skip


def held(values: dict[tuple[int, int, int], object]) -> dict[tuple[int, int, int], object]:
    """The cells that are not empty: ``PivotResult.values`` has no others."""
    return {k: v for k, v in values.items() if v is not None}


def shown(
    case: str, platform: str, result: PivotResult, n: int, place: tuple[str, int] | None
) -> dict[tuple[int, int, int], object]:
    """Excel's value cells by row line, column line and data field.

    In the rows and in the columns, a data field's lines come in ``compute``'s order; a row parent
    has a line of its own in each data field's only where the values field comes first. ``place``:
    the values field's axis and position from 1, ``None`` for last on the columns.
    """
    lines, cells, _ = citem._excel(case, platform)
    on_rows = place is not None and place[0] == "rows"
    at = None if n < 2 else (place[1] - 1 if place else len(lines["colItems"][0][1]) - 1)
    rows = _po_split(lines["rowItems"], at if on_rows else None)
    if on_rows and at:  # the lines of the fields outside the values field hold no value
        full = [len(m) for _, m, _ in lines["rowItems"]]
        rows = [(kind, m, -1 if kind == "data" and size <= at else d)
                for (kind, m, d), size in zip(rows, full, strict=True)]  # fmt: skip
    columns = _po_split(lines["colItems"], None if on_rows else at)
    top = max(r for r, _ in cells) - len(rows) + 1
    left = max(c for _, c in cells) - len(columns) + 1
    out: dict[tuple[int, int, int], object] = {}
    nth: dict[tuple[str, int], int] = {}

    depth = max(len(line.members) for line in result.row_lines)
    outside = place[1] - 1 if on_rows and place is not None else 0  # fields outside the values
    least = min(depth, outside + 1)
    ours = [k for k, line in enumerate(result.row_lines)
            if line.kind != "item" or len(line.members) >= least]  # fmt: skip

    def numbered(axis: str, items: Any, by_data: bool) -> list[tuple[int, int]]:
        found = []
        for _, _, d in items:
            at_d = d if by_data else 0
            k = nth.get((axis, at_d), 0)
            nth[(axis, at_d)] = k + 1
            found.append((ours[k] if axis == "rows" and at_d >= 0 else k, at_d))
        return found

    across = numbered("columns", columns, not on_rows and n > 1)
    for y, (r, row_d) in enumerate(numbered("rows", rows, on_rows)):
        for x, (c, column_d) in enumerate(across):
            d = row_d if on_rows else column_d
            if d >= 0:
                out[(r, c, d)] = cells.get((top + y, left + x))
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_subtotals_by_function_in_the_grand_total_column(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from capture.pivot_values_first_probe import CASES

    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, _ = computed(case, tmp_path, platform)
    excel = shown(case, platform, result, n, CASES[case][1])
    ours = {k: str(v) if isinstance(v, ErrorValue) else v for k, v in result.values.items()}
    own_lines = {k[0] for k in excel}  # a parent's label line holds no value
    assert all(v is None for k, v in ours.items() if k[0] not in own_lines)
    assert {k: v for k, v in ours.items() if k[0] in own_lines} == held(excel)


def test_off_the_subtotals_are_the_functions_over_the_records(tmp_path: Path) -> None:
    """``Quirks.pivot_wrong_subtotals`` off: each function over the records, empty for a
    calculated field; everything else as with it on."""
    from capture.pivot_values_first_probe import RECORDS

    off = Quirks(pivot_wrong_subtotals=False)
    right, _, _ = computed("k_sum_max", tmp_path, "windows", quirks=off)
    wrong, _, _ = computed("k_sum_max", tmp_path, "windows")
    last = len(right.column_lines) - 1
    changed = {k for k, v in right.values.items() if v != wrong.values[k]}
    assert {c for _, c, _ in changed} == {last}
    of_x = [float(r[5]) for r in RECORDS if r[0] == "X"]  # Amount
    got = {
        line.function: right.values[(k, last, 0)]
        for k, line in enumerate(right.row_lines)
        if line.function is not None and line.members == (0,)
    }
    assert got["average"] == sum(of_x) / len(of_x)
    assert got["min"] == min(of_x)
    assert got["count_numbers"] == len(of_x)
    calculated, n, _ = computed("f_calc", tmp_path, "windows", quirks=off)
    assert all(
        calculated.values[(k, last, n - 1)] is None
        for k, line in enumerate(calculated.row_lines)
        if line.function is not None
    )


def test_strict_adds_without_snapping() -> None:
    source = {"R": ["a", "a", "a"], "V": [0.1, 0.2, -0.3]}
    given: Any = {"rows": ["R"], "values": [("V", "sum")], "order": "build"}
    assert compute(source, **given).values[(0, 0, 0)] == 0.0
    assert compute(source, **given, quirks=Quirks.STRICT).values[(0, 0, 0)] == 0.1 + 0.2 - 0.3
