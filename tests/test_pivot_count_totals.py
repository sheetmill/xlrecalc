"""Counts beside other functions: ``compute`` against ``pivot_count_totals``.

Each case's workbook before the refresh gives ``compute``'s input, its source rewritten; Excel's
refreshed copy gives every line, value and field item (both platforms).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from tests.test_pivot_values_first import held, shown
from xlrecalc import ErrorValue, Quirks
from xlrecalc.pivot import Filter, PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_count_totals.tsv",
    "mac": CAPTURES / "pivot_count_totals_mac.tsv",
}
KINDS: dict[str, Any] = {
    "GreaterThan": "value_greater_than",
    "GreaterThanOrEqual": "value_greater_than_or_equal_to",
    "LessThan": "value_less_than",
    "Equal": "value_equals",
    "NotEqual": "value_does_not_equal",
}
"""The file's value filters (``type``), without their ``value``."""


def _cases() -> list[str]:
    from capture.pivot_count_totals_probe import CASES

    return list(CASES)


def computed(
    case: str, tmp: Path, platform: str, **options: Any
) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_count_totals_probe import CASES, FIELDS, case_file, records

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    source: dict[str, Any] = {
        f: list(c) for f, c in zip(FIELDS, zip(*records(case), strict=True), strict=True)
    }
    changes = CASES[case][2]
    filters = {}
    for kind, *args in changes:
        if kind == "filter":
            name, d, value, test = (*args, "GreaterThan")[:4]
            filters[name] = (Filter(KINDS[test], float(value), data_field=d),)
        elif kind == "top":
            name, d, value, largest = args
            which = "value_top_items" if largest else "value_bottom_items"
            filters[name] = (Filter(which, float(value), data_field=d),)
    at = next(((c[1], c[2]) for c in changes if c[0] == "values_at"), None)
    return citem.compute_file(path, source, filters, values_at=at, platform=platform, **options)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_counts_beside_other_functions(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from capture.pivot_count_totals_probe import CASES

    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    changes = {c[0]: c[1:] for c in CASES[case][2]}
    axis, at = changes.get("values_at", ("columns", None))
    if "subtotals" in changes or at is not None or not result.row_lines[0].members:
        # lines by function, the values field moved, or no row fields: by the lines' places
        excel = shown(case, platform, result, n, None if at is None else (axis, at + 1))
        ours = {k: str(v) if isinstance(v, ErrorValue) else v for k, v in result.values.items()}
        assert {k: v for k, v in ours.items() if k in excel} == held(excel)
    else:
        citem.compare(result, n, columns, *citem._excel(case, platform))
    assert not result.unverified


def test_the_platforms_agree() -> None:
    assert citem._body(FILES["windows"]) == citem._body(FILES["mac"])


@pytest.mark.parametrize(
    ("case", "beside_a_sum"),
    [
        ("max_n_count_t", "sum_n_count_t"),
        ("min_n_count_m", "sum_n_count_m"),
        ("product_n_count_m", "sum_n_count_m"),
        ("nest_max_n_count_t", "nest_sum_n_count_t"),
        ("max_n_count_region", "sum_n_count_region"),
    ],
)
def test_off_the_totals_take_in_every_record(
    case: str, beside_a_sum: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """``Quirks.pivot_incomplete_totals`` off: a count's totals are Excel's beside a sum."""
    monkeypatch.setattr(citem, "FILES", FILES)
    off = Quirks(pivot_incomplete_totals=False)
    result, n, _ = computed(case, tmp_path, "windows", quirks=off)
    excel = shown(beside_a_sum, "windows", result, n, None)
    counts = {k: v for k, v in result.values.items() if k[2] == 1}
    assert counts == held({k: v for k, v in excel.items() if k[2] == 1})


def test_off_a_table_without_a_max_is_the_same(tmp_path: Path) -> None:
    for case in ("sum_m_count_k", "average_m_count_k", "by_function", "filtered"):
        on = computed(case, tmp_path, "windows")[0]
        off = computed(case, tmp_path, "windows", quirks=Quirks(pivot_incomplete_totals=False))[0]
        assert on.values == off.values


def test_the_example_of_the_documentation() -> None:
    """QUIRKS.md: five customers, and the cell that should say so empty beside a maximum."""
    source = {
        "Region": ["East", "East", "East", "West", "West"],
        "Year": [2025.0, 2025.0, 2026.0, 2025.0, 2026.0],
        "Customer": ["Ann", "Bob", "Cy", "Dee", "Eve"],
        "Amount": [120.0, 80.0, 200.0, 50.0, 90.0],
    }
    corner = {}
    for quirks in (Quirks.EXCEL, Quirks.STRICT):
        result = compute(
            source, rows=["Region"], columns=["Year"],
            values=[("Customer", "count"), ("Amount", "max")], order="build", quirks=quirks,
        )  # fmt: skip
        corner[quirks] = result.values[(2, 2, 0)]
        assert [result.values[(r, 2, 0)] for r in (0, 1)] == [3.0, 2.0]
        assert [result.values[(2, c, 0)] for c in (0, 1)] == [3.0, 2.0]
    assert corner == {Quirks.EXCEL: None, Quirks.STRICT: 5.0}
