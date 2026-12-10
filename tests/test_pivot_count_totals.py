"""Counts beside other functions: ``compute`` against ``pivot_count_totals``.

Each case's workbook before the refresh gives ``compute``'s input, its source rewritten; Excel's
refreshed copy gives every line, value and field item (both platforms).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from tests.test_pivot_values_first import shown
from xlrecalc import ErrorValue
from xlrecalc.pivot import Filter, PivotResult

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


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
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
    return citem.compute_file(path, source, filters, values_at=at, platform=platform)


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
        assert {k: v for k, v in ours.items() if k in excel} == excel
    else:
        citem.compare(result, n, columns, *citem._excel(case, platform))
    assert not result.unverified


def test_the_platforms_agree() -> None:
    assert citem._body(FILES["windows"]) == citem._body(FILES["mac"])
