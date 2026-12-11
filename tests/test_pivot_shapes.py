"""Shapes other people's pivot tables have: ``compute`` against ``pivot_shapes``.

Each case's workbook before the refresh gives ``compute``'s input, its source rewritten; Excel's
refreshed copy gives every line, value and field item (both platforms).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from tests.test_pivot_values_first import held, shown
from xlrecalc import ErrorValue
from xlrecalc.pivot import Filter, PivotResult

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_shapes.tsv",
    "mac": CAPTURES / "pivot_shapes_mac.tsv",
}
LAST_BITS = {"axis_item"}
"""Hidden items beside a calculated item: the order Excel adds a cell's records in is not known."""


def _cases() -> list[str]:
    from capture.pivot_shapes_probe import CASES

    return list(CASES)


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_shapes_probe import CASES, FIELDS, case_file, records

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    source: dict[str, Any] = {
        f: list(c) for f, c in zip(FIELDS, zip(*records(case), strict=True), strict=True)
    }
    filters = {
        c[1]: (
            Filter("label_does_not_equal", c[2])
            if c[0] == "label"
            else Filter("value_greater_than", float(c[2]), data_field=0),
        )
        for c in CASES[case][1]
        if c[0] in ("label", "value")
    }
    return citem.compute_file(path, source, filters, platform=platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_shapes(case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    from capture.pivot_shapes_probe import CASES

    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    if any(c[0] == "subtotals" for c in CASES[case][1]):  # lines by function: by their places
        excel = shown(case, platform, result, n, None)
        ours = {k: str(v) if isinstance(v, ErrorValue) else v for k, v in result.values.items()}
        assert {k: v for k, v in ours.items() if k in excel} == held(excel)
        assert len(result.row_lines) == len(citem._excel(case, platform)[0]["rowItems"])
    elif case in LAST_BITS:
        excel = shown(case, platform, result, n, None)
        assert result.values.keys() == held(excel).keys()
        assert result.values != held(excel)  # one that matches is no deviation any more
        for k, v in excel.items():
            assert result.values[k] == pytest.approx(v, rel=1e-12)
    else:
        citem.compare(result, n, columns, *citem._excel(case, platform))
    assert not result.unverified


def test_the_platforms_agree() -> None:
    assert citem._body(FILES["windows"]) == citem._body(FILES["mac"])
