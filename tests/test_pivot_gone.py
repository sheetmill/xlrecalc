"""An item a refresh drops where the table points at it: ``compute`` against ``pivot_gone``.

Each case's workbook before the refresh gives ``compute``'s input, its source rewritten; Excel's
refreshed copy gives every line, value and field item (both platforms).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from xlrecalc import ErrorValue
from xlrecalc.pivot import PivotResult

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_gone.tsv",
    "mac": CAPTURES / "pivot_gone_mac.tsv",
}


def _cases() -> list[str]:
    from capture.pivot_gone_probe import CASES

    return list(CASES)


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_gone_probe import FIELDS, case_file, records

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    source: dict[str, Any] = {
        f: list(c) for f, c in zip(FIELDS, zip(*records(case), strict=True), strict=True)
    }
    return citem.compute_file(path, source, platform=platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_an_item_dropped_where_the_table_points_at_it(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    lines, cells, fields = citem._excel(case, platform)
    if case.startswith("ct_"):  # several subtotals a group: the cells, line by line
        for r in range(len(result.row_lines)):
            for c in range(len(result.column_lines)):
                value = result.values[(r, c, 0)]
                got = str(value) if isinstance(value, ErrorValue) else value
                assert got == cells.get((5 + r, 2 + c)), (r, c)
        assert len(result.row_lines) == len(lines["rowItems"])
    else:
        citem.compare(result, n, columns, lines, cells, fields)
    assert not result.unverified
