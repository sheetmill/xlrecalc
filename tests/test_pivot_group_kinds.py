"""The kinds of values a grouped column holds before and after a refresh: ``pivot_group_kinds``.

Each case's workbook before the refresh gives ``compute``'s input, the source as the file holds it;
Excel's refreshed copy gives the lines, the values and the items, grouped or no longer.
"""

from __future__ import annotations

import dataclasses
from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from xlrecalc.pivot import PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_group_kinds.tsv",
    "mac": CAPTURES / "pivot_group_kinds_mac.tsv",
}


# A text joining numbers grouped over blanks: Excel for Windows puts it in the last group at the
# first refresh in one run and in the first in another, then, as Excel for Mac does, in the first.
UNSTEADY = {"numbers_t", "numbers_xt", "numbers_te", "numbers_xte", "numbers_tt"}


def _cases() -> list[str]:
    from capture.pivot_group_kinds_probe import CASES

    return list(CASES)


def _source(path: Path) -> dict[str, list[Any]]:
    from capture.pivot_group_kinds_probe import records
    from capture.pivot_keys_probe import Error

    headers, *rows = records(path)
    columns = [[str(v) if isinstance(v, Error) else v for v in c]
               for c in zip(*rows, strict=True)]  # fmt: skip
    return dict(zip(headers, columns, strict=True))


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_group_kinds_probe import case_file

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    return citem.compute_file(path, _source(path), platform=platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_a_grouping_outlives_a_refresh_while_the_kinds_stay(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from capture.pivot_group_kinds_probe import CASES

    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    lines, cells, fields = citem._excel(case, platform)
    parts = [r for r in citem._body(FILES[platform]) if r.startswith(f"{case}\tcacheField")]
    if CASES[case][0] not in ("dates", "dated"):
        assert bool(result.ungrouped) == (not any("rangePr" in r for r in parts))
    if platform == "windows" and case in UNSTEADY:
        assert not result.ungrouped
    elif any(fields.values()):
        citem.compare(result, n, columns, lines, cells, fields)
    else:  # nothing left on the axes: the total alone
        assert [line.kind for line in result.row_lines] == ["grand"]
        assert cells[(4, 1)] == result.values[(0, 0, 0)]


def test_items_gone_are_judged_by_those_with_records(tmp_path: Path) -> None:
    """Texts gone from dates stay missing at the first refresh and go at the second, when the
    items with records are dates alone."""
    first, _, _ = computed("dated_dd", tmp_path, "windows")
    assert [i.value for i in first.items["Key"] if i.missing] == ["a", "b"]
    again = compute(
        _source(tmp_path / "dated_dd.xlsx"), rows=["Key"], values=[("Qty", "sum")],
        items=first.items, shared_items=first.shared_items,
    )  # fmt: skip
    kept = tuple(dataclasses.replace(i, shared=0) for i in first.items["Key"] if not i.missing)
    assert tuple(dataclasses.replace(i, shared=0) for i in again.items["Key"]) == kept
