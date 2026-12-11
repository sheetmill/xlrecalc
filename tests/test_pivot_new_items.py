"""New items beside hidden ones: ``compute`` against ``pivot_new_items``.

Each case's workbook before the refresh gives ``compute``'s input, its source rewritten; Excel's
refreshed copy gives every line, value and field item (both platforms).
"""

from __future__ import annotations

import dataclasses
import functools
from pathlib import Path

import pytest

from tests import test_pivot_citem as citem
from xlrecalc.pivot import Field, Item, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_new_items.tsv",
    "mac": CAPTURES / "pivot_new_items_mac.tsv",
}


def _cases() -> list[str]:
    from capture.pivot_new_items_probe import CASES

    return list(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_new_items_beside_hidden_ones(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from capture.pivot_new_items_probe import case_file, source

    monkeypatch.setattr(citem, "FILES", FILES)
    path = tmp_path / f"{case}.xlsx"
    case_file(case, path)
    if case.startswith("slicer"):  # as a caller reading the file says
        told = functools.partial(dataclasses.replace, hidden_by_slicer=True)
        monkeypatch.setattr(
            citem,
            "compute",
            lambda source, *, fields, items, **given: compute(
                source,
                items=items,
                fields={**fields, **{n: told(fields.get(n, Field())) for n in items}},
                **given,
            ),
        )
    result, n, columns = citem.compute_file(path, source(case), platform=platform)
    citem.compare(result, n, columns, *citem._excel(case, platform))


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_a_second_refresh_changes_nothing(platform: str) -> None:
    again = [r.split("\t") for r in citem._body(FILES[platform]) if "\tagain\t" in r]
    assert [(r[0], r[-1]) for r in again] == [(case, "'same'") for case in _cases()]


def test_a_new_region_counts_where_the_field_includes_new_items() -> None:
    source = {"Region": ["East", "North", "West", "South"], "Amount": [1.0, 2.0, 4.0, 100.0]}
    items = [Item("East"), Item("North", shared=1), Item("West", shared=2, hidden=True)]
    for include, total in ((False, 3.0), (True, 103.0)):
        result = compute(
            source, rows=["Region"], values=[("Amount", "sum")], items={"Region": items},
            shared_items={"Region": ["East", "North", "West"]},
            fields={"Region": Field(include_new_items=include)},
        )  # fmt: skip
        assert result.values[(len(result.row_lines) - 1, 0, 0)] == total
