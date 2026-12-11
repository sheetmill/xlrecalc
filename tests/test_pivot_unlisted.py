"""Pivot tables whose file lists no items for a field, against capture ``pivot_unlisted``.

Excel's refresh lists them as the source first shows them. ``compute`` sorts a field given no items,
as Excel does one just put on the table, so a caller gives such a field its values in that order
(``compute``'s ``items``). The second refresh, over other records, goes on from the first's items.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest
from capture.pivot_unlisted_probe import CASES, FIELDS, NEXT, RECORDS, case_file

from tests import test_pivot_citem as citem
from xlrecalc.pivot import Item, PivotResult, compute, identity

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_unlisted.tsv",
    "mac": CAPTURES / "pivot_unlisted_mac.tsv",
}


def _source(records: list[tuple[Any, ...]]) -> dict[str, list[Any]]:
    columns = zip(*records, strict=True)
    return {name: list(column) for name, column in zip(FIELDS, columns, strict=True)}


def _first_seen(column: list[Any]) -> list[Item]:
    first: dict[Any, Any] = {}
    for value in column:
        first.setdefault(identity(value), value)
    return [Item(value) for value in first.values()]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(CASES))
def test_items_a_file_does_not_list(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(citem, "FILES", FILES)
    calls: list[dict[str, Any]] = []

    def listed(source: Any, *, items: Any, **given: Any) -> PivotResult:
        axes = (*given["rows"], *given["columns"], *given["pages"])
        items = {name: items.get(name) or _first_seen(source[name]) for name in axes}
        calls.append(given)
        return compute(source, items=items, **given)

    monkeypatch.setattr(citem, "compute", listed)
    path = tmp_path / f"{case}.xlsx"
    case_file(case, path)
    result, n, columns = citem.compute_file(path, _source(RECORDS), platform=platform)
    _compare(case, case, result, n, columns, platform)
    given = {**calls[0], "shared_items": result.shared_items}
    after = {name: [citem._value(v) for v in column] for name, column in _source(NEXT).items()}
    result = compute(after, items=result.items, **given)
    _compare(case, f"{case}.next", result, n, columns, platform)


def _compare(
    case: str, copy: str, result: PivotResult, n: int, columns: list[str], platform: str
) -> None:
    lines, cells, fields = citem._excel(copy, platform)
    if not CASES[case][0]:  # no row fields: the one row is the total, which the file calls data
        lines["rowItems"] = [("grand", (), 0)]
    citem.compare(result, n, columns, lines, cells, fields)


def test_both_platforms_agree() -> None:
    assert citem._body(FILES["windows"]) == citem._body(FILES["mac"])
