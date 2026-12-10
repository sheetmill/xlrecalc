"""Capture ``pivot_group_breaks``: groupings a refresh removes."""

from __future__ import annotations

import ast
from pathlib import Path

from tests import test_pivot_citem as citem

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_group_breaks.tsv",
    "mac": CAPTURES / "pivot_group_breaks_mac.tsv",
}


def _cases() -> list[str]:
    from capture.pivot_group_breaks_probe import CASES

    return list(CASES)


def test_the_parts_lose_the_groups() -> None:
    """What a writer gives: no field of groups in the cache or the table, no ``fieldGroup``."""
    for platform in FILES:
        rows = [r.split("\t") for r in citem._body(FILES[platform])]
        for case in _cases():
            if case == "g_my_range_number":
                continue
            own = [(r[1], ast.literal_eval(r[4])) for r in rows if r[0] == case and r[4]]
            caches = [x for kind, x in own if kind == "cacheField"]
            assert len(caches) == len([x for kind, x in own if kind == "pivotField"])
            assert len(caches) == (3 if case.startswith("auto") else 4)
            assert not any("fieldGroup" in x for x in caches)
            assert [x for kind, x in own if kind == "again"] == ["same"]
