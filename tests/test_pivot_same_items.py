"""Which item ``GETPIVOTDATA`` finds for a text (capture ``pivot_same_items``)."""

from __future__ import annotations

from pathlib import Path

import pytest

import xlrecalc
from xlrecalc import ErrorValue

CAPTURES = Path(__file__).parent / "captures"
HELD = {
    "windows": CAPTURES / "windows" / "pivot_same_items.tsv",
    "mac": CAPTURES / "pivot_same_items_mac.tsv",
}


ROMAN = {"D8", "F29"}
"""On the Mac the Roman numeral one is ``i`` too, which the lookup here does not follow."""


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_an_item_is_found_by_its_capitals(platform: str) -> None:
    pytest.importorskip("openpyxl")
    wb = xlrecalc.load(CAPTURES / "pivot_same_items.xlsx", platform=platform)
    wb.recalculate()
    rows = [
        line.split("\t")
        for line in HELD[platform].read_text(encoding="utf-8").splitlines()
        if not line.startswith("#")
    ]
    assert len(rows) == 232
    wrong = []
    for cell, asked, kind, value in rows:
        got = wb.value(f"Gets!{cell}")
        want = ErrorValue(value) if kind == "e" else float(value)
        if got != want:
            wrong.append((cell, asked, want, got))
    assert {w[0] for w in wrong} == (ROMAN if platform == "mac" else set())
