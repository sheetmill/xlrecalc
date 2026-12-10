"""Capture ``pivot_citem_dates``: date filters beside calculated items."""

from __future__ import annotations

import ast
from pathlib import Path

from tests import test_pivot_citem as citem

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_citem_dates.tsv",
    "mac": CAPTURES / "pivot_citem_dates_mac.tsv",
}


def test_the_capture_is_the_same_on_both_platforms() -> None:
    assert citem._body(FILES["windows"]) == citem._body(FILES["mac"])


def test_excel_drops_a_date_filter_on_the_calculated_item_s_own_field() -> None:
    from capture.pivot_citem_dates_probe import CASES

    for row in citem._body(FILES["windows"]):
        case, kind, _, _, value = row.split("\t")
        if kind == "filters":
            dropped = CASES[case][0] not in ("rc", "ri") and CASES[case][2] is not None
            assert (ast.literal_eval(value) == "") == dropped, case
