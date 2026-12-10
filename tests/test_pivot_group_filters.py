"""Capture ``pivot_group_filters``: filters on grouped fields."""

from __future__ import annotations

from pathlib import Path

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_group_filters.tsv",
    "mac": CAPTURES / "pivot_group_filters_mac.tsv",
}


def test_the_second_refresh_changes_nothing() -> None:
    from capture.pivot_group_filters_probe import CASES

    for path in FILES.values():
        rows = [r.split("\t") for r in path.read_text(encoding="utf-8").splitlines()]
        again = {r[0]: r[4] for r in rows if len(r) == 5 and r[1] == "again"}
        assert again == dict.fromkeys(CASES, "'same'")
