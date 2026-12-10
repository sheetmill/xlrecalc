"""Capture ``pivot_citem_build``: calculated items added to a pivot table just built."""

from __future__ import annotations

from pathlib import Path

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_citem_build.tsv",
    "mac": CAPTURES / "pivot_citem_build_mac.tsv",
}


def _rows(platform: str) -> list[list[str]]:
    lines = FILES[platform].read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if line and not line.startswith("#")]


def test_the_capture_is_the_same_on_both_platforms_and_refreshed_again() -> None:
    from capture.pivot_citem_build_probe import CASES

    rows = _rows("windows")
    assert rows == _rows("mac")
    assert [r[4] for r in rows if r[1] == "again"] == ["'same'"] * len(CASES)
