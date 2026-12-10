"""Capture ``pivot_filter_axes``: filters on column fields, beside calculated items, on pages."""

from __future__ import annotations

from pathlib import Path

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_filter_axes.tsv",
    "mac": CAPTURES / "pivot_filter_axes_mac.tsv",
}


def _rows(platform: str) -> list[list[str]]:
    lines = FILES[platform].read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if line and not line.startswith("#")]


def test_the_capture_is_the_same_on_both_platforms() -> None:
    """But the ways to filter a page field, tried on Windows alone."""
    from capture.pivot_filter_axes_probe import ATTEMPTS

    assert [r for r in _rows("windows") if r[0] not in ATTEMPTS] == _rows("mac")


def test_excel_makes_no_filter_on_a_page_field() -> None:
    """Its object model refuses one, and a filtered row field moved to the pages loses its own."""
    from capture.pivot_filter_axes_probe import ATTEMPTS

    found = [r for r in _rows("windows") if r[0] in ATTEMPTS]
    for case in ATTEMPTS:
        tried = [r[3] for r in found if r[0] == case and r[1] == "attempt"]
        assert tried == (["ok", "ok"] if case.startswith("u_move") else ["refused"])
        (pages,) = [r[4] for r in found if r[0] == case and r[1] == "pages"]
        (filters,) = [r[4] for r in found if r[0] == case and r[1] == "filters"]
        assert "<pageField " in pages
        assert filters == "''"
