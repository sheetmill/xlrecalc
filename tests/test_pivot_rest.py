"""Capture ``pivot_rest``: grouped sorts, filters by computed values and on mixed kinds."""

from __future__ import annotations

from pathlib import Path

from tests import test_pivot_citem as citem

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_rest.tsv",
    "mac": CAPTURES / "pivot_rest_mac.tsv",
}


def _cases() -> list[str]:
    from capture.pivot_rest_probe import CASES

    return list(CASES)


def test_the_second_refresh_changes_nothing() -> None:
    for platform in FILES:
        rows = [r.split("\t") for r in citem._body(FILES[platform])]
        again = {r[0]: r[4] for r in rows if r[1] == "again"}
        assert again == dict.fromkeys(_cases(), "'same'")
