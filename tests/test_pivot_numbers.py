"""``GETPIVOTDATA`` with a number for a group of dates (captures ``pivot_numbers``).

``tests/captures/pivot_number_books`` holds the copies Excel for Windows saved: each pivot table
refreshed, the formulas asked in ``Data!H``, and in ``Pivot!D`` those Excel wrote itself when a
person's keys pointed at the table's cells.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).parent / "captures"
BOOKS = sorted((CAPTURES / "pivot_number_books").glob("*.xlsx"))
FILES = {
    "windows": CAPTURES / "windows" / "pivot_numbers.tsv",
    "mac": CAPTURES / "pivot_numbers_mac.tsv",
    "german windows": CAPTURES / "windows" / "german_pivot_numbers.tsv",
    "german mac": CAPTURES / "german_pivot_numbers_mac.tsv",
}
BEFORE = {"g_d", "g_q", "g_y"}
"""The tables with no date before the first group where Excel answers ``"<"`` with the first
group; elsewhere, and here, it is ``#REF!`` (QUIRKS.md)."""


def _rows(name: str, kind: str) -> list[list[str]]:
    lines = FILES[name].read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return [row for row in rows if row[1] == kind]


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("path", BOOKS, ids=lambda p: p.stem)
def test_a_number_finds_the_group_excel_finds(path: Path, platform: str) -> None:
    book = xlrecalc.load(path, platform=platform, recalc_on_load="full")
    asked = [row for row in _rows(platform, "get") if row[0] == path.stem]
    assert asked
    for k, (_, _, formula, _, value) in enumerate(asked, 2):
        assert (book.formula(f"Data!H{k}") or "").replace(" ", "") == "=" + formula.replace(" ", "")
        got = book.value(f"Data!H{k}")
        same = str(got) == str(ast.literal_eval(value))
        assert same != ('"<"&' in formula and path.stem in BEFORE), (formula, got, value)
    assert not book.report.unsupported


def test_the_formulas_excel_writes_are_computed() -> None:
    kept = {}
    for path in BOOKS:
        book = xlrecalc.load(path, recalc_on_load="full")
        kept |= {(path.stem, cell): book.value(f"Pivot!{cell}") for cell in ("D4", "D5", "D6")}
    written = _rows("windows", "pointed")
    assert len(written) == 3 * len(BOOKS)
    assert sum("GETPIVOTDATA" in row[3] for row in written) >= 27
    for case, _, cell, formula, value in written:
        assert kept[case, cell] == ast.literal_eval(value), (case, formula)


def test_the_platforms_and_a_german_excel_find_the_same() -> None:
    held = {name: [(r[0], r[2], r[4]) for r in _rows(name, "get")] for name in FILES}
    assert held["windows"] == held["mac"]
    assert held["german windows"] == held["german mac"]
