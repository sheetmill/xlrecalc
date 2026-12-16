"""Exact lookups read through the store's own scan (``_Cells.first_equal``) find what a walk finds.

Random columns and rows of numbers, texts in mixed case, logicals, errors and blanks, searched
with ``MATCH`` type 0, ``VLOOKUP`` and ``HLOOKUP`` exact for values of every kind: each result
equals the one the cell-by-cell walk gives (the scan switched off).
"""

from __future__ import annotations

import io
import random
from xml.sax.saxutils import escape

import pytest

import xlrecalc
from tests.xlsx_files import package
from xlrecalc._engine import _Cells

_TEXTS = ["a", "A", "b", "B", "ab", "AB", "x", "1", "TRUE", "#N/A", ""]
_NUMBERS = ["0", "1", "2", "-1", "1.5", "1E+300"]
_ERRORS = ["#N/A", "#DIV/0!", "#VALUE!"]
_LOOKUPS = ['"a"', '"B"', '"ab"', '"x"', '"1"', '"TRUE"', '"#N/A"', '""',
            "1", "2", "-1", "1.5", "0", "3", "TRUE", "FALSE"]  # fmt: skip


def _cell(ref: str, pick: random.Random) -> str:
    kind = pick.choice(["n", "s", "b", "e", "blank", "blank"])
    if kind == "n":
        return f'<c r="{ref}"><v>{pick.choice(_NUMBERS)}</v></c>'
    if kind == "s":
        text = escape(pick.choice(_TEXTS))
        return f'<c r="{ref}" t="inlineStr"><is><t>{text}</t></is></c>'
    if kind == "b":
        return f'<c r="{ref}" t="b"><v>{pick.choice("01")}</v></c>'
    if kind == "e":
        return f'<c r="{ref}" t="e"><v>{pick.choice(_ERRORS)}</v></c>'
    return ""


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


def _book(seed: int) -> tuple[bytes, list[str]]:
    """A sheet with a column (A1:B30) and a row (C40:AF41) of random values, and lookups."""
    pick = random.Random(seed)
    rows: dict[int, list[str]] = {}
    for r in range(1, 31):
        rows.setdefault(r, []).extend([_cell(f"A{r}", pick), _cell(f"B{r}", pick)])
    for r in (40, 41):
        rows.setdefault(r, []).extend(_cell(f"{_letters(c)}{r}", pick) for c in range(3, 33))
    formulas = []
    for lookup in _LOOKUPS:
        formulas += [
            f"MATCH({lookup},A1:A30,0)",
            f"VLOOKUP({lookup},A1:B30,2,FALSE)",
            f"MATCH({lookup},C40:AF40,0)",
            f"HLOOKUP({lookup},C40:AF41,2,FALSE)",
        ]
    targets = []
    for i, formula in enumerate(formulas, start=1):
        ref = f"AH{i}"
        targets.append(f"Data!{ref}")
        rows.setdefault(i, []).append(f'<c r="{ref}"><f>{escape(formula)}</f></c>')
    data = "".join(
        f'<row r="{r}">{"".join(cells)}</row>' for r, cells in sorted(rows.items()) if cells
    )
    return package(data), targets


def _values(data: bytes, targets: list[str]) -> list[object]:
    book = xlrecalc.load(io.BytesIO(data))
    book.recalculate(full=True)
    return [book.value(t) for t in targets]


@pytest.mark.parametrize("seed", range(40))
def test_the_scan_finds_what_the_walk_finds(seed: int, monkeypatch: pytest.MonkeyPatch) -> None:
    data, targets = _book(seed)
    scanned = _values(data, targets)
    monkeypatch.setattr(_Cells, "first_equal", lambda self, *args: False)
    walked = _values(data, targets)
    assert scanned == walked
    assert any(v != xlrecalc.ErrorValue.NA for v in scanned)  # some lookups find something
