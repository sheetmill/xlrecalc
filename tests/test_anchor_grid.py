"""The anchors' column buckets (``Engine._anchors_meeting``) give every range meeting a box.

Sheets of many legacy array formulas, some wider than the buckets take, asked about random
boxes before and after the buckets are built and after an anchor changes: each answer, filtered
by the box, equals ``_anchor_list`` filtered by the box, in the same order.
"""

from __future__ import annotations

import io
import random

import pytest

import xlrecalc
from tests.xlsx_files import package
from xlrecalc._engine import _GRID_AFTER, _GRID_COLS, Engine


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


def _engine(seed: int) -> Engine:
    """Array formulas on rows 1, 4, 7...: each a few columns wide, or past ``_GRID_COLS``."""
    pick = random.Random(seed)
    rows = []
    for i in range(60):
        r = 1 + 3 * i
        c = pick.randint(1, 200)
        width = pick.choice([1, 1, 2, 3, _GRID_COLS + 5])
        height = pick.choice([1, 2])
        ref = f"{_letters(c)}{r}:{_letters(c + width - 1)}{r + height - 1}"
        rows.append(
            f'<row r="{r}"><c r="{_letters(c)}{r}"><f t="array" ref="{ref}">1</f></c></row>'
        )
    book = xlrecalc.load(io.BytesIO(package("".join(rows))))
    return book._engine


def _meets(entry: tuple[int, int, int, int, int], box: tuple[int, int, int, int]) -> bool:
    a1, b1, a2, b2, _ = entry
    r1, c1, r2, c2 = box
    return a1 <= r2 and r1 <= a2 and b1 <= c2 and c1 <= b2


def _boxes(pick: random.Random) -> list[tuple[int, int, int, int]]:
    out = []
    for _ in range(80):
        r1, c1 = pick.randint(0, 190), pick.randint(0, 280)
        h, w = pick.choice([1, 1, 5, 40]), pick.choice([1, 1, 3, _GRID_COLS + 1, 300])
        out.append((r1, c1, r1 + h - 1, c1 + w - 1))
    return out


@pytest.mark.parametrize("seed", range(10))
def test_the_buckets_give_what_the_list_gives(seed: int) -> None:
    engine = _engine(seed)
    assert len(engine.anchors) == 60
    pick = random.Random(seed)
    for round_ in range(3):
        for box in _boxes(pick):
            expected = [e for e in engine._anchor_list(0) if _meets(e, box)]
            got = [e for e in engine._anchors_meeting(0, *box) if _meets(e, box)]
            assert got == expected, (seed, round_, box)
        assert 0 in engine._anchor_grid  # each round's 80 boxes pass _GRID_AFTER scans
        if round_ == 1:  # an anchor changes: the buckets go, and come back after more scans
            n = next(iter(engine.anchors))
            engine._index_anchor(n)
            assert 0 not in engine._anchor_grid


def test_the_buckets_wait_for_scans() -> None:
    engine = _engine(0)
    for _ in range(_GRID_AFTER - 1):
        engine._anchors_meeting(0, 0, 0, 0, 0)
    assert 0 not in engine._anchor_grid
    engine._anchors_meeting(0, 0, 0, 0, 0)
    assert 0 in engine._anchor_grid
