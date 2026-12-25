"""An exact lookup down a column finds the cell that comparing each cell finds."""

from __future__ import annotations

import random
import sys
from collections import defaultdict

import pytest

from xlrecalc._compare import characters, lookup_equal, spellings
from xlrecalc._engine import Engine

PIECES = [
    *"aAbBzZ09-' ",
    *"éÉèßẞµμ\u017fsKkKİi\u0131\u03c3ςΣłŁжЖ",
    *"\u2019\u2013\u00ad\u00a0\u200d",
    "e\u0301",
    "ss",
    "😀",
]
PLATFORMS = ("mac", "windows")


@pytest.mark.parametrize("platform", PLATFORMS)
def test_spellings_are_all_the_characters_taken_as_one(platform: str) -> None:
    taken = defaultdict(set)
    for code in range(sys.maxunicode + 1):
        taken[characters(chr(code), platform)].add(chr(code))
    for character, found in taken.items():
        assert len(character) == 1
        if len(found) > 1 or character < "\u3000":
            assert spellings(character, platform) == found


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("seed", range(60))
def test_the_first_equal_cell_is_a_walks(seed: int, platform: str) -> None:
    rng = random.Random(seed)

    def text() -> str:
        return "".join(rng.choices(PIECES, k=rng.choice((0, 1, 1, 2, 2, 3))))

    column = [rng.choice((text(), text(), text(), 1.0, True)) for _ in range(150)]
    engine = Engine.from_cells({"S": {f"A{n}": value for n, value in enumerate(column, 1)}})
    lookups = [text() for _ in range(60)] + rng.sample(column, 40)
    for lookup in lookups:
        want = next((n for n, v in enumerate(column) if lookup_equal(lookup, v, platform)), None)
        found = engine.cells.first_equal(0, 0, 0, len(column) - 1, 0, lookup, platform)
        if lookup == "":
            assert found is False  # left to the caller's walk
        else:
            assert found == (None if want is None else (want, 0)), repr(lookup)
