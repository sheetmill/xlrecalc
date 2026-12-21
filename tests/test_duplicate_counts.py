"""``xlrecalc.duplicate_counts``: Excel's marks under the duplicate rule, and the same counts as
``equal(..., rule="duplicates")`` over every pair.

Against captures ``cf_duplicates`` and ``cf_duplicate_ranges`` (both platforms): each cell of a
rule's range is marked a duplicate when its count is more than 1, unique when it is at most 1, a
blank neither. Against brute force: random ranges drawn from values that sit at each of the rule's
edges, on both platforms.
"""

from __future__ import annotations

import itertools
import random
import string
from typing import Any

import pytest

import xlrecalc
from xlrecalc import ErrorValue, LimitError
from xlrecalc._compare import COLLATIONS
from xlrecalc._ordering import _frozen

pytest.importorskip("openpyxl")  # capture.cf_display_probe builds its workbook with it
from capture.cf_display_probe import SUITES, TOP, in_range, value_cells

from tests.test_cf_display import NOW, PLATFORMS, _shown, _value

POOL: tuple[Any, ...] = (
    None, "", "a", "A", "ab", "AB", "a-b", "a b", "ss", "ß", "SS", "æ", "ae", "é", "e",
    "a*", "a?", "a~*", "a~~*", "*", "?", "~", "a~", "*b", "ab*",
    1.0, "1", " 1", "1.0", "01", "$1", "100%", 2.0, 0.0, -0.0, "0",
    2.0000000000000044, 2.000000000000005, 2.0000000000000053, 2.000000000000006, 2.00000000000001,
    0.3, 0.30000000000000004, 0.29999999999999993, 1e-300, 1.0000000000000001e-300,
    True, False, "TRUE", "FALSE",
    ErrorValue("#N/A"), ErrorValue("#DIV/0!"), "#N/A", "#n/a", "#DIV/0!", "#CALC!",
    ErrorValue("#CALC!", 14), ErrorValue("#CALC!", 13),
    "1/3/1900", "3E0", "x" * 300,
)  # fmt: skip
"""Values at the rule's edges: case and folding, patterns, number texts, 15-digit neighbors,
logicals and their text, errors and error texts, blanks and empty text."""


def _brute(values: list[Any], platform: str) -> list[int]:
    return [
        sum(xlrecalc.equal(x, y, rule="duplicates", platform=platform) for y in values)
        for x in values
    ]


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("suite", ["cf_duplicates", "cf_duplicate_ranges"])
def test_excel_marks_each_cell_by_its_count(suite: str, platform: str) -> None:
    shown = _shown(platform, suite)
    for k, case in enumerate(SUITES[suite]()):
        row = TOP + k
        inside = in_range(case, row)
        values = dict(zip(value_cells(case, row), map(_value, case.values), strict=True))
        counts = xlrecalc.duplicate_counts([values[r] for r in inside], platform=platform, now=NOW)
        for ref, count in zip(inside, counts, strict=True):
            if values[ref] is None:
                marked = False
            elif case.group == "duplicateValues":
                marked = count > 1
            else:
                marked = count <= 1
            assert shown[ref][8] == str(int(marked)), (case.name, ref, count)


@pytest.mark.parametrize("platform", PLATFORMS)
def test_the_counts_are_equal_s_over_every_pair(platform: str) -> None:
    rng = random.Random(20261220)
    for _ in range(300):
        values = rng.choices(POOL, k=rng.randint(1, 25))
        assert xlrecalc.duplicate_counts(values, platform=platform) == _brute(values, platform)
    values = list(POOL) * 2
    assert xlrecalc.duplicate_counts(values, platform=platform) == _brute(values, platform)


@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_text_key_tells_apart_what_equal_does(platform: str) -> None:
    """``=`` compares two ASCII letters-and-digits texts by case alone: their keys agree."""
    key = COLLATIONS[platform]
    texts = [
        "".join(t)
        for n in (1, 2, 3)
        for t in itertools.product(string.ascii_lowercase + string.digits, repeat=n)
    ]
    assert len({_frozen(key(t)) for t in texts}) == len(texts)


def test_a_blank_counts_zero_and_empty_text_counts_blanks() -> None:
    assert xlrecalc.duplicate_counts([None, "", None, 5]) == [0, 3, 0, 1]
    assert xlrecalc.duplicate_counts([]) == []


def test_distinct_patterns_past_the_limit_are_refused() -> None:
    values = [f"a{k}*" for k in range(10)] + [f"b{k}" for k in range(10)]
    assert xlrecalc.duplicate_counts(values, limit=200) == _brute(values, "windows")
    with pytest.raises(LimitError):
        xlrecalc.duplicate_counts(values, limit=199)
    assert xlrecalc.duplicate_counts([1.0] * 1000 + ["x"] * 1000, limit=0)[0] == 1000


def test_a_large_range_without_patterns_is_linear() -> None:
    values: list[Any] = [float(k % 5000) for k in range(100_000)] + [
        f"t{k % 700}" for k in range(50_000)
    ]
    counts = xlrecalc.duplicate_counts(values, limit=0)
    assert (counts[0], counts[-1]) == (20, 72)  # 0.0 twenty times, t299 72 times
