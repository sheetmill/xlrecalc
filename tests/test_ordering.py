"""``xlrecalc.sort_key``: one key for Excel's order of values, as ``SORT`` has it.

The key is checked against the package's own comparison, which the captures settle (``compare``,
``collate_chars``, ``collate_words``, ``modern`` on both platforms; ``dyn_sort``): for texts and
numbers drawn at random, the key's order is ``<``'s order of text and ``SORT``'s order across
kinds, on the Mac and on Windows.
"""

from __future__ import annotations

import random
from functools import cmp_to_key
from types import SimpleNamespace
from typing import Any

import pytest

import xlrecalc
from xlrecalc import ErrorValue, _letters
from xlrecalc._compare import compare
from xlrecalc._functions._dynamic import _order, _rank
from xlrecalc._quirks import Quirks

PLATFORMS = ("mac", "windows")
ALPHABET = sorted(set("".join(_letters.MAC_ORDER[:120]) + "ABCÉéàÆŒßªº'-ǅǽİẛŉ́̇\x01漢"))


def _texts(seed: int, n: int) -> list[str]:
    rng = random.Random(seed)
    return ["".join(rng.choice(ALPHABET) for _ in range(rng.randint(0, 4))) for _ in range(n)]


@pytest.mark.parametrize("platform", PLATFORMS)
def test_the_key_orders_text_as_the_operators_do(platform: str) -> None:
    texts = _texts(7, 300)
    for a, b in zip(texts, texts[1:] + texts[:1], strict=True):
        ka, kb = xlrecalc.sort_key(a, platform=platform), xlrecalc.sort_key(b, platform=platform)
        assert (ka < kb) == (compare(a, b, "<", platform=platform) is True), (a, b)
        assert (ka == kb) == (compare(a, b, "=", platform=platform) is True), (a, b)


def _sort_order(values: list[Any], platform: str) -> list[Any]:
    """The values in ``SORT``'s ascending order, from the engine's own comparison."""
    ctx = SimpleNamespace(quirks=Quirks.EXCEL, platform=platform, text_order=platform)

    def cmp(a: Any, b: Any) -> int:
        ra, rb = _rank(a), _rank(b)
        return (ra > rb) - (ra < rb) if ra != rb else _order(a, b, ctx)

    return sorted(values, key=cmp_to_key(cmp))


@pytest.mark.parametrize("platform", PLATFORMS)
def test_the_key_sorts_every_kind_as_sort_does(platform: str) -> None:
    rng = random.Random(11)
    errors = [ErrorValue(t) for t in ("#N/A", "#DIV/0!", "#NULL!", "#CALC!", "#PYTHON!")]
    errors.append(ErrorValue("#CALC!", 15))
    values: list[Any] = [
        *_texts(3, 60),
        *(rng.choice([-1.0, 1.0]) * rng.random() * 10 ** rng.randint(-3, 3) for _ in range(40)),
        2.0,
        2.000000000000001,  # equal to 2 by =, not by SORT
        True,
        False,
        *errors,
    ]
    rng.shuffle(values)
    got = sorted(values, key=lambda v: xlrecalc.sort_key(v, platform=platform))
    want = _sort_order(values, platform)
    key = [xlrecalc.sort_key(v, platform=platform) for v in got]
    assert key == [xlrecalc.sort_key(v, platform=platform) for v in want]
    assert [type(v) for v in got[-len(errors) :]] == [ErrorValue] * len(errors)


def test_numbers_are_exact_and_blanks_last() -> None:
    key = xlrecalc.sort_key
    assert key(2.0) < key(2.000000000000001)
    assert key(1) == key(1.0)
    assert key(1e300) < key("") < key(False) < key(True) < key(ErrorValue.NULL) < key(None)
    assert key(ErrorValue.CALC) == key(ErrorValue("#CALC!", 15))  # an error by its text


def test_text_by_the_platform() -> None:
    key = xlrecalc.sort_key
    assert key("Apple") == key("apple")
    assert key("æ", platform="windows") == key("ae", platform="windows")
    assert key("æ", platform="mac") != key("ae", platform="mac")
    assert key("x") == key("x", platform="windows")  # the default


def test_what_is_refused() -> None:
    with pytest.raises(TypeError):
        xlrecalc.sort_key(object())
    with pytest.raises(ValueError, match="platform"):
        xlrecalc.sort_key(1.0, platform="linux")


def test_xlformat_errors_are_cell_values() -> None:
    import xlformat

    na = xlrecalc.ErrorValue.NA.to_xlformat()
    assert isinstance(na, xlformat.ExcelError)
    assert xlrecalc.equal(na, "#N/A", rule="duplicates")
    assert xlrecalc.equal(na, xlrecalc.ErrorValue.NA, rule="duplicates")
    assert xlrecalc.sort_key(na) == xlrecalc.sort_key(xlrecalc.ErrorValue.NA)
