"""``xlrecalc.criterion``: the test ``COUNTIF`` applies to each cell, public.

Each criterion is checked cell by cell against the engine's own ``COUNTIF`` (whose rows the
captures ``criteria`` and ``collate_functions`` hold on both platforms), and against the forms
the AutoFilter rules lean on: wildcards on text only, ``<>`` against numbers and their texts, the
ordered operators.
"""

from __future__ import annotations

import pytest

import xlrecalc
from xlrecalc import ErrorValue
from xlrecalc._engine import Engine
from xlrecalc._report import column_letters

CELLS: list[object] = [
    3.0, "3", " 3", "3.0", "$3", 5.0, 15.0, "15", "apple", "Apple", "apples", "a*", "", None,
    True, False, "TRUE", "=NA()", "=1/0", 46023.0, "1/1/2026", "b?", "ab", "ß", "ss", "æ", "ae",
]  # fmt: skip
CRITERIA = [
    "3", "=3", "<>3", ">3", "<=3", ">=15", "<5", "apple", "=apple", "<>apple", "a*", "*s", "?b",
    "a~*", "=a~*", "<>a*", "", "=", "<>", "TRUE", "<>TRUE", "#N/A", "<>#N/A", "#DIV/0!", ">b",
    "<b", "1/1/2026", ">=1/1/2026", "ß", "æ", "*",
]  # fmt: skip


def _engine(platform: str) -> Engine:
    sheet: dict[str, object] = {}
    for k, v in enumerate(CELLS, 1):
        if v is not None:
            sheet[f"A{k}"] = v
        for j, crit in enumerate(CRITERIA):
            sheet[f"{column_letters(j + 2)}{k}"] = f'=COUNTIF(A{k},"{crit}")'
    e = Engine.from_cells({"S": sheet}, platform=platform)
    e.recalculate()
    return e


def _public(v: object) -> object:
    return {"=NA()": ErrorValue.NA, "=1/0": ErrorValue.DIV0}.get(v, v) if isinstance(v, str) else v


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_it_is_countif_cell_by_cell(platform: str) -> None:
    e = _engine(platform)
    differ = []
    for j, crit in enumerate(CRITERIA):
        test = xlrecalc.criterion(crit, platform=platform)
        for k, v in enumerate(CELLS, 1):
            want = e.get(0, k - 1, j + 1) == 1.0
            if test(_public(v)) != want:
                differ.append((crit, v, want))
    assert not differ


def test_the_forms_the_autofilter_rules_use() -> None:
    begins = xlrecalc.criterion("=1*")
    assert begins("1x")
    assert not begins(123)  # a wildcard matches text cells only
    unequal = xlrecalc.criterion("<>5")
    assert not unequal(5)
    assert unequal("5")  # the text "5" is not the number
    assert unequal(None)
    assert xlrecalc.criterion(">b")("C")  # without case
    assert xlrecalc.criterion(3)(" 3")  # a plain value, as a cell holding it


def test_what_it_refuses() -> None:
    with pytest.raises(TypeError):
        xlrecalc.criterion(object())
    with pytest.raises(TypeError):
        xlrecalc.criterion("a")(object())
    with pytest.raises(ValueError, match="platform must be"):
        xlrecalc.criterion("a", platform="linux")
