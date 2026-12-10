"""Data > Sort's order and how it moves formulas (capture ``sort_order``, both platforms).

Each order case is sorted with :func:`xlrecalc.sort_key` as its docstring tells a caller to sort
for Data > Sort (one error for all, blanks apart, ties stable) and compared with the order Excel
gave; sheet ``f``'s formulas are compared in ``tests/test_structure_sort.py``.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc
from xlrecalc import ErrorValue

CAPTURES = Path(__file__).with_name("captures")
_FORMULA_VALUES = {"=NA()": ErrorValue.NA, "=1/0": ErrorValue.DIV0, '=""': "", "=FALSE()": False}


def _captured(platform: str) -> dict[tuple[str, str], object]:
    path = CAPTURES / ("sort_order.tsv" if platform == "mac" else "windows/sort_order.tsv")
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return {(r[0], r[1]): ast.literal_eval(r[4]) for r in rows}


def _value(v: object) -> object:
    if isinstance(v, str) and v.startswith("="):
        return _FORMULA_VALUES[v]
    return ErrorValue.NA if v == "#N/A" else v


def _data_sort(values: list[object], platform: str, **options: object) -> list[int]:
    """Positions in the order Data > Sort gives, ascending or (``descending``) not."""
    descending = bool(options.pop("descending", False))

    def key(k: int) -> tuple[object, ...]:
        v = _value(values[k])
        if isinstance(v, ErrorValue):
            v = ErrorValue.NA  # every error ties
        return xlrecalc.sort_key(v, platform=platform, **options)  # type: ignore[arg-type]

    filled = [k for k, v in enumerate(values) if v is not None]
    blanks = [k for k, v in enumerate(values) if v is None]
    return sorted(filled, key=key, reverse=descending) + blanks


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_order_is_excel_s(platform: str) -> None:
    pytest.importorskip("openpyxl")  # the probe builds its workbook with it
    from capture.sort_probe import CASES, MONTHS
    from openpyxl.utils import get_column_letter

    got = _captured(platform)
    for case in CASES:
        if case.second or case.header:
            continue  # two keys and a header: the same key, applied by the caller
        n = len(case.values)
        if case.across:
            ids = [got[(case.sheet, f"{get_column_letter(j)}2")] for j in range(1, n + 1)]
        else:
            ids = [got[(case.sheet, f"B{k}")] for k in range(1, n + 1)]
        options: dict[str, object] = {"descending": case.descending}
        if case.match_case:
            options["case_sensitive"] = True
        if case.custom:
            options["custom_list"] = MONTHS.split(",")
        order = _data_sort(list(case.values), platform, **options)
        assert [int(i) - 1 for i in ids] == order, case.sheet  # type: ignore[call-overload]


def test_case_and_custom_lists() -> None:
    words = ["AB", "ab", "Ab", "aB"]
    assert sorted(words, key=lambda v: xlrecalc.sort_key(v, case_sensitive=True)) == [
        "ab", "aB", "Ab", "AB",
    ]  # fmt: skip
    months = ["Jan", "Feb", "Mar"]
    assert sorted(["x", "mar", 2.0, "JAN", None], key=lambda v: xlrecalc.sort_key(
        v, custom_list=months)) == ["JAN", "mar", 2.0, "x", None]  # fmt: skip
