"""CELL's formatting kinds (capture ``cell_format``).

Excel for Mac and Excel for Windows give the same values. The probe's workbook is recalculated by
the engine and every formula's value compared with the capture's.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc
from xlrecalc._cellinfo import format_info

CAPTURES = Path(__file__).with_name("captures")


def _values(path: Path) -> dict[tuple[str, str], object]:
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return {(r[0], r[1]): ast.literal_eval(r[4]) for r in rows}


def test_the_platforms_agree() -> None:
    mac = _values(CAPTURES / "cell_format.tsv")
    assert mac == _values(CAPTURES / "windows" / "cell_format.tsv")


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_engine_gives_what_excel_gives(tmp_path: Path, platform: str) -> None:
    pytest.importorskip("openpyxl")  # the probe builds its workbook with openpyxl
    from capture.cell_format_probe import build, formulas

    path = CAPTURES / ("cell_format.tsv" if platform == "mac" else "windows/cell_format.tsv")
    want = _values(path)
    src = tmp_path / "cell_format.xlsx"
    build(src)
    wb = xlrecalc.load(src, platform=platform)
    wb.recalculate()
    assert [(s, c) for s, c, _ in formulas()] == list(want)
    got = {(s, c): wb.value(f"{s}!{c}") for s, c, _ in formulas()}
    differ = sorted(k for k in want if got[k] != want[k])
    assert not differ, [(k, got[k], want[k]) for k in differ[:10]]
    assert not wb.report.unsupported


@pytest.mark.parametrize(
    "fmt",
    [
        "[$-407]d. mmmm yyyy",  # a locale tag on a date: only the captured ones are known
        "0;;",  # an empty section among others, the first not empty: fine
        "(0);[Red](0)",  # a color and a parenthesis together
    ],
)
def test_what_the_capture_does_not_decide(fmt: str) -> None:
    expected = {"0;;": ("F0", False, False)}
    assert format_info(fmt) == expected.get(fmt)
