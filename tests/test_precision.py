"""Set precision as displayed (``fullPrecision="0"``): what Excel stores (capture ``precision``).

Excel for Mac and Excel for Windows store the same values. The package follows the flag: the
probe's two books are recalculated by the engine, and every stored value compared with the
capture's, on opening and after A1 is entered.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).with_name("captures")


def _values(path: Path) -> dict[tuple[str, str, str], float]:
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return {(r[0], r[1], r[2]): ast.literal_eval(r[5]) for r in rows}


def test_the_platforms_store_the_same() -> None:
    assert _values(CAPTURES / "precision.tsv") == _values(CAPTURES / "windows" / "precision.tsv")


def test_what_excel_stores() -> None:
    v = _values(CAPTURES / "precision.tsv")
    # Constants are not rounded on opening; one entered is, to its format.
    assert v["on", "open", "A1"] == 1.23456
    assert v["on", "edit", "A1"] == 1.23
    assert v["on", "edit", "D1"] == 1230.0  # its readers see the rounded value
    # A formula's result is stored as displayed, half away from zero, by its decimal digits.
    assert (v["on", "open", "C1"], v["on", "open", "C2"], v["on", "open", "C3"]) == (
        1.23,
        3.0,
        -3.0,
    )
    assert v["on", "open", "C5"] == 1.01  # 1.005 to two places
    assert v["on", "open", "C7"] == 0.13  # 13%
    assert v["on", "open", "C11"] == 1235000.0  # "0," shows thousands
    assert v["on", "open", "C12"] == 2 / 7  # "# ?/?" shows 2/7
    assert v["on", "open", "F1"] == 0.99  # =E1*3, E1 =1/3 shown as 0.33
    # General results keep 15 significant digits; dates, times and text are not rounded.
    assert v["on", "open", "E8"] == 0.333333333333333
    assert v["on", "open", "C10"] == 44000.7512345
    assert v["on", "open", "C17"] == 1.23456
    # Without the flag, nothing is rounded.
    assert v["off", "open", "C1"] == 1.23456
    assert v["off", "open", "E8"] == 1 / 3
    assert v["off", "edit", "A1"] == 1.23456


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_engine_stores_what_excel_stores(tmp_path: Path, platform: str) -> None:
    pytest.importorskip("openpyxl")  # the probe builds its books with openpyxl
    from capture.precision_probe import BOOKS, COLUMNS, EDIT, ROWS, build

    path = CAPTURES / ("precision.tsv" if platform == "mac" else "windows/precision.tsv")
    want = _values(path)
    got: dict[tuple[str, str, str], object] = {}
    for book in BOOKS:
        src = tmp_path / f"{book}.xlsx"
        build(src, precise=book == "off")
        cells = [f"{c}{k}" for k in range(1, len(ROWS) + 1) for c in COLUMNS]
        wb = xlrecalc.load(src, platform=platform)
        wb.recalculate()
        got.update({(book, "open", c): wb.value(f"p!{c}") for c in cells})
        wb.set(f"p!{EDIT[0]}", EDIT[1])
        got.update({(book, "edit", c): wb.value(f"p!{c}") for c in cells})
    assert sorted(k for k in want if got[k] != want[k]) == []
