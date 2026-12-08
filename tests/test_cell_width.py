"""``CELL("width")`` under eight Normal fonts (capture ``cell_width``).

Each workbook of the probe is recalculated by the engine for the platform of the capture, and
every formula's value compared with Excel's: the width through xlformat's column model, rounded
half up, and whether the column has no width of its own.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).with_name("captures")


def _values(path: Path) -> dict[tuple[str, str], object]:
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return {(r[0], r[1]): ast.literal_eval(r[4]) for r in rows}


def test_the_platforms_differ_only_in_widths() -> None:
    mac = _values(CAPTURES / "cell_width.tsv")
    windows = _values(CAPTURES / "windows" / "cell_width.tsv")
    assert mac.keys() == windows.keys()
    differ = [k for k in mac if mac[k] != windows[k]]
    assert differ
    assert all(k[1].endswith("1") for k in differ)  # the width, never the default flag


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_engine_gives_what_excel_gives(tmp_path: Path, platform: str) -> None:
    pytest.importorskip("openpyxl")  # the probe builds its workbooks with openpyxl
    from capture.cell_width_probe import BOOKS, build, formulas

    path = CAPTURES / ("cell_width.tsv" if platform == "mac" else "windows/cell_width.tsv")
    want = _values(path)
    got: dict[tuple[str, str], object] = {}
    for book in BOOKS:
        src = tmp_path / f"{book}.xlsx"
        build(src, book)
        wb = xlrecalc.load(src, platform=platform)
        wb.recalculate()
        assert not wb.report.unsupported
        got.update({(book, c): wb.value(f"w!{c}") for c, _ in formulas()})
    assert list(got) == list(want)
    differ = [k for k in want if got[k] != want[k]]
    assert not differ, [(k, got[k], want[k]) for k in differ[:10]]


def test_a_font_xlformat_does_not_measure_is_reported(tmp_path: Path) -> None:
    pytest.importorskip("openpyxl")
    from capture.cell_width_probe import _set_normal_font, build

    build(tmp_path / "calibri.xlsx", "calibri_11")
    _set_normal_font(tmp_path / "calibri.xlsx", tmp_path / "unknown.xlsx", "No Such Face", 11.0)
    wb = xlrecalc.load(tmp_path / "unknown.xlsx")
    wb.recalculate()
    assert wb.report.unsupported
