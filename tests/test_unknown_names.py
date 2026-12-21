"""Functions no Excel has, in a file Excel did not save, against Excel (capture ``unknown_names``).

Excel computes such a call as ``#NAME?``, so ``IFERROR`` gives its fallback: the form another
program writes for a function it cannot export, ``IFERROR(__xludf.DUMMYFUNCTION("..."),x)``, is x.
In a file Excel saved the same name is a macro's or an add-in's function, kept and reported.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
from capture._file import text_escape
from capture.unknown_names_probe import FORMULAS

from tests.xlsx_files import package
from xlrecalc._load import load
from xlrecalc._values import ErrorValue

CAPTURES = Path(__file__).with_name("captures")


def _book(tmp_path: Path, excel_saved: bool = False) -> Path:
    cells = []
    for r in range(1, len(FORMULAS) + 1):
        row = f'<c r="A{r}" t="str"><f>{text_escape(FORMULAS[r - 1])}</f><v>cached</v></c>'
        if r <= 3:
            row += f'<c r="B{r}" t="inlineStr"><is><t>{"abc"[r - 1]}</t></is></c>'
        cells.append(f'<row r="{r}">{row}</row>')
    extra = '<fileVersion appName="xl"/>' if excel_saved else ""
    path = tmp_path / "book.xlsx"
    path.write_bytes(package("".join(cells), workbook_extra=extra))
    return path


@pytest.mark.excel
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_each_formula_gives_excels_value(tmp_path: Path, platform: str) -> None:
    path = CAPTURES / ("windows" if platform == "windows" else "") / "unknown_names.tsv"
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    assert [ast.literal_eval(r[2]) for r in rows] == list(FORMULAS)
    engine = load(str(_book(tmp_path)), recalc_on_load="full", platform=platform)
    engine.recalculate(full=True)
    for _kind, ref, _written, _saved, kind, value in rows:
        expected = ast.literal_eval(value)
        got = engine.get(0, int(ref[1:]) - 1, 0)
        if kind == "e":
            assert got == ErrorValue(expected), ref
        else:
            assert got == expected, ref
            assert type(got) is type(expected), ref
    assert not engine.report.uncomputed
    assert any("a function Excel does not know" in label for label in engine.report.unsupported)


def test_in_a_file_excel_saved_the_name_keeps_its_value(tmp_path: Path) -> None:
    engine = load(str(_book(tmp_path, excel_saved=True)), recalc_on_load="full")
    engine.recalculate(full=True)
    assert engine.get(0, 0, 0) == "cached"
    assert engine.report.unsupported["__XLUDF.DUMMYFUNCTION"] == 8
