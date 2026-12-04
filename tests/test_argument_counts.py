"""Files holding calls with argument counts Excel refuses: capture ``argument_counts``.

Each file holds one formula in E1 over A1 = 1, A2 = 0 and B1:C2 = 1, 2; 3, 4, as another program
writes it (no cached value). Excel for Mac and Excel for Windows refuse the same files (``IF``
with one argument, ``ACCRINTM`` with three): the formula is refused in a file on both platforms.
Each file Excel opens gives Excel's value.
"""

from __future__ import annotations

import ast
import io
from pathlib import Path

import pytest

import xlrecalc
from tests.xlsx_files import package
from xlrecalc._load import refused_in_file

CAPTURES = Path(__file__).with_name("captures")


def _rows(path: Path) -> list[tuple[str, str, bool, object, object]]:
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        if line and not line.startswith("#"):
            key, *rest = line.split("\t")
            formula, opened, value, kind = (ast.literal_eval(x) for x in rest)
            out.append((key, formula, opened, value, kind))
    return out


ROWS = {
    "mac": _rows(CAPTURES / "argument_counts.tsv"),
    "windows": _rows(CAPTURES / "windows" / "argument_counts.tsv"),
}


def _book(formula: str, platform: str) -> xlrecalc.Workbook:
    cells = (
        '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><v>1</v></c><c r="C1"><v>2</v></c>'
        f'<c r="E1"><f>{formula.replace("&", "&amp;").replace("<", "&lt;")}</f></c></row>'
        '<row r="2"><c r="A2"><v>0</v></c><c r="B2"><v>3</v></c><c r="C2"><v>4</v></c></row>'
    )
    return xlrecalc.load(io.BytesIO(package(cells)), platform=platform)


def test_both_platforms_refuse_the_same_files():
    assert [r[:3] for r in ROWS["mac"]] == [r[:3] for r in ROWS["windows"]]
    assert [r[0] for r in ROWS["mac"] if not r[2]] == ["if_true", "if_false", "accrintm_three"]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_file_excel_refuses_is_reported_as_refused(platform):
    for _key, formula, opened, _value, _kind in ROWS[platform]:
        assert (refused_in_file(formula) is None) is opened, formula


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_file_excel_opens_gives_excels_value(platform):
    for _key, formula, opened, value, kind in ROWS[platform]:
        if opened:
            got = _book(formula, platform).value("Data!E1")
            if kind == "e":
                assert isinstance(got, xlrecalc.ErrorValue), formula
                assert str(got) == value, formula
            else:
                assert got == value, formula


def test_what_a_caller_sees():
    book = _book("IF(A1)", "windows")
    assert book.value("Data!E1") is None  # no cached value to keep
    assert dict(book.report.refused) == {xlrecalc.CellRef("Data", 1, 5): "IF with 1 argument"}
