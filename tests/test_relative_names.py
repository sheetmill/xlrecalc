"""Defined names with relative references, against Excel (capture ``relative_names``).

A file stores such a name as defined from A1; a cell using it reads it moved to that cell, and a
part moved past the grid's edge goes round to its start (``$B2`` from the last row is row 1, and
``$B1048576`` is the row above).
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

from capture.relative_names_probe import FORMULAS, NAMES
from xlrecalc._engine import Engine

CAPTURES = Path(__file__).with_name("captures")


def _rows(path: Path) -> list[list[str]]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if not line.startswith("#")]


def _cell(ref: str) -> tuple[int, int]:
    letters = ref.rstrip("0123456789")
    col = 0
    for ch in letters:
        col = col * 26 + ord(ch) - 64
    return int(ref[len(letters) :]) - 1, col - 1


@pytest.fixture(scope="module")
def engine() -> Engine:
    data = {f"{chr(64 + c)}{r}": float(100 * r + c) for r in range(1, 13) for c in range(1, 9)}
    sheet = {ref: "=" + formula for ref, formula in FORMULAS.items()}
    e = Engine.from_cells({"S": data, "F": sheet})
    for name, text in NAMES.items():
        e.define_name(name, text)
    e.recalculate()
    return e


@pytest.mark.excel
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_each_formula_gives_excels_value(engine: Engine, platform: str) -> None:
    path = CAPTURES / ("windows" if platform == "windows" else "") / "relative_names.tsv"
    rows = _rows(path)
    assert [ast.literal_eval(r[2]) for r in rows] == list(FORMULAS.values())
    for _kind, ref, _formula, _type, value in rows:
        row, col = _cell(ref)
        got = engine.get(1, row, col)
        assert got == ast.literal_eval(value), ref
        assert type(got) is type(ast.literal_eval(value)), ref


def test_an_edit_reaches_the_cells_using_a_relative_name() -> None:
    """The dependency index moves a name's relative parts to each cell, the wrap included."""
    e = Engine.from_cells(
        {"S": {"B4": 4.0, "B5": 5.0, "C1": "=Above", "C5": "=Here", "C6": "=Above*10"}}
    )
    e.define_name("Here", "S!$B1")
    e.define_name("Above", "S!$B1048576")
    e.recalculate()
    assert (e.get(0, 4, 2), e.get(0, 5, 2)) == (5.0, 50.0)
    e.set_value(0, 3, 1, 7.0)  # B4: C5 reads B5, C6 reads B5 too
    e.set_value(0, 4, 1, 8.0)  # B5
    e.recalculate()
    assert (e.get(0, 4, 2), e.get(0, 5, 2)) == (8.0, 80.0)
