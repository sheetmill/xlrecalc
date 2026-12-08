"""``EUROCONVERT`` against Excel for Windows with its add-in loaded (capture
``windows/euroconvert_typed``), each call as the file holds it (``[1]!EUROCONVERT``)."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc
from xlrecalc import ErrorValue

CAPTURE = Path(__file__).with_name("captures") / "windows" / "euroconvert_typed.tsv"


def _rows() -> list[tuple[str, str, str, str]]:
    out = []
    for line in CAPTURE.read_text(encoding="utf-8").splitlines():
        if line.startswith("cell\t"):
            _, where, formula, kind, value = line.split("\t")
            out.append((where, ast.literal_eval(formula), kind, ast.literal_eval(value)))
    return out


def test_every_call_is_held_as_one_into_the_addins_workbook() -> None:
    rows = _rows()
    assert len(rows) == 150
    assert all(f.startswith("[1]!EUROCONVERT(") for _, f, _, _ in rows)
    links = [ln for ln in CAPTURE.read_text(encoding="utf-8").splitlines() if ln.startswith("link")]
    assert {ast.literal_eval(ln.split("\t")[2]) for ln in links} == {"EUROTOOL.XLAM"}


@pytest.mark.parametrize(("where", "formula", "kind", "value"), _rows(), ids=lambda x: str(x)[:40])
def test_each_value_is_excels(where: str, formula: str, kind: str, value: object) -> None:
    got = xlrecalc.evaluate(formula, platform="windows")
    expected = ErrorValue(value) if kind == "e" else value
    assert got == expected, (where, formula)


def test_the_name_alone_is_not_the_addins() -> None:
    assert xlrecalc.evaluate('=EUROCONVERT(1,"DEM","EUR")', platform="windows") == ErrorValue.NAME
    assert xlrecalc.evaluate('=EUROCONVERT(1,"DEM","EUR")', platform="mac") == ErrorValue.NAME


def test_written_in_the_file_every_call_is_name_error_with_the_addin_loaded() -> None:
    family = CAPTURE.with_name("euroconvert_family.tsv")
    rows = [ln.split("\t") for ln in family.read_text(encoding="utf-8").splitlines()]
    rows = [r for r in rows if r[0] == "euroconvert_family"]
    assert len(rows) == 150
    for r in rows:
        assert (r[5], r[6]) == ("e", "#NAME?")
        assert xlrecalc.evaluate(r[3], platform="windows") == ErrorValue.NAME
