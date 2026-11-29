"""The order ``SORT`` and ``SORTBY`` give errors, against Excel (capture ``sort_errors``).

The probe's workbook (``capture/sort_errors_probe.py``) is read as a file, so its rich errors come
through the reader. Excel orders errors after numbers, text and logicals, by the usual
``ERROR.TYPE`` of their text (``#PYTHON!`` 19 between ``#BUSY!`` 16 and ``#TIMEOUT!`` 20), and
errors of one text tie whatever their pairs, keeping their order in either direction.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).with_name("captures")
PATHS = {"mac": CAPTURES / "sort_errors.tsv", "windows": CAPTURES / "windows" / "sort_errors.tsv"}


def _rows(path: Path) -> list[list[str]]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if not line.startswith("#")]


@pytest.mark.parametrize("platform", PATHS)
def test_matches_excel(platform: str, tmp_path: Path) -> None:
    pytest.importorskip("openpyxl")
    from capture.sort_errors_probe import FORMULAS, build

    path = tmp_path / "sort_errors.xlsx"
    build(path)
    wb = xlrecalc.load(path, recalc_on_load="always", platform=platform)
    rows = _rows(PATHS[platform])
    assert [ast.literal_eval(r[1]) for r in rows] == FORMULAS
    for number, _, kind, text in rows:
        want = ast.literal_eval(text)
        got = wb.value(f"R!A{number}")
        if kind == "e":
            assert got == xlrecalc.ErrorValue(want), number
        else:
            assert got == want, number


def test_sort_key_gives_the_captured_order() -> None:
    pytest.importorskip("openpyxl")
    from capture.sort_errors_probe import DATA, N

    rows = _rows(PATHS["mac"])
    ascending = [int(float(ast.literal_eval(r[3]))) for r in rows[N : 2 * N]]
    labels = [label for label, _ in DATA]

    def value(label: str) -> object:
        if label.startswith("#"):
            return xlrecalc.ErrorValue(label.split()[0])
        return {"number 5": 5.0, "TRUE": True, "text x": "x"}[label]

    ordered = sorted(range(1, N + 1), key=lambda k: xlrecalc.sort_key(value(labels[k - 1])))
    assert ordered == ascending
