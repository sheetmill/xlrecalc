"""Cells a file stores as ISO 8601 dates (``t="d"``), against Excel (capture ``iso_dates``).

Excel reads a date from 1900 on as its serial (its February 29, 1900 too) and a time alone as its
fraction of a day; a date before 1900 is ``#VALUE!``.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

from capture.iso_dates_probe import ACCEPTED, REFUSED, TEXTS
from tests.xlsx_files import package
from xlrecalc._load import load
from xlrecalc._values import ErrorValue

CAPTURES = Path(__file__).with_name("captures")


def _book(tmp_path: Path) -> Path:
    rows = []
    for r, text in enumerate(ACCEPTED, 1):
        cells = f'<c r="A{r}" t="d"><v>{text}</v></c>'
        for col, formula in (("B", f"A{r}*1"), ("C", f"ISNUMBER(A{r})"), ("D", f"ISTEXT(A{r})")):
            cells += f'<c r="{col}{r}"><f>{formula}</f></c>'
        rows.append(f'<row r="{r}">{cells}</row>')
    path = tmp_path / "iso.xlsx"
    path.write_bytes(package("".join(rows)))
    return path


@pytest.mark.excel
@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_each_cell_holds_excels_value(tmp_path: Path, platform: str) -> None:
    path = CAPTURES / ("windows" if platform == "windows" else "") / "iso_dates.tsv"
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    refused = [ast.literal_eval(r[1]) for r in rows if r[0] == "refused"]
    assert refused == list(REFUSED)
    assert set(ACCEPTED) | set(REFUSED) == set(TEXTS)
    engine = load(str(_book(tmp_path)), recalc_on_load="full", platform=platform)
    engine.recalculate(full=True)
    cells = [r for r in rows if r[0] == "cell"]
    assert len(cells) == 4 * len(ACCEPTED)
    for _kind, ref, _shown, kind, value in cells:
        expected = ast.literal_eval(value)
        got = engine.get(0, int(ref[1:]) - 1, ord(ref[0]) - 65)
        if kind == "e":
            assert got == ErrorValue(expected), ref
        else:
            assert got == expected, ref
            assert type(got) is type(expected), ref
