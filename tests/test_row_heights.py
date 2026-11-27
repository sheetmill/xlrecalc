"""A row of zero custom height is hidden: SUBTOTAL against Excel (capture ``row_heights``).

The probe's workbook (``capture/row_heights_probe.py``) is read as a file, so the rows' heights and
hidden flags come through the reader. ``AGGREGATE`` is not computed: its rows are reported.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).with_name("captures")


def _rows(path: Path) -> list[list[str]]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if not line.startswith("#")]


CASES = [
    (platform, row)
    for platform, path in (
        ("mac", CAPTURES / "row_heights.tsv"),
        ("windows", CAPTURES / "windows" / "row_heights.tsv"),
    )
    for row in _rows(path)
]


def _expected(kind: str, text: str) -> object:
    value = ast.literal_eval(text)
    return xlrecalc.ErrorValue(value) if kind == "e" else value


@pytest.fixture(scope="module")
def workbook(tmp_path_factory: pytest.TempPathFactory) -> xlrecalc.Workbook:
    pytest.importorskip("openpyxl")
    from capture.row_heights_probe import build

    path = tmp_path_factory.mktemp("row_heights") / "row_heights.xlsx"
    build(path)
    return xlrecalc.load(path, recalc_on_load="always")


@pytest.mark.excel
@pytest.mark.parametrize(
    ("platform", "row"), CASES, ids=lambda v: v if isinstance(v, str) else ast.literal_eval(v[1])
)
def test_matches_excel(workbook: xlrecalc.Workbook, platform: str, row: list[str]) -> None:
    number, formula, kind, text = row
    cell = f"R!A{number}"
    if "AGGREGATE" in ast.literal_eval(formula):
        workbook.value(cell)  # the report covers the cells read
        assert xlrecalc.CellRef("R", int(number), 1) in workbook.report.uncomputed
    else:
        assert workbook.value(cell) == _expected(kind, text)


def test_a_zero_height_row_is_hidden_and_a_custom_height_alone_is_not(
    workbook: xlrecalc.Workbook,
) -> None:
    """Rows 3 (zero height), 5 (hidden) and 7 (both) are hidden; row 6 (height 15) is not."""
    assert workbook._engine.sheets[0].hidden_rows == frozenset({2, 4, 6})
