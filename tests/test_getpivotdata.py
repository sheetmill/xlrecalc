"""GETPIVOTDATA over the pivot tables of a workbook Excel for Windows saved (xlio's capture
``pivot_read``, made at xlio's ``7a827e4``, the same values on both platforms).

``tests/captures/pivot_read.xlsx`` is that workbook: four pivot tables (``P1``: rows and
columns; ``P2``: two row fields and two data fields across, the second named "Count of
Amount2" by Excel; ``P3``: a page field showing every item; ``P4``: a count) and ten
GETPIVOTDATA formulas in ``Gets!A1:A10``. The engine computes them from the pivot tables'
definitions and their cells.
"""

from __future__ import annotations

from pathlib import Path

import pytest

import xlrecalc
from xlrecalc import ErrorValue

BOOK = Path(__file__).with_name("captures") / "pivot_read.xlsx"
EXCEL = [
    ('GETPIVOTDATA("Amount",P1!$A$3,"Region","East","Quarter",1)', 10.0),
    ('GETPIVOTDATA("Amount",P1!$A$3)', 780.0),
    ('GETPIVOTDATA("Sum of Amount",P1!$A$3,"Region","West")', 280.0),
    ('GETPIVOTDATA("Amount",P1!$A$3,"region","EAST","Quarter","2")', 140.0),
    ('GETPIVOTDATA("Amount",P1!$A$3,"Region","South")', ErrorValue.REF),
    ('GETPIVOTDATA("Sum of Amount",P2!$A$3,"Region","East","Item","apples")', 200.0),
    ('GETPIVOTDATA("Count of Amount",P2!$A$3,"Region","East")', ErrorValue.REF),
    ('GETPIVOTDATA("Amount",P3!$A$3,"Item","pears")', 240.0),
    ('GETPIVOTDATA("Item",P4!$A$3,"Region","North")', 3.0),
    ('GETPIVOTDATA("Amount",P1!$A$3,"Quarter",4)', 270.0),
]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_engine_gives_what_excel_gives(platform: str) -> None:
    wb = xlrecalc.load(BOOK, platform=platform)
    wb.recalculate(full=True)
    for k, (formula, want) in enumerate(EXCEL, 1):
        shown = wb.formula(f"Gets!A{k}")
        assert shown is not None
        assert shown.replace("'", "") == "=" + formula  # the file quotes a sheet named like a cell
        assert wb.value(f"Gets!A{k}") == want, formula
    assert not wb.report.unsupported


def test_what_the_capture_does_not_decide_is_reported(tmp_path: Path) -> None:
    wb = xlrecalc.load(BOOK)
    wb.set_formula("Gets!B1", '=GETPIVOTDATA("Amount",P3!$A$3,"Quarter",1)')  # a page field
    wb.set_formula("Gets!B2", '=GETPIVOTDATA("Amount",P2!$A$3,"Item","apples")')  # a gap
    wb.set_formula("Gets!B3", '=GETPIVOTDATA("Amount",Gets!$C$1)')  # no pivot table there
    wb.recalculate()
    assert wb.value("Gets!B3") == ErrorValue.REF
    assert wb.report.unsupported["GETPIVOTDATA of a pivot table the capture does not decide"] == 2
