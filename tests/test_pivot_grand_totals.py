"""Grand totals: capture ``pivot_grand_totals`` names ``compute``'s two flags.

Excel's menu (PivotTable Design > Grand Totals), the PivotTable Options dialog and the object
model (``RowGrand``, ``ColumnGrand``; on the Mac ``row grand`` and ``column grand``) each turned
one Grand Total line off in a copy of the same table; the capture holds the file's attributes and
the cells. Grand totals *for rows* are the column at the right (the file's ``colGrandTotals``),
*for columns* the row at the bottom (``rowGrandTotals``).
"""

from __future__ import annotations

import ast
import json
from pathlib import Path

import pytest

from xlrecalc.pivot import compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_grand_totals.tsv",
    "mac": CAPTURES / "pivot_grand_totals_mac.tsv",
}
# Each case: what Excel was asked, as (grand_totals_for_rows, grand_totals_for_columns).
ASKED = {
    "r_off": (False, False),  # Off for Rows and Columns
    "r_on": (True, True),  # On for Rows and Columns
    "r_rows": (True, False),  # On for Rows Only
    "r_cols": (False, True),  # On for Columns Only
    "d_rows": (False, True),  # "Show grand totals for rows" unchecked
    "d_cols": (True, False),  # "Show grand totals for columns" unchecked
    "o_row": (False, True),  # RowGrand = False
    "o_col": (True, False),  # ColumnGrand = False
    "m_row": (False, True),  # row grand = false (Mac)
    "m_col": (True, False),  # column grand = false (Mac)
}


def _cases() -> list[tuple[str, str]]:
    return [(p, c) for p in FILES for c in ASKED if (c[0] == "m") == (p == "mac")]


def _read(platform: str, case: str) -> tuple[dict[str, str], dict[str, object]]:
    attrs: dict[str, str] = {}
    cells: dict[str, object] = {}
    for line in FILES[platform].read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or not line.startswith(f"{case}\t"):
            continue
        _, kind, where, info, value = line.split("\t")
        if kind == "grand":
            attrs = json.loads(info)
        elif kind == "cell":
            cells[where] = ast.literal_eval(value)
    return attrs, cells


@pytest.mark.parametrize(("platform", "case"), _cases())
def test_the_flags_name_the_lines_excel_keeps(platform: str, case: str) -> None:
    attrs, cells = _read(platform, case)
    for_rows = attrs.get("colGrandTotals") != "0"
    for_columns = attrs.get("rowGrandTotals") != "0"
    assert (for_rows, for_columns) == ASKED[case]
    right = cells.get("D4") == "Grand Total"  # the column at the right, totalling each row
    bottom = cells.get("A8") == "Grand Total"  # the row at the bottom, totalling each column
    assert (right, bottom) == ASKED[case]
    source = {"Region": ["East", "West", "East"], "Item": ["A", "B", "B"], "Qty": [1.0, 2.0, 3.0]}
    result = compute(
        source, rows=["Region"], columns=["Item"], values=[("Qty", "sum")], order="build",
        grand_totals_for_rows=for_rows, grand_totals_for_columns=for_columns,
    )  # fmt: skip
    assert (result.column_lines[-1].kind == "grand") == right
    assert (result.row_lines[-1].kind == "grand") == bottom


def test_the_object_model_writes_the_same_on_both_platforms() -> None:
    for windows, mac in (("o_row", "m_row"), ("o_col", "m_col")):
        assert _read("windows", windows) == _read("mac", mac)
