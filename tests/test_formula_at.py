"""Where a legacy formula's text shows ``@`` (``xlrecalc._formula._at``).

Excel's text for every row of capture ``formulatext_at`` is compared in ``tests/test_captures.py``;
this checks the forms the capture does not decide, which are reported rather than guessed, and the
walk's positions.
"""

from __future__ import annotations

import pytest

from xlrecalc._formula import parse
from xlrecalc._formula._at import at_positions


def shown(text: str) -> str | None:
    positions = at_positions(parse(text).root)
    if positions is None:
        return None
    for p in reversed(positions):
        text = text[:p] + "@" + text[p:]
    return text


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("A1:A3", "@A1:A3"),
        ("Sheet2!A1:A3+B1", "@Sheet2!A1:A3+B1"),
        ("SUM(A1:A3*B1:B3)", "SUM(@A1:A3*@B1:B3)"),
        ("SUMPRODUCT(A1:A3*2)", "SUMPRODUCT(A1:A3*2)"),
        ("A1:A3 A2:A4", "@A1:A3 A2:A4"),
        ("A1:A3 A2:B2", "A1:A3 A2:B2"),  # one cell in common
        ("INDEX(A1:A3,0)+INDEX(A1:A3,2)", "@INDEX(A1:A3,0)+INDEX(A1:A3,2)"),
        ("_xlfn.LET(x,A1:A3,y,x,_xlfn.LET(z,1,y))", None),  # y is bound to a name
        ("_xlfn.LET(x,A1:A3,_xlfn.LET(z,1,z))", "_xlfn.LET(x,A1:A3,_xlfn.LET(z,1,z))"),
        ("OFFSET(A1,0,0,B1)", None),  # a height not written
        ("ROW()", "ROW()"),
    ],
)
def test_positions(text: str, expected: str | None) -> None:
    assert shown(text) == expected


@pytest.mark.parametrize(
    "text",
    [
        "myName",  # a defined name may be a range
        "Table1[Col]+1",
        "IF(TRUE,A1:A3,0)",  # an IF branch taking a range
        "(A1:A3)+1",  # a parenthesized range taken as a value
        "SUM((A1:A3,B1:B3)+1)",
        "INDEX(A1:B3,1)",  # one index into two dimensions
        "CELL(\"row\",A1)",  # captured with a range only
        "_xlfn.XLOOKUP(A1:A3,B1:B3,C1:C3)",  # an array of lookup values
        "UNKNOWNFN(A1:A3)",
    ],
)
def test_what_the_capture_does_not_decide_is_reported(text: str) -> None:
    assert at_positions(parse(text).root) is None
