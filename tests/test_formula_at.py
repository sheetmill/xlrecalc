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
    ("text", "expected"),
    [
        ("IF(TRUE,A1:A3,0)", "@IF(TRUE,A1:A3,0)"),  # the branch as it is, @ before the call
        ("SUM(IF(TRUE,A1:A3,0))", "SUM(IF(TRUE,A1:A3,0))"),
        ("(A1:A3)+1", "(@A1:A3)+1"),
        ("SUM((A1:A3,B1:B3)+1)", "SUM((A1:A3,B1:B3)+1)"),  # a union shows none
        ('CELL("row",A1)', '@CELL("row",A1)'),
        ("_xlfn.XLOOKUP(A1:A3,B1:B3,C1:C3)", "_xlfn.XLOOKUP(@A1:A3,B1:B3,C1:C3)"),
        ("_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)(A1:A3)", "@_xlfn.LAMBDA(_xlpm.x,@_xlpm.x*2)(A1:A3)"),
    ],
)
def test_forms_formulatext_names_decides(text: str, expected: str) -> None:
    assert shown(text) == expected


@pytest.mark.parametrize(
    "text",
    [
        "myName",  # a defined name, without the workbook's names
        "Table1[Col]+1",  # a table, without the workbook's tables
        "IF(TRUE,A1:A3*2,0)",  # a branch computed from a range
        "INDEX(A1:B3,1)",  # one index into two dimensions
        "_xlfn.LET(_xlpm.x,A1,_xlpm.x+1)",  # a LET name taken as a value
        "SUM(_xlfn.LAMBDA(_xlpm.x,_xlpm.x)(A1:A3))",  # a LAMBDA called where a reference goes
        "UNKNOWNFN(A1:A3)",
    ],
)
def test_what_the_capture_does_not_decide_is_reported(text: str) -> None:
    assert at_positions(parse(text).root) is None


def test_names_and_tables_take_their_shapes() -> None:
    from xlrecalc._formula._at import Workbook, at_edits
    from xlrecalc._grammar._structured import TableInfo

    defined = {"one": "Sheet1!$A$1", "many": "Sheet1!$A$1:$A$3", "num": "5", "loop": "loop"}
    table = TableInfo("T", "Sheet1", 0, 4, 3, 5, 1, 0, ("A", "B"))
    one_row = TableInfo("U", "Sheet1", 0, 7, 1, 7, 1, 0, ("A",))
    book = Workbook(
        lambda n: parse(defined[n.casefold()]).root if n.casefold() in defined else None,
        {"t": table, "u": one_row},
    )

    def edited(text: str) -> str | None:
        edits = at_edits(parse(text).root, book)
        if edits is None:
            return None
        for start, end, new in reversed(edits):
            text = text[:start] + new + text[end:]
        return text

    assert edited("One+Many") == "One+@Many"
    assert edited("SUM(Many)+INDEX(Many,2)+Num") == "SUM(Many)+INDEX(Many,2)+Num"
    assert edited("T[A]+SUM(T[A])") == "T[[#This Row],[A]]+SUM(T[A])"
    assert edited("T[#Headers]&T[[#Headers],[A]]") == "@T[#Headers]&T[[#Headers],[A]]"
    assert edited("Loop") is None  # a name naming itself is followed only so deep
    assert edited("U[A]") is None  # a column of one data row
    assert edited("Missing") is None
