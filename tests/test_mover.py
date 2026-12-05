"""The reference mover (``xlrecalc._grammar._mover``) against capture ``structure_edits``.

For every edit Excel made, each tagged formula of the unedited base, moved by the mover, is the
text Excel saved, and so is each defined name's. Excel refuses four edits and silently skips two
(``tests/test_structure_edits.py``); whether an edit may be made is the caller's decision, not the
mover's, so those are left out here.
"""

from __future__ import annotations

import re

import pytest
from capture.structure_probe import EDITS, SHEETS

from tests.test_structure_edits import BY_EDIT, RULES, _items, _tagged
from xlrecalc._grammar._mover import MAX_COL, MAX_ROW, Edit, move

SKIPPED = {"arr_del_inside", "tb_del_header"}  # Excel makes no change and raises nothing


def _col(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def to_edit(op: str, sheet: str, target: str) -> Edit:
    """The probe's edit (``structure_edit.applescript``'s arguments) as the mover's."""
    if op == "rename":
        return Edit("rename", sheet, name=target)
    if op == "delete_sheet":
        return Edit("delete_sheet", sheet, sheets=SHEETS)
    sign = 1 if op.startswith("insert") else -1
    if m := re.fullmatch(r"(\d+):(\d+)", target):
        a, b = int(m[1]), int(m[2])
        return Edit("rows", sheet, a, sign * (b - a + 1))
    if m := re.fullmatch(r"([A-Z]+):([A-Z]+)", target):
        a, b = _col(m[1]), _col(m[2])
        return Edit("columns", sheet, a, sign * (b - a + 1))
    m = re.fullmatch(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?", target)
    assert m, target
    c1, r1 = _col(m[1]), int(m[2])
    c2, r2 = (_col(m[3]), int(m[4])) if m[3] else (c1, r1)
    if op in ("insert_down", "delete_up"):
        return Edit("rows", sheet, r1, sign * (r2 - r1 + 1), span=(c1, c2))
    return Edit("columns", sheet, c1, sign * (c2 - c1 + 1), span=(r1, r2))


EDITED = [
    e for e in EDITS if e.id != "none" and BY_EDIT[e.id][0][3] == "saved" and e.id not in SKIPPED
]


def _mover(edit) -> Edit:
    if edit.id == "tb_del_data":
        # Deleting every data row of a table keeps one (Tb J30:K31): rows 32:36 go, row 31 stays
        # emptied, a decision of the table layer, which hands the mover the rows that go.
        return Edit("rows", "S", 32, -5)
    mover = to_edit(edit.op, edit.sheet, edit.target)
    if edit.op == "delete_sheet" and edit.sheet == "S":
        mover = Edit(mover.kind, mover.sheet, sheets=mover.sheets, tables=frozenset({"Tb"}))
    return mover


@pytest.mark.parametrize("edit", EDITED, ids=lambda e: e.id)
def test_every_formula_moves_as_excel_moved_it(edit):
    mover = _mover(edit)
    after = _tagged(edit.id)
    wrong = []
    for tag, (where, text) in _tagged("none").items():
        if tag in ("sh", "arr", "dyn") or tag not in after:  # shared and array: the sheet layer
            continue
        got = move(text, mover, host=where.split("!")[0])
        if got != after[tag][1]:
            wrong.append((tag, text, got, after[tag][1]))
    assert wrong == []


@pytest.mark.parametrize("edit", EDITED, ids=lambda e: e.id)
def test_every_name_moves_as_excel_moved_it(edit):
    mover = _mover(edit)
    after = {name: text for (_, name), text in _items(edit.id, "name").items()}
    wrong = []
    for (_, name), text in _items("none", "name").items():
        if name in after:
            got = move(text, mover, host=None, in_name=True)
            if got != after[name]:
                wrong.append((name, text, got, after[name]))
    assert wrong == []


def test_the_rules_table_is_covered():
    # every captured rule the structure tests hold is reproduced by the test above
    assert {edit for edit, _ in RULES} <= {e.id for e in EDITED}


@pytest.mark.parametrize(
    ("text", "edit", "want"),
    [
        # the grid's edge, both axes
        ("A1048576", Edit("rows", "S", 3, 1), "#REF!"),
        ("A1048570:A1048576", Edit("rows", "S", 3, 2), "A1048572:A1048576"),
        ("A1048576:A1048576", Edit("rows", "S", 3, -1), "A1048575:A1048576"),
        ("XFD1", Edit("columns", "S", 3, 1), "#REF!"),
        ("XFA1:XFD1", Edit("columns", "S", 3, -2), "XEY1:XFD1"),
        # the implicit intersection Excel marks on a range lost in a legacy formula
        ("B7:B8+1", Edit("rows", "S", 7, -2), "_xlfn.SINGLE(#REF!)+1"),
        ("SUM(B7:B8)+1", Edit("rows", "S", 7, -2), "SUM(#REF!)+1"),
        # text, spacing and everything not a moved reference stays as written
        ('IF( B7 >0,"B7",  C9 )', Edit("rows", "S", 1, 1), 'IF( B8 >0,"B7",  C10 )'),
        ("Other!B7+B7", Edit("rows", "S", 1, 1), "Other!B7+B8"),
        ("[1]S!B7+'[x.xlsx]S'!B7", Edit("rows", "S", 1, 1), "[1]S!B7+'[x.xlsx]S'!B7"),
        ("F5#", Edit("rows", "S", 1, 1), "F6#"),
        # quoting on rename, a 3-D prefix quoted whole
        ("S!A1", Edit("rename", "S", name="Q1 2024"), "'Q1 2024'!A1"),
        ("s!A1", Edit("rename", "S", name="T"), "T!A1"),
        ("S:U!A1", Edit("rename", "U", name="it's"), "'S:it''s'!A1"),
    ],
)
def test_moved(text, edit, want):
    assert move(text, edit, host="S") == want


def test_limits():
    assert (MAX_ROW, MAX_COL) == (1_048_576, 16_384)
