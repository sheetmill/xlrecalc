"""How Excel moves references on structural edits (capture ``structure_edits``, Excel for Mac).

The evidence for the structural edits the package computes (the reference mover and
``xlrecalc._structure``, public through ``xlrecalc.structure``; ``tests/test_structure.py``
compares them with it). These
tests check that the capture is the generator's (``capture/structure_probe.py``) and hold the rules
it shows, each as Excel wrote the rows, so that a statement of a rule cites rows the capture
holds.
"""

from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path

import pytest
from capture.structure_probe import EDITS, ON_S, ON_T, ON_W

CAPTURE = Path(__file__).with_name("captures") / "structure_edits.tsv"


def _rows() -> list[list[str]]:
    text = CAPTURE.read_text(encoding="utf-8")
    return [line.split("\t") for line in text.splitlines() if line and not line.startswith("#")]


def _by_edit() -> dict[str, list[list[str]]]:
    out: dict[str, list[list[str]]] = defaultdict(list)
    for edit, *rest in _rows():
        out[edit].append(rest)
    return out


BY_EDIT = _by_edit()


def _tagged(edit: str) -> dict[str, tuple[str, str]]:
    """Each tagged formula after the edit: tag -> (sheet!cell, text without its tag)."""
    out = {}
    for kind, sheet, cell, value in BY_EDIT[edit]:
        if kind == "formula":
            found = re.search(r'\+N\("(\w+)"\)', value)
            if found:
                out[found[1]] = (f"{sheet}!{cell}", value.split("|", 1)[1].replace(found[0], ""))
    return out


def _items(edit: str, kind: str) -> dict[tuple[str, str], str]:
    return {(sheet, key): value for k, sheet, key, value in BY_EDIT[edit] if k == kind}


def test_the_capture_is_the_generators():
    header = [
        line[len("# edit: ") :].split("\t")[0]
        for line in CAPTURE.read_text(encoding="utf-8").splitlines()
        if line.startswith("# edit: ")
    ]
    assert header == [e.id for e in EDITS]
    assert list(BY_EDIT) == [e.id for e in EDITS]
    for edit in BY_EDIT:
        assert sum(1 for r in BY_EDIT[edit] if r[0] == "result") == 1, edit
    tags = {t for t, _ in ON_T} | {t for _, t, _ in ON_S} | {t for t, _ in ON_W}
    assert tags | {"sh", "dyn", "arr"} == set(_tagged("none"))


def test_excel_refuses_inserts_through_a_legacy_array_and_off_the_grid():
    refused = {e for e, rows in BY_EDIT.items() if rows[0][3].startswith("refused")}
    assert refused == {"arr_ins_inside", "arr_ins_cell", "edge_ins_row", "edge_ins_col"}


@pytest.mark.parametrize("edit", ["arr_del_inside", "tb_del_header"])
def test_some_deletes_do_nothing_and_raise_nothing(edit):
    # A row deleted through a legacy array or a table's header row: saved, every row unchanged
    assert BY_EDIT[edit][0][3] == "saved"
    assert BY_EDIT[edit][1:] == BY_EDIT["none"][1:]


# (edit, tag) -> the formula's text after the edit, without its tag
RULES = {
    # inserting rows: at a range's first row it moves whole; inside it grows; past its end, none
    ("ins_row_first", "t05"): "SUM(S!B6:B11)",
    ("ins_row_inside", "t05"): "SUM(S!B5:B11)",
    ("ins_row_past", "t05"): "SUM(S!B5:B10)",
    ("ins_row_inside", "t02"): "S!$B$8",  # absolute references move as relative ones do
    ("ins_row_inside", "t15"): "SUM(S!8:8)",
    ("ins_row_inside", "t17"): "SUM(S!B:B)",
    # deleting rows: a deleted cell is #REF!, a range shrinks, a range wholly deleted is #REF!
    ("del_row_inside", "t01"): "S!#REF!",
    ("del_row_inside", "t05"): "SUM(S!B5:B9)",
    ("del_rows_all", "t05"): "SUM(S!#REF!)",
    ("del_rows_over_start", "t05"): "SUM(S!B3:B6)",
    ("del_rows_over_end", "t05"): "SUM(S!B5:B8)",
    ("del_row_inside", "t49"): "_xlfn.SINGLE(S!#REF!)",  # a one-cell range in a legacy formula
    # the grid's edge: a range's end at the last row or column stays there
    ("ins_row_inside", "t27"): "S!#REF!",
    ("ins_row_inside", "t28"): "SUM(S!B1048571:B1048576)",
    ("ins_row_inside", "t31"): "SUM(S!#REF!)",
    ("del_row_inside", "t31"): "SUM(S!B1048575:B1048576)",
    ("ins_col_inside", "t29"): "S!#REF!",
    ("ins_col_inside", "t30"): "SUM(S!XFB5:XFD5)",
    # columns: the same rules
    ("ins_col_first", "t25"): "SUM(S!D5:I10)",
    ("ins_col_inside", "t25"): "SUM(S!C5:I10)",
    ("ins_col_past", "t25"): "SUM(S!C5:H10)",
    ("del_col_first", "t22"): "S!#REF!",
    # cells shifted: a range changes only where the shifted cells span its whole width
    ("ins_cell_down", "t05"): "SUM(S!B5:B11)",
    ("ins_cell_down", "t26"): "SUM(S!B5:H10)",
    ("ins_cell_down", "t50"): "SUM(S!B7:C8)",
    ("ins_cells_width", "t25"): "SUM(S!C5:H11)",
    # what stays as written
    ("ins_row_inside", "t33"): 'INDIRECT("S!B7")',
    ("ins_row_inside", "t34"): "OFFSET(S!B8,1,0)",
    ("ins_row_inside", "w01"): "SUM(S:U!B7)",  # 3-D references: one sheet's edits leave them
    ("ins_row_first", "t32"): "SUM(_xlfn.ANCHORARRAY(S!F6))",
    # renaming: every reference, quoted as the name needs
    ("ren_space", "t01"): "'New Name'!B7",
    ("ren_apostrophe", "t01"): "'O''Brien'!B7",
    ("ren_digits", "t01"): "'2024'!B7",
    ("ren_cell", "t01"): "'A1'!B7",
    ("ren_r1c1", "t01"): "'R1C1'!B7",
    ("ren_plain", "t01"): "Data_1!B7",
    ("ren_apostrophe", "w01"): "SUM('O''Brien:U'!B7)",
    ("ren_space", "t33"): 'INDIRECT("S!B7")',
    # deleting a sheet: #REF! without a sheet; a 3-D range loses an end sheet, keeps a middle one
    ("del_sheet_first", "t01"): "#REF!",
    ("del_sheet_first", "t34"): "OFFSET(#REF!,1,0)",
    ("del_sheet_first", "t37"): "[0]!nS",
    ("del_sheet_first", "w01"): "SUM(T:U!B7)",
    ("del_sheet_last", "w01"): "SUM(S:T!B7)",
    ("del_sheet_middle", "w01"): "SUM(S:U!B7)",
    ("del_sheet_middle", "w02"): "SUM(U:W!B7)",
}


@pytest.mark.parametrize(("edit", "tag"), list(RULES))
def test_excel_moves_references_so(edit, tag):
    assert _tagged(edit)[tag][1] == RULES[edit, tag]


def test_a_shared_formula_stays_shared_where_its_cells_move_alike():
    def shared(edit: str) -> list[tuple[str, str]]:
        return [(c, v) for k, s, c, v in BY_EDIT[edit] if k == "formula" and c.startswith("G")]

    assert shared("ins_row_inside")[0] == ("G5", 't=shared,ref=G5:G11,si=0|B5*2+N("sh")')
    # its master's row deleted: the next cell is the master, with its own text
    assert shared("del_row_first")[0] == ("G5", 't=shared,ref=G5:G9,si=0|B5*2+N("sh")')
    # cells of B shifted below row 6: the group is split, the moved cells written plainly
    assert shared("ins_cell_down")[:3] == [
        ("G5", 't=shared,ref=G5:G6,si=0|B5*2+N("sh")'),
        ("G6", "t=shared,si=0|"),
        ("G7", '|B8*2+N("sh")'),
    ]


def test_names_follow_but_a_relative_one():
    names = _items("ins_row_first", "name")
    assert names["book", "nWB"] == "S!$B$6:$B$11"
    assert names["S", "_xlnm.Print_Titles"] == "S!$6:$6"
    assert names["book", "nRel"] == "S!B7"  # a name holding a relative reference is not moved
    gone = _items("del_sheet_first", "name")
    assert gone["book", "nWB"] == "#REF!"
    assert gone["book", "nS"] == "#REF!"  # the deleted sheet's own name, now the book's


def test_formats_and_validation_grow_at_a_ranges_end_where_formulas_do_not():
    assert _items("ins_row_past", "cf")["S", "B5:B11"] == "B5>$C$5"
    assert _items("ins_row_past", "dv")["S", "B5:B11"] == "$C$5:$C$10"
    assert _tagged("ins_row_past")["t05"][1] == "SUM(S!B5:B10)"
    assert _items("ins_row_inside", "cf_x14")["T", "D60"] == "S!$B$8>0"
    assert _items("del_sheet_first", "cf_x14")["T", "D60"] == "#REF!>0"
    assert _items("del_sheet_first", "dv_x14")["T", "D61"] == "#REF!"


def test_tables_grow_inside_and_at_their_first_data_row_only():
    assert _items("tb_ins_first", "table")["S", "Tb"] == "J30:K37"
    assert _items("tb_ins_inside", "table")["S", "Tb"] == "J30:K37"
    assert _items("tb_ins_past", "table")["S", "Tb"] == "J30:K36"
    assert _items("tb_del_data", "table")["S", "Tb"] == "J30:K31"


def test_hyperlink_locations_are_never_rewritten():
    for edit in ("ins_row_first", "del_rows_all", "ren_space", "del_sheet_first"):
        assert _items(edit, "hyperlink")["T", "D62"] == "S!B7", edit


def test_chart_series_follow_and_become_ref_with_their_sheet():
    assert _items("ins_row_inside", "series")["T", "1"] == "S!$C$5:$C$11|S!$B$5:$B$11"
    assert _items("ren_cell", "series")["T", "1"] == "'A1'!$C$5:$C$10|'A1'!$B$5:$B$10"
    assert _items("del_sheet_first", "series")["T", "1"] == "#REF!"


def test_drawings_move_by_their_edit_as():
    before, after = _items("ins_col_past", "anchor"), _items("none", "anchor")
    assert after["S", "1:twoCellAnchor:"] == "from:15,5 to:18,11"
    assert before["S", "1:twoCellAnchor:"] == "from:16,5 to:19,11"  # moved
    assert before["S", "2:twoCellAnchor:oneCell"] == "from:19,5 to:22,11"  # moved
    assert before["S", "3:twoCellAnchor:absolute"] == "from:21,5 to:24,11"  # kept
    inside = _items("ins_row_inside", "anchor")
    assert inside["S", "1:twoCellAnchor:"] == "from:15,5 to:18,12"  # resized
    assert inside["S", "2:twoCellAnchor:oneCell"] == "from:18,5 to:21,11"  # not resized
