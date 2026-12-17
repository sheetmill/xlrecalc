"""A pivot table's place under edits of rows, columns and cells, and other faults a caller met.

A pivot table's cells are its location and its report filters' cells above it: Excel deletes the
table with an edit that takes all of them and makes none that takes part of them (xlcraft's capture
``overwrites``, both platforms: its cases by name below, on its base's table). ``refusal`` refuses
the second; for the first, and for a deleted sheet, ``edit_pivot_table`` gives ``None``.
"""

from __future__ import annotations

import re

import pytest

from xlrecalc import structure
from xlrecalc.structure import Edit

TABLE = (
    b'<pivotTableDefinition><location ref="B4:E9" firstHeaderRow="1" firstDataRow="2" '
    b'firstDataCol="1" rowPageCount="1" colPageCount="1"/></pivotTableDefinition>'
)


@pytest.mark.parametrize(
    ("case", "edit", "whole"),
    [
        ("gone_rows", Edit.delete_rows("Pivot", 1, 12), True),
        ("gone_exact", Edit.delete_rows("Pivot", 2, 8), True),
        ("gone_body", Edit.delete_rows("Pivot", 4, 6), False),
        ("gone_body_and_gap", Edit.delete_rows("Pivot", 3, 8), False),
        ("gone_filter", Edit.delete_rows("Pivot", 2, 1), False),
        ("gone_columns", Edit.delete_columns("Pivot", 2, 4), True),
        ("gone_columns_part", Edit.delete_columns("Pivot", 2, 2), False),
        ("gone_cells", Edit.delete_rows("Pivot", 1, 12, span=(1, 7)), True),
        ("gone_cells_body", Edit.delete_columns("Pivot", 2, 4, span=(4, 9)), False),
    ],
)
def test_a_deletion_of_a_whole_table_deletes_it_and_one_of_part_is_refused(
    case: str, edit: Edit, whole: bool
) -> None:
    reason = structure.refusal(edit, b"<worksheet/>", [], [TABLE])
    if whole:  # with its report filters' rows or columns, or cells across all of it
        assert reason is None, case
        assert structure.edit_pivot_table(TABLE, edit) is None, case
    else:
        assert reason is not None, case
        assert reason.code.endswith(".pivot_table")
        assert reason.message.startswith("an edit through")


def test_a_deleted_sheet_deletes_its_tables() -> None:
    edit = Edit.delete_sheet("Pivot", ["Pivot", "Data"])
    assert structure.refusal(edit, b"<worksheet/>", [], [TABLE]) is None
    assert structure.edit_pivot_table(TABLE, edit) is None


@pytest.mark.parametrize(
    "edit",
    [
        Edit.delete_rows("Pivot", 1),  # above its filters: it moves up
        Edit.delete_columns("Pivot", 1),  # before it: it moves left
        Edit.delete_rows("Pivot", 11, 3),  # below it
        Edit.rename_sheet("Pivot", "Other"),
    ],
)
def test_an_edit_that_leaves_the_table_gives_its_part(edit: Edit) -> None:
    assert structure.refusal(edit, b"<worksheet/>", [], [TABLE]) is None
    assert isinstance(structure.edit_pivot_table(TABLE, edit), bytes)


@pytest.mark.parametrize(
    ("edit", "where"),
    [
        (Edit.insert_rows("S", 2), "A4"),
        (Edit.insert_rows("S", 4), "A3"),
        (Edit.delete_rows("S", 1), "A2"),
    ],
)
def test_a_table_of_one_cell_moves_and_is_never_a_failure(edit: Edit, where: str) -> None:
    one = (
        b'<pivotTableDefinition><location ref="A3" firstHeaderRow="1" firstDataRow="1" '
        b'firstDataCol="1"/></pivotTableDefinition>'
    )
    assert structure.refusal(edit, b"<worksheet/>", [], [one]) is None
    moved = re.search(rb'ref="([^"]*)"', structure.edit_pivot_table(one, edit))
    assert moved is not None
    assert moved[1] == where.encode()


def test_a_range_a_dynamic_array_loses_is_ref_without_an_intersection() -> None:
    sheet = (
        b'<worksheet><sheetData><row r="5"><c r="B5" cm="1"><f t="array" ref="B5:B7">A1:A3</f>'
        b'</c><c r="C5"><f>A1:A3</f></c></row></sheetData></worksheet>'
    )
    made = structure.edit_sheet(sheet, Edit.delete_rows("S", 1, 3), sheet="S", edited=True)
    assert re.findall(rb"<f[^>]*>([^<]*)</f>", made) == [b"#REF!", b"_xlfn.SINGLE(#REF!)"]
