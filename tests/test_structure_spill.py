"""Rows, columns and cells inserted or deleted through a dynamic array's spill: ``structure_spill``.

Excel for Mac and Excel for Windows make every edit of the capture, the same on both: a dynamic
array's spill is recomputed, where an edit through part of a legacy array formula is refused. Each
edit, made part by part on Excel's own save of the base, must not be refused, and must leave each
formula, its ``ref`` and its dynamic-array metadata, as Excel wrote them.
"""

from __future__ import annotations

from pathlib import Path

import pytest
from capture.structure_spill_probe import EDITS, items

from tests import test_structure_paste as paste
from tests.test_structure import apply
from xlrecalc import _structure

CAPTURES = paste.CAPTURES
ROWS = {
    "mac": paste._rows(CAPTURES / "structure_spill.tsv"),
    "windows": paste._rows(CAPTURES / "windows" / "structure_spill.tsv"),
}
BASES = {
    "mac": CAPTURES / "structure_spill_base.xlsx",
    "windows": CAPTURES / "windows" / "structure_spill_base.xlsx",
}


def _formulas(rows: list[tuple[str, ...]]) -> list[tuple[str, ...]]:
    return sorted(r for r in rows if r[0] == "formula")


def _sheet_xml(path: Path) -> bytes:
    import zipfile

    with zipfile.ZipFile(path) as z:
        return z.read("xl/worksheets/sheet1.xml")


@pytest.mark.parametrize("platform", paste.PLATFORMS)
@pytest.mark.parametrize("edit", [e for e in EDITS if e.op != "none"], ids=lambda e: e.id)
def test_an_edit_through_a_spill_is_made_as_excel_makes_it(
    platform: str, edit: object, tmp_path: Path
) -> None:
    assert ROWS[platform][edit.id][0] == ("result", "-", "-", "saved")  # Excel made it
    made = paste.to_edit(edit)
    assert made is not None
    assert _structure.refusal(made, _sheet_xml(BASES[platform]), [], []) is None
    out = tmp_path / "edited.xlsx"
    apply(BASES[platform], out, made, platform=platform)
    assert _formulas(items(out)) == _formulas(ROWS[platform][edit.id])


def test_an_edit_through_part_of_a_legacy_array_is_still_refused() -> None:
    """The same insertion through a legacy array formula (no ``cm``) is refused, as Excel does
    (capture ``structure_edits``, ``arr_ins_inside``)."""
    xml = _sheet_xml(BASES["windows"]).decode("utf-8")
    legacy = xml.replace(' cm="1"', "")
    assert legacy != xml
    made = paste.to_edit(next(e for e in EDITS if e.id == "row_inside"))
    assert made is not None
    got = _structure.refusal(made, legacy.encode("utf-8"), [], [])
    assert got is not None
    assert got[0] == "rows.legacy_array"
