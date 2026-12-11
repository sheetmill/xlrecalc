"""Formats without cells and validations without a formula, under edits (``structure_rules``).

Excel writes a pivot table's conditional format whose items are gone without cells, and a validation
that only shows a message as an element without content. Each edit of the capture, made part by part
on Excel's own save of the base, must leave every rule and validation as Excel saved it.
"""

from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path
from typing import Any

import pytest
from capture.structure_rules_probe import EDITS, items

from tests import test_structure_paste as paste
from tests.test_structure import apply
from xlrecalc import structure
from xlrecalc._structure import _cells_of

CAPTURES = paste.CAPTURES
ROWS = {
    "mac": paste._rows(CAPTURES / "structure_rules.tsv"),
    "windows": paste._rows(CAPTURES / "windows" / "structure_rules.tsv"),
}
BASES = {
    "mac": CAPTURES / "structure_rules_base.xlsx",
    "windows": CAPTURES / "windows" / "structure_rules_base.xlsx",
}
SHEETS = ["Data", "Next", "Next2", "Pivot"]


def _rules(rows: list[tuple[str, ...]]) -> dict[tuple[str, str], list[Any]]:
    """Each sheet's rules of each kind: their cells, which Excel may list in another order, and the
    rest of what the capture holds of them."""
    out: dict[tuple[str, str], list[Any]] = defaultdict(list)
    for kind, sheet, _, value in rows:
        if kind != "result":
            cells, rest = value.split("|", 1)
            places = sorted(_cells_of(cells)) if cells != "none" else None
            out[kind, sheet].append((places, rest))
    return {k: sorted(v, key=repr) for k, v in out.items()}


@pytest.mark.parametrize("platform", paste.PLATFORMS)
@pytest.mark.parametrize("edit", EDITS, ids=lambda e: e.id)
def test_the_rules_are_excels(platform: str, edit: object, tmp_path: Path) -> None:
    if edit.op == "none":
        out = BASES[platform]
    else:
        made = (
            structure.Edit.delete_sheet(edit.sheet, SHEETS)._edit
            if edit.op == "delete_sheet"
            else paste.to_edit(edit)
        )
        out = tmp_path / "edited.xlsx"
        apply(BASES[platform], out, made, platform=platform)
    assert _rules(items(out)) == _rules(ROWS[platform][edit.id])


_NS = (
    'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
    'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"'
)


def _edited(body: str, edit: structure.Edit, edited: bool = True) -> str:
    xml = f"<worksheet {_NS}><sheetData/>{body}</worksheet>".encode()
    return structure.edit_sheet(xml, edit, sheet="S", edited=edited).decode()


def _format(cells: str, formula: str) -> str:
    return (
        f'<conditionalFormatting sqref="{cells}"><cfRule type="expression" priority="1">'
        f"<formula>{formula}</formula></cfRule></conditionalFormatting>"
    )


def test_a_data_bar_without_cells_leaves_the_next_ones_alone() -> None:
    bar = '<x14:conditionalFormatting{}><x14:cfRule type="dataBar"/>{}</x14:conditionalFormatting>'
    none = bar.format(' pivot="1"', "")
    body = "<extLst><ext>{}</ext></extLst>".format(
        none + bar.format("", "<xm:sqref>B5</xm:sqref>") + bar.format("", "<xm:sqref>C6</xm:sqref>")
    )
    gone = _edited(body, structure.Edit.delete_rows("S", 5, 1))
    assert none in gone
    assert re.findall("<xm:sqref>(.*?)</xm:sqref>", gone) == ["C5"]


@pytest.mark.parametrize(
    ("cells", "formula", "above"),
    [
        ("C2:C10", "B2", "B3"),
        ("B2:B9", "A2=A1", "A3=A2"),
        ("XFD2:XFD9", "A1", "A2"),  # more than half the grid away
        ("C900000:C900009", "B1", "B2"),
    ],
)
def test_a_rule_reading_cells_left_of_it_or_above_keeps_them(
    cells: str, formula: str, above: str
) -> None:
    other = _edited(_format(cells, formula), structure.Edit.insert_rows("T", 1, 1), edited=False)
    assert _format(cells, formula) in other
    moved = _edited(_format(cells, formula), structure.Edit.insert_rows("S", 1, 1))
    assert re.findall("<formula>(.*?)</formula>", moved) == [above]
    assert moved.count("<conditionalFormatting") == 1
