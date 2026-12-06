"""OLE objects and form controls under structural edits (capture ``structure_controls``).

The base is the unedited save of ``capture/structure_controls_probe.py``'s workbook, as Excel for
each platform wrote it (committed, stripped). Each edit is made part by part by the glue below,
and the probe's recorder must read back what Excel saved: every object's and control's anchor in
the sheet, in the drawing part Excel writes for the controls and in the legacy drawing, and the
controls' links in their properties and the legacy drawing.
"""

from __future__ import annotations

import re
import zipfile
from collections import defaultdict
from pathlib import Path

import pytest
from capture.structure_controls_probe import EDITS, items
from capture.structure_probe import _rels

from tests.test_structure import _sheet_parts
from tests.test_structure_paste import to_edit
from xlrecalc import structure
from xlrecalc._sheet_sizes import sheet_sizes
from xlrecalc._structure import (
    edit_control_properties,
    edit_drawing,
    edit_sheet,
    edit_vml,
    edit_workbook,
)

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("mac", "windows")
BASES = {
    "mac": CAPTURES / "structure_controls_base.xlsx",
    "windows": CAPTURES / "windows" / "structure_controls_base.xlsx",
}


def _rows(path: Path) -> dict[str, set[tuple[str, ...]]]:
    out: dict[str, set[tuple[str, ...]]] = defaultdict(set)
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            edit, *rest = line.split("\t")
            if rest[0] != "result":
                out[edit].add(tuple(rest))
    return out


ROWS = {
    "mac": _rows(CAPTURES / "structure_controls.tsv"),
    "windows": _rows(CAPTURES / "windows" / "structure_controls.tsv"),
}


def apply(source: Path, target: Path, e, platform: str) -> None:
    """``source`` with the probe's edit ``e`` made: the caller's glue, a plain zip."""
    made = (
        structure.Edit.rename_sheet(e.sheet, e.source)._edit
        if e.op == "rename"
        else structure.Edit.delete_sheet(e.sheet, ["S", "T"])._edit
        if e.op == "delete_sheet"
        else to_edit(e)
    )
    assert made is not None
    sheets = _sheet_parts(source)
    with zipfile.ZipFile(source) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    edited = sheets[made.sheet]
    sizes = sheet_sizes(parts[edited], parts.get("xl/styles.xml"), platform=platform)
    for name, part in sheets.items():
        if made.kind == "delete_sheet" and name == made.sheet:
            del parts[part]
            continue
        here = name == made.sheet
        related = _rels(parts, part).values()
        parts[part] = edit_sheet(
            parts[part], made, sheet=name, edited=here, sizes=sizes if here else None
        )
        for p in related:
            if p.endswith(".vml"):
                parts[p] = edit_vml(parts[p], made, sizes=sizes if here else None, host=name)
            elif "/ctrlProps/" in p:
                parts[p] = edit_control_properties(parts[p], made, name)
            elif here and made.kind in ("rows", "columns") and re.search(r"drawing\d+\.xml$", p):
                parts[p] = edit_drawing(parts[p], made, sizes=sizes)
    parts["xl/workbook.xml"] = edit_workbook(parts["xl/workbook.xml"], made)
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def test_the_bases_are_excels_unedited_saves():
    for platform in PLATFORMS:
        assert set(items(BASES[platform])) == ROWS[platform]["none"]


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("edit", [e for e in EDITS if e.id != "none"], ids=lambda e: e.id)
def test_objects_and_controls_move_as_excel_moves_them(platform, edit, tmp_path):
    out = tmp_path / "edited.xlsx"
    apply(BASES[platform], out, edit, platform)
    ours, excel = set(items(out)), ROWS[platform][edit.id]
    assert sorted(ours ^ excel) == []


def test_a_control_links_moves_as_a_reference():
    made = structure.Edit.delete_rows("S", 3)._edit
    xml = b'<formControlPr objectType="List" fmlaLink="$H$8" fmlaRange="S!$A$1:$A$4"/>'
    got = edit_control_properties(xml, made, "S")
    assert got == b'<formControlPr objectType="List" fmlaLink="$H$7" fmlaRange="S!$A$1:$A$3"/>'
