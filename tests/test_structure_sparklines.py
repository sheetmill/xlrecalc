"""Sparklines without data, and dated ones, under structural edits (``structure_sparklines``).

Each edit of the capture, made part by part on Excel's own save of the base, must leave every group
of sparklines as Excel saved it: its cells, their data or none, and its date axis.
"""

from __future__ import annotations

from collections import defaultdict
from pathlib import Path

import pytest
from capture.structure_sparklines_probe import EDITS, items

from tests import test_structure_paste as paste
from tests.test_structure import apply
from xlrecalc import structure

CAPTURES = paste.CAPTURES
ROWS = {
    "mac": paste._rows(CAPTURES / "structure_sparklines.tsv"),
    "windows": paste._rows(CAPTURES / "windows" / "structure_sparklines.tsv"),
}
BASES = {
    "mac": CAPTURES / "structure_sparklines_base.xlsx",
    "windows": CAPTURES / "windows" / "structure_sparklines_base.xlsx",
}


def _groups(rows: list[tuple[str, ...]]) -> list[object]:
    """Each group, whose place in the file Excel changes at every save, with its sparklines."""
    groups: dict[tuple[str, str], list[object]] = defaultdict(list)
    lists = []
    for kind, sheet, key, value in rows:
        if kind == "extension":
            lists.append((sheet, value))
        elif kind != "result":
            number, _, cell = key.partition(":")
            groups[sheet, number].append((cell, value))
    made = [(sheet, sorted(found)) for (sheet, _), found in groups.items()]
    return [lists, sorted(made, key=repr)]


@pytest.mark.parametrize("platform", paste.PLATFORMS)
@pytest.mark.parametrize("edit", EDITS, ids=lambda e: e.id)
def test_the_sparklines_are_excels(platform: str, edit: object, tmp_path: Path) -> None:
    if edit.op == "none":
        out = BASES[platform]
    else:
        if edit.op == "delete_sheet":
            made = structure.Edit.delete_sheet(edit.sheet, ["S", "T"])._edit
        elif edit.op == "rename":
            made = structure.Edit.rename_sheet(edit.sheet, edit.source)._edit
        else:
            made = paste.to_edit(edit)
        out = tmp_path / "edited.xlsx"
        apply(BASES[platform], out, made, platform=platform)
    assert _groups(items(out)) == _groups(ROWS[platform][edit.id])
