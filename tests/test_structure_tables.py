"""Cells shifted inside a table (``xlrecalc._structure``) against Excel's copies on both platforms
(capture ``structure_tables``).

Each captured edit is made by the ``Edit`` that names it: the object model's as the probe names
them; a person's Insert > Cells (or Windows' Delete Cells) on a selection wider than tall shifts
down (or up), on one taller than wide right (or left); the Mac's Edit > Delete inside a table
deletes table rows. Compared: every reference-bearing item, the tables' details and the cells'
values but formulas' (a recalculation's).
"""

from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path

import pytest
from capture import structure_tables_probe as probe

from tests.test_structure import _sheet_parts, apply
from xlrecalc._grammar._mover import Edit
from xlrecalc._structure import refusal

pytest.importorskip("openpyxl")  # the probe builds its base with it

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("mac", "windows")


def _rows(platform: str) -> dict[str, list[tuple[str, ...]]]:
    path = CAPTURES / (
        "structure_tables.tsv" if platform == "mac" else "windows/structure_tables.tsv"
    )
    out: dict[str, list[tuple[str, ...]]] = defaultdict(list)
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            edit, *rest = line.split("\t")
            out[edit].append(tuple(rest))
    return out


def _box(text: str) -> tuple[int, int, int, int]:
    def cell(t: str) -> tuple[int, int]:
        m = re.fullmatch(r"([A-Z]+)(\d+)", t)
        assert m
        col = 0
        for ch in m[1]:
            col = col * 26 + ord(ch) - 64
        return int(m[2]), col

    a, _, b = text.partition(":")
    return (*cell(a), *cell(b or a))


def made_as(edit, platform: str) -> Edit:
    """The structural edit a captured one is."""
    r1, c1, r2, c2 = _box(edit.target)
    op = edit.op
    if op.startswith("menu_"):
        wide = c2 - c1 >= r2 - r1
        if op == "menu_insert":
            op = "insert_down" if wide else "insert_right"
        else:
            op = "delete_up" if wide or platform == "mac" else "delete_left"
    if op in ("insert_down", "delete_up"):
        count = r2 - r1 + 1
        return Edit("rows", edit.sheet, r1, count if op == "insert_down" else -count, (c1, c2))
    count = c2 - c1 + 1
    return Edit("columns", edit.sheet, c1, count if op == "insert_right" else -count, (r1, r2))


def _key(rows) -> set[tuple[str, ...]]:
    formulas = {(w, k) for kind, w, k, _ in rows if kind == "formula"}
    return {
        r
        for r in rows
        if r[0] in ("formula", "table", "table_detail", "merge", "name")
        or (r[0] == "value" and (r[1], r[2]) not in formulas)
    }


@pytest.fixture(scope="module")
def base(tmp_path_factory) -> Path:
    path = tmp_path_factory.mktemp("structure_tables") / "base.xlsx"
    probe.build(path)
    return path


def _items(path: Path) -> set[tuple[str, ...]]:
    return _key(probe.table_items(path))


# Edits a person's route makes that the Edit refuses (Excel inserts a table column for a
# selection taller than wide: an insertion shifting right, refused here)
REFUSED_HERE = {"menu_insert"}


@pytest.mark.parametrize(
    ("platform", "edit"),
    [(p, e) for p in PLATFORMS for e in probe.EDITS if e.id != "none"],
    ids=lambda x: getattr(x, "id", x),
)
def test_shifts_inside_a_table_are_excels(platform, edit, base, tmp_path):
    import zipfile

    rows = _rows(platform)
    made = made_as(edit, platform)
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = _sheet_parts(base)["S"]
    tables = [v for k, v in parts.items() if "/tables/" in k]
    got = refusal(made, parts[sheet], tables)
    result = rows[edit.id][0][3].split()[0]
    unchanged = _key(rows[edit.id]) == _key(rows["none"])
    if edit.id in REFUSED_HERE:
        assert got is not None
        assert result == "saved"
        return
    if result != "saved" or unchanged:
        # Excel refuses or makes no change; the narrower shift down is the person's route's
        # table rows (menu_insert_wide), not the object model's refusal
        if edit.id == "down_narrow":
            assert got is None
        else:
            assert got is not None
            assert got[0] == "cells.table"
        return
    assert got is None
    out = tmp_path / "edited.xlsx"
    apply(base, out, made, platform=platform)
    start = _items(base) ^ _key(rows["none"])
    ours, excel = _items(out), _key(rows[edit.id])
    assert {r for r in ours ^ excel if r not in start} == set()
