"""Anchors through rows and columns of different sizes, a pivot table: capture ``structure_places``.

The probe's base (``capture/structure_places_probe.py``) is edited by ``xlrecalc._structure`` for
each edit (``tests/test_structure.py``'s glue, the drawing given the sheet's sizes) and
compared with Excel's copies on both platforms, kind by kind: anchors and their markers with
offsets, and the pivot table's place. ``NOT_REPRODUCED`` and ``MAC_PIXELS`` are strict.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
from capture.structure_more_probe import extras
from capture.structure_objects_probe import details
from capture.structure_places_probe import EDITS, build
from capture.structure_probe import record

from tests.test_mover import to_edit
from tests.test_structure import (
    OBJECTS,
    _keyed,
    _objects_as_excel_writes,
    _rels,
    _sheet_parts,
    apply,
)
from xlrecalc._structure import refusal

pytest.importorskip("openpyxl")  # the probe builds its base with it

CAPTURE = Path(__file__).with_name("captures") / "structure_places.tsv"
KINDS = {"formula", "pivot_source", "pivot_place", *OBJECTS}


def _captured(path: Path = CAPTURE) -> dict[str, list[tuple[str, str, str, str]]]:
    out: dict[str, list[tuple[str, str, str, str]]] = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if not line.startswith("#"):
            edit, kind, where, key, value = line.split("\t")
            out.setdefault(edit, []).append((kind, where, key, value))
    return out


CAPTURED = _captured()
WINDOWS = _captured(CAPTURE.parent / "windows" / CAPTURE.name)  # Excel for Windows' copies

# (edit, key) of items not reproduced; strict
NOT_REPRODUCED: set[tuple[str, tuple[str, ...]]] = set()

# (edit, key) where Excel for Mac places a oneCell anchor's ``to`` marker through its own pixel
# sizes of the rows and columns, a few pixels from Excel for Windows' exact sizes, which the
# package follows (``edit_drawing``); strict, compared with the Mac capture only
MAC_PIXELS = {
    ("anc_del_from_row", ("anchor", "S", "3:twoCellAnchor:oneCell")),
    ("anc_del_from_row", ("marker", "S", "3:twoCellAnchor:oneCell")),
    ("anc_del_from_tall", ("anchor", "S", "3:twoCellAnchor:oneCell")),
    ("anc_del_from_tall", ("marker", "S", "3:twoCellAnchor:oneCell")),
    ("anc_del_inside_tall", ("anchor", "S", "3:twoCellAnchor:oneCell")),
    ("anc_del_inside_tall", ("marker", "S", "3:twoCellAnchor:oneCell")),
    ("anc_ins_inside", ("anchor", "S", "2:twoCellAnchor:oneCell")),
    ("anc_ins_inside", ("marker", "S", "2:twoCellAnchor:oneCell")),
    ("anc_ins_inside", ("marker", "S", "3:twoCellAnchor:oneCell")),
    ("anc_del_from_col", ("anchor", "S", "3:twoCellAnchor:oneCell")),
    ("anc_del_from_col", ("marker", "S", "2:twoCellAnchor:oneCell")),
    ("anc_del_from_col", ("marker", "S", "3:twoCellAnchor:oneCell")),
    ("anc_del_inside_col", ("anchor", "S", "3:twoCellAnchor:oneCell")),
    ("anc_del_inside_col", ("marker", "S", "2:twoCellAnchor:oneCell")),
    ("anc_del_inside_col", ("marker", "S", "3:twoCellAnchor:oneCell")),
}


def _items(rows) -> dict[tuple[str, ...], str]:
    rows = list(rows)
    formulas = {(where, key) for kind, where, key, _ in rows if kind == "formula"}
    out = {k: v for k, v in _keyed(rows).items() if k[0] in KINDS}
    for kind, where, key, value in rows:
        if kind == "value" and (where, key) not in formulas:
            out["value", where, key] = value
        elif kind in ("pivot_source", "pivot_place"):
            out[kind, where, key, value] = value
    return out


def _ours(path: Path) -> dict[tuple[str, ...], str]:
    return _items(record(path) + details(path) + extras(path))


@pytest.fixture(scope="module")
def base(tmp_path_factory) -> Path:
    path = tmp_path_factory.mktemp("places") / "base.xlsx"
    build(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    _objects_as_excel_writes(parts)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


@pytest.fixture(scope="module")
def windows_base(base) -> Path:
    return base


def test_the_base_is_excels(base):
    assert _ours(base) == _items(CAPTURED["none"])


# Excel for Mac makes no change for a row deleted through the pivot table (and raises nothing)
NO_CHANGE = {"pv_del_through"}


def _declined(edit_id: str) -> bool:
    """Excel made no change: refused, or a silent no-op."""
    return CAPTURED[edit_id][0][3] != "saved" or edit_id in NO_CHANGE


MADE = [e for e in EDITS if e.id != "none" and not _declined(e.id)]


@pytest.mark.parametrize("edit", MADE, ids=lambda e: e.id)
def test_the_objects_are_excels(edit, base, tmp_path):
    out = tmp_path / "edited.xlsx"
    apply(base, out, to_edit(edit.op, edit.sheet, edit.target))
    ours, excel = _ours(out), _items(CAPTURED[edit.id][1:])
    wrong = sorted(
        (k, ours.get(k), excel.get(k))
        for k in ours.keys() | excel.keys()
        if ours.get(k) != excel.get(k)
    )
    listed = {k for e, k in NOT_REPRODUCED | MAC_PIXELS if e == edit.id}
    assert [w for w in wrong if w[0] not in listed] == []
    assert {w[0] for w in wrong} >= listed, "a listed item now matches: remove it"


@pytest.mark.parametrize("edit", [e for e in EDITS if e.id != "none"], ids=lambda e: e.id)
def test_refusals_are_excels(edit, base):
    if edit.op in ("rename", "delete_sheet"):
        return
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = _sheet_parts(base)[edit.sheet]
    related = _rels(parts, sheet).values()
    tables = [parts[p] for p in related if "/tables/" in p]
    pivots = [parts[p] for p in related if "/pivotTables/" in p]
    reason = refusal(to_edit(edit.op, edit.sheet, edit.target), parts[sheet], tables, pivots)
    assert (reason is not None) == _declined(edit.id), reason


@pytest.mark.parametrize("edit", [e for e in EDITS if e.id != "none"], ids=lambda e: e.id)
def test_the_objects_are_windows(edit, windows_base, tmp_path):
    # Excel for Windows' copies: every edit it saves compared kind by kind, every edit it
    # refuses refused here
    base = windows_base
    mover = to_edit(edit.op, edit.sheet, edit.target)
    if WINDOWS[edit.id][0][3] != "saved":
        with zipfile.ZipFile(base) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        sheet = _sheet_parts(base)[edit.sheet]
        related = _rels(parts, sheet).values()
        tables = [parts[p] for p in related if "/tables/" in p]
        pivots = [parts[p] for p in related if "/pivotTables/" in p]
        assert refusal(mover, parts[sheet], tables, pivots) is not None
        return
    out = tmp_path / "edited.xlsx"
    apply(base, out, mover)
    ours, excel = _ours(out), _items(WINDOWS[edit.id][1:])
    wrong = sorted(
        (k, ours.get(k), excel.get(k))
        for k in ours.keys() | excel.keys()
        if ours.get(k) != excel.get(k)
    )
    listed = {k for e, k in NOT_REPRODUCED if e == edit.id}
    assert [w for w in wrong if w[0] not in listed] == []
