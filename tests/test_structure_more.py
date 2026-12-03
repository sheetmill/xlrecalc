"""Shifted cells, table columns, pivots and threaded comments against capture ``structure_more``.

The probe's base (``capture/structure_more_probe.py``) is edited by ``xlrecalc._structure`` for
each edit (``tests/test_structure.py``'s glue) and compared with Excel's copy, kind by kind:
formulas, merges, hyperlinks, tables, notes, pivot caches' sources, threaded comments, and the
values of the cells that hold no formula. ``NOT_REPRODUCED`` is strict.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from capture.structure_more_probe import EDITS, build, extras
from capture.structure_objects_probe import details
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

CAPTURE = Path(__file__).with_name("captures") / "structure_more.tsv"
KINDS = {"formula", "note", "value", "merge", "hyperlink", "pivot_source", "threaded", *OBJECTS}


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


def _items(rows) -> dict[tuple[str, ...], str]:
    rows = list(rows)
    formulas = {(where, key) for kind, where, key, _ in rows if kind == "formula"}
    out = {k: v for k, v in _keyed(rows).items() if k[0] in KINDS}
    for kind, where, key, value in rows:
        if kind == "value" and (where, key) not in formulas:
            out["value", where, key] = value
        elif kind in ("pivot_source", "threaded"):
            out[kind, where, key, value] = value
    return out


def _ours(path: Path) -> dict[tuple[str, ...], str]:
    return _items(record(path) + details(path) + extras(path))


def _base(path: Path, captured: dict[str, list[tuple[str, str, str, str]]]) -> Path:
    build(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    _objects_as_excel_writes(parts)
    # the box Excel gives the threaded comment's note (its unedited save), not a plain note's
    box = next(v for k, _, _, v in captured["none"] if k == "note_vml")
    for name in [n for n in parts if n.endswith(".vml")]:
        parts[name] = parts[name].replace(b"1, 6, 0, 2, 3, 8, 4, 1", box.encode())
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


@pytest.fixture(scope="module")
def base(tmp_path_factory) -> Path:
    return _base(tmp_path_factory.mktemp("more") / "base.xlsx", CAPTURED)


@pytest.fixture(scope="module")
def windows_base(tmp_path_factory) -> Path:
    # the threaded comment's note, written without a box, takes each platform's default one
    return _base(tmp_path_factory.mktemp("more_windows") / "base.xlsx", WINDOWS)


def test_the_base_is_excels(base):
    assert _ours(base) == _items(CAPTURED["none"])


def _declined(edit_id: str) -> bool:
    """Excel made no change: refused, or saved a copy equal to the base."""
    result = CAPTURED[edit_id][0][3]
    same = sorted(CAPTURED[edit_id][1:]) == sorted(CAPTURED["none"][1:])
    return result != "saved" or same


MADE = [e for e in EDITS if e.id != "none" and not _declined(e.id)]


@pytest.mark.parametrize("edit", MADE, ids=lambda e: e.id)
def test_the_objects_are_excels(edit, base, tmp_path):
    out = tmp_path / "edited.xlsx"
    apply(base, out, to_edit(edit.op, edit.sheet, edit.target), platform="mac")
    ours, excel = _ours(out), _items(CAPTURED[edit.id][1:])
    wrong = sorted(
        (k, ours.get(k), excel.get(k))
        for k in ours.keys() | excel.keys()
        if ours.get(k) != excel.get(k)
    )
    listed = {k for e, k in NOT_REPRODUCED if e == edit.id}
    assert [w for w in wrong if w[0] not in listed] == []
    assert {w[0] for w in wrong} >= listed, "a listed item now matches: remove it"


@pytest.mark.parametrize("edit", [e for e in EDITS if e.id != "none"], ids=lambda e: e.id)
def test_refusals_are_excels(edit, base):
    if edit.op in ("rename", "delete_sheet"):
        return
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = _sheet_parts(base)[edit.sheet]
    tables = [parts[p] for p in _rels(parts, sheet).values() if re.search(r"/tables/", p)]
    reason = refusal(to_edit(edit.op, edit.sheet, edit.target), parts[sheet], tables)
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
        tables = [parts[p] for p in _rels(parts, sheet).values() if "/tables/" in p]
        assert refusal(mover, parts[sheet], tables) is not None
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
