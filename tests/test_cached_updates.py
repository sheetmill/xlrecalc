"""``Workbook.cached_updates``: what a save writes, for another writer.

Written through ``xlio.patch``, and through ``xlio.edit`` where the installed ``xlio`` has it, the
result gives the file :meth:`Workbook.save` gives, part by part. Each side starts from its own load
of the same file with the same changes.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest
import xlio

import xlrecalc
from tests.xlsx_files import package
from xlrecalc._grammar._translate import translate


def _source(tmp_path: Path) -> Path:
    # A1 changed by another writer (B1 =A1*2 and C1 =B1+1 hold stale values), a shared formula
    # over D1:D3, and E1:E2 constants
    path = tmp_path / "book.xlsx"
    path.write_bytes(
        package(
            '<row r="1"><c r="A1"><v>5</v></c><c r="B1"><f>A1*2</f><v>2</v></c>'
            '<c r="C1"><f>B1+1</f><v>3</v></c>'
            '<c r="D1"><f t="shared" ref="D1:D3" si="0">A1+1</f><v>2</v></c>'
            '<c r="E1"><v>7</v></c></row>'
            '<row r="2"><c r="A2"><v>2</v></c><c r="D2"><f t="shared" si="0"/><v>3</v></c>'
            '<c r="E2"><v>8</v></c></row>'
            '<row r="3"><c r="A3"><v>3</v></c><c r="D3"><f t="shared" si="0"/><v>4</v></c></row>'
        )
    )
    return path


def _changed(source: Path, *, spill: bool) -> xlrecalc.Workbook:
    book = xlrecalc.load(source, recalc_on_load="off")
    book.mark_changed("A1")
    book.set("E1", 70.0)
    book.set_formula("F1", "=E1+E2")
    book.set_formula("D2", "=A2*10")  # breaks the shared group
    if spill:
        book.set_formula("G1", "=SEQUENCE(3)")
    return book


def _parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {name: z.read(name) for name in z.namelist()}


def _differing(a: Path, b: Path) -> list[str]:
    pa, pb = _parts(a), _parts(b)
    return sorted(n for n in pa.keys() | pb.keys() if pa.get(n) != pb.get(n))


def test_through_xlio_patch_it_is_what_save_writes(tmp_path):
    source = _source(tmp_path)
    saved = tmp_path / "saved.xlsx"
    _changed(source, spill=True).save(saved)
    book = _changed(source, spill=True)
    updates = book.cached_updates()
    assert updates.fills  # the dynamic array's other cells
    written = tmp_path / "written.xlsx"
    xlio.patch(
        source,
        written,
        cached=updates.cached,
        cells=updates.cells,
        fills=updates.fills,
        translate=translate,
        full_calc_on_load=True,
        recalculate=updates.recalculate,
    )
    assert _differing(saved, written) == []


def test_the_fields_are_xlios_types(tmp_path):
    updates = _changed(_source(tmp_path), spill=True).cached_updates()
    assert isinstance(updates, xlrecalc.CachedUpdates)
    assert all(
        isinstance(e, xlio.CellEdit) for cells in updates.cells.values() for e in cells.values()
    )
    assert all(isinstance(f, xlio.ArrayFill) for fills in updates.fills.values() for f in fills)
    assert updates.cached["Data"](1, 2) == 10.0  # B1, after A1 changed to 5
    assert updates.cells["Data"][1, 6] == xlio.CellEdit("E1+E2", 78.0)
    with pytest.raises(AttributeError):
        updates.cells = {}  # type: ignore[misc]


def test_through_xlio_edit_it_is_what_save_writes(tmp_path):
    # xlio.edit (skipped where the xlio installed lacks it): each cell written whole, each other
    # formula cell's cached value set, each mark made; a workbook without spills, as xlio.edit
    # writes no array fill
    edit = pytest.importorskip("xlio.edit")
    source = _source(tmp_path)
    saved = tmp_path / "saved.xlsx"
    _changed(source, spill=False).save(saved)
    updates = _changed(source, spill=False).cached_updates()
    assert not updates.fills
    with xlio.open(source) as book:
        formulas = {
            sheet.name: [(c.row, c.column) for c in sheet.cells() if c.formula is not None]
            for sheet in book.sheets
        }
    written = tmp_path / "written.xlsx"
    with edit.open(source) as package_edit:
        for name in package_edit.sheet_names:
            sheet = package_edit.sheet(name)
            cells = updates.cells.get(name, {})
            for (row, col), cell in cells.items():
                if cell.formula is None:
                    sheet.set(row, col, cell.value)
                else:
                    sheet.set_formula(
                        row,
                        col,
                        cell.formula,
                        value=cell.value,
                        array_ref=cell.array_ref,
                        dynamic=cell.dynamic,
                    )
            lookup = updates.cached.get(name)
            for row, col in formulas.get(name, []):
                if lookup is not None and (row, col) not in cells:
                    sheet.set_cached(row, col, lookup(row, col))
            for row, col in updates.recalculate.get(name, set()):
                sheet.mark_recalculate(row, col)
        package_edit.save(written, full_calc_on_load=True)
    assert _differing(saved, written) == []
