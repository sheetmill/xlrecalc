"""``Workbook.mark_changed``: cells another writer changed in the file read.

The files here are as an editor leaves them: a cell's content changed in the file, the cached
values of the formulas that read it still the old ones. They are loaded trusting every cached
value (``recalc_on_load="off"``), so nothing but ``mark_changed`` makes a value stale.
"""

from __future__ import annotations

import io
import zipfile

import pytest
import xlio

import xlrecalc
from tests.xlsx_files import package


def _sheet(a1: str, b1: str = "<f>A1*2</f><v>2</v>") -> bytes:
    # A1 (as given), B1 =A1*2, C1 =B1+1 and D1 =5 with stale cached values, E1 a constant
    return package(
        f'<row r="1"><c r="A1">{a1}</c><c r="B1">{b1}</c><c r="C1"><f>B1+1</f><v>3</v></c>'
        '<c r="D1"><f>5</f><v>0</v></c><c r="E1"><v>7</v></c></row>'
    )


def _load(data: bytes) -> xlrecalc.Workbook:
    return xlrecalc.load(io.BytesIO(data), recalc_on_load="off")


def test_without_it_the_cached_values_stand():
    book = _load(_sheet("<v>5</v>"))  # A1 changed from 1 to 5 by another writer
    assert book.value("B1") == 2.0
    assert book.value("C1") == 3.0


def test_a_changed_constant_makes_its_dependents_stale():
    book = _load(_sheet("<v>5</v>"))
    book.mark_changed("A1")
    assert book.value("B1") == 10.0
    assert book.value("C1") == 11.0
    assert book.value("D1") == 0.0  # not reached: its cached value stands


def test_a_changed_formula_is_evaluated():
    book = _load(_sheet("<v>1</v>", b1="<f>A1*3</f><v>2</v>"))  # B1's formula changed
    book.mark_changed(["B1"])
    assert book.value("B1") == 3.0
    assert book.value("C1") == 4.0


def test_cells_are_addressed_as_set_addresses_them():
    book = _load(_sheet("<v>5</v>"))
    book.mark_changed([xlrecalc.CellRef("Data", 1, 1), "Data!E1"])
    assert book.value("B1") == 10.0
    with pytest.raises(ValueError, match="single cell"):
        book.mark_changed("A1:B2")


def test_a_cleared_cell_counts_as_changed():
    book = _load(_sheet(""))  # A1 emptied
    book.mark_changed("A1")
    assert book.value("B1") == 0.0


def test_the_save_writes_the_recomputed_cached_values(tmp_path):
    source = tmp_path / "book.xlsx"
    source.write_bytes(_sheet("<v>5</v>"))
    book = xlrecalc.load(source, recalc_on_load="off")
    book.mark_changed("A1")
    out = tmp_path / "out.xlsx"
    book.save(out, full_calc_on_load=False)
    with xlio.open(out) as saved:
        values = {(c.row, c.column): c.value for c in saved.sheet("Data").cells()}
    assert values[1, 2] == 10.0
    assert values[1, 3] == 11.0
    assert values[1, 4] == 0.0
    with zipfile.ZipFile(out) as z:
        assert "<v>5</v>" in z.read("xl/worksheets/sheet1.xml").decode()  # A1 as the file has it


def test_the_values_a_save_writes_can_be_taken_without_a_save():
    # Workbook._updates: what save hands xlio.patch, for a writer of its own (its public name
    # is to be decided); each sheet's lookup gives a formula cell's cached value, 1-based
    book = _load(_sheet("<v>5</v>"))
    book.mark_changed("A1")
    updates = book._updates()
    lookup = updates.cached["Data"]
    assert (lookup(1, 2), lookup(1, 3), lookup(1, 4)) == (10.0, 11.0, 0.0)
    assert updates.cells == {}  # no cell changed through the API
    assert updates.recalculate == {}
