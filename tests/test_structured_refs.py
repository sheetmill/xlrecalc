"""Structured references against Excel (capture ``structured_refs``, both platforms).

The probe's base is built (``capture/structured_refs_probe.py``, openpyxl), computed in full, and
every formula cell must hold the value Excel saved for it; the formulas typed on Windows must be
stored as Excel stores them.
"""

from __future__ import annotations

from collections import defaultdict
from pathlib import Path

import pytest

import xlrecalc
from xlrecalc import ErrorValue

pytest.importorskip("openpyxl")  # the probe builds its base with it

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("mac", "windows")


def _rows(path: Path) -> dict[str, list[tuple[str, ...]]]:
    out: dict[str, list[tuple[str, ...]]] = defaultdict(list)
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            copy, *rest = line.split("\t")
            out[copy].append(tuple(rest))
    return out


ROWS = {
    "mac": _rows(CAPTURES / "structured_refs.tsv"),
    "windows": _rows(CAPTURES / "windows" / "structured_refs.tsv"),
}


def _excel(t: str, v: str) -> object:
    if t == "e":
        return ErrorValue(v)
    if t in ("s", "str", "inlineStr"):
        return v
    if t == "b":
        return v == "1"
    return float(v)


def _formulas(platform: str, copy: str) -> dict[tuple[str, str], tuple[str, object]]:
    out = {}
    for kind, sheet, ref, value in ROWS[platform][copy]:
        if kind == "formula":
            _, text, t, v, _ = value.split("|")
            out[sheet, ref] = (text, _excel(t[2:], v))
    return out


@pytest.fixture(scope="module")
def computed(tmp_path_factory) -> xlrecalc.Workbook:
    from capture.structured_refs_probe import build

    path = tmp_path_factory.mktemp("structured_refs") / "base.xlsx"
    build(path)
    return xlrecalc.load(path, recalc_on_load="full")


@pytest.mark.parametrize("platform", PLATFORMS)
def test_every_form_is_computed_as_excel_computes_it(platform, computed):
    excel = _formulas(platform, "values")
    assert len(excel) > 50
    wrong = {
        (sheet, ref): (computed.value(f"{sheet}!{ref}"), value)
        for (sheet, ref), (_, value) in excel.items()
        if computed.value(f"{sheet}!{ref}") != value
    }
    assert wrong == {}
    assert not computed.report.uncomputed


@pytest.mark.parametrize("copy", ["typed", "set_text"])
def test_a_typed_formula_is_stored_as_excel_stores_it(copy, tmp_path):
    from capture.structured_refs_probe import TYPED, build, items

    path = tmp_path / "base.xlsx"
    build(path)
    wb = xlrecalc.load(path)
    for cell, text in TYPED:
        wb.set_formula(cell, "=" + text)
    out = tmp_path / "out.xlsx"
    wb.save(out)

    def stored(rows) -> dict[str, str]:
        return {f"{s}!{r}": v.split("|")[1] for k, s, r, v in rows if k == "formula"}

    ours, excel = stored(items(out)), stored(ROWS["windows"][copy])
    assert {c: ours[c] for c, _ in TYPED} == {c: excel[c] for c, _ in TYPED}


def test_a_formula_is_shown_as_the_formula_bar_shows_it(tmp_path):
    from capture.structured_refs_probe import TYPED, build

    path = tmp_path / "base.xlsx"
    build(path)
    wb = xlrecalc.load(path)
    shown = {f"{s}!{r}": v for k, s, r, v in ROWS["windows"]["set_text"] if k == "formula2"}
    for cell, text in TYPED:
        wb.set_formula(cell, "=" + text)
    wrong = {c: (wb.formula(c), shown[c]) for c, _ in TYPED if wb.formula(c) != shown[c]}
    assert wrong == {}


def test_an_unqualified_reference_reads_the_table_holding_the_cell(tmp_path):
    """Excel stores every reference with its table's name; another writer may leave it out, as
    in a total row's ``SUBTOTAL(109,[Amount])``: it reads the table holding the cell."""
    from capture.structured_refs_probe import build
    from openpyxl import load_workbook

    path = tmp_path / "base.xlsx"
    build(path)
    book = load_workbook(path)
    data = book["Data"]
    data["C8"] = "=SUBTOTAL(109,[Amount])"
    data["E3"] = "=[[#This Row],[Amount]]/[[#This Row],[Qty]]"
    book["Calc"]["H2"] = "=SUM([Amount])"  # in no table: #REF! (capture unqualified)
    book.save(path)
    wb = xlrecalc.load(path, recalc_on_load="full")
    assert wb.value("Data!C8") == 150.0
    assert wb.value("Data!E3") == 10.0
    assert wb.value("Calc!H2") == ErrorValue.REF
    assert not wb.report.unsupported


def test_one_unqualified_formula_in_two_tables_reads_each(tmp_path):
    """XlsxWriter writes a totals row's formula without the table's name: the same text in two
    tables' totals rows reads each its own table."""
    from openpyxl import Workbook
    from openpyxl.worksheet.table import Table

    book = Workbook()
    sheet = book.active
    for top, name, qty in ((1, "Sales", (2, 3)), (6, "Costs", (5, 7))):
        sheet.cell(top, 1, "Item")
        sheet.cell(top, 2, "Qty")
        for k, q in enumerate(qty, 1):
            sheet.cell(top + k, 1, f"i{k}")
            sheet.cell(top + k, 2, q)
        sheet.cell(top + 3, 1, "Total")
        sheet.cell(top + 3, 2, "=SUBTOTAL(109,[Qty])")
        sheet.add_table(Table(displayName=name, ref=f"A{top}:B{top + 3}", totalsRowCount=1))
    path = tmp_path / "two.xlsx"
    book.save(path)
    wb = xlrecalc.load(path, recalc_on_load="full")
    assert (wb.value("Sheet!B4"), wb.value("Sheet!B9")) == (5.0, 12.0)
    assert not wb.report.unsupported
