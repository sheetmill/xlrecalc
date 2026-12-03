"""A structural edit applied to a workbook's parts (``xlrecalc._structure``) against Excel's copies.

The capture's base workbook (``capture/structure_probe.py``'s ``build``) is edited part by part,
written as a plain zip (an editor writes the parts through its part layer), and read back with the
probe's own ``record``. Each kind (formulas with ``t``, ``ref`` and ``si``, merges, hyperlinks,
defined names) must equal what Excel saved for the same edit, for every item whose starting value is
Excel's unedited save's (``none``): the base is openpyxl's, which writes a few items as Excel does
not (``_starting_differences``).
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest
from capture.structure_probe import EDITS, _rels, record

from tests.test_mover import SKIPPED, _mover
from tests.test_structure_edits import BY_EDIT
from xlrecalc._grammar._mover import Edit
from xlrecalc._structure import edit_sheet, edit_workbook, refusal

pytest.importorskip("openpyxl")  # the probe builds its base with it


def _sheet_parts(path: Path) -> dict[str, str]:
    import zipfile

    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    found = re.findall(r'<sheet\b[^>]*?name="([^"]*)"[^>]*?r:id="([^"]*)"', book)
    return {name: rels[rid] for name, rid in found}


def apply(source: Path, target: Path, edit: Edit) -> None:
    """``source`` with ``edit`` made, written to ``target``: the editor's glue, here a plain zip.

    The parts are rewritten by ``xlrecalc._structure`` and written with :mod:`zipfile`; an editor
    writes them through its part layer instead (xlio's, which keeps every other part's stored
    bytes). Committed code uses only xlio's public names (``tests/test_io_boundary.py``).
    """
    import zipfile

    sheets = _sheet_parts(source)
    with zipfile.ZipFile(source) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    for name, part in sheets.items():
        if edit.kind == "delete_sheet" and name == edit.sheet:
            del parts[part]
            continue
        parts[part] = edit_sheet(parts[part], edit, sheet=name, edited=name == edit.sheet)
    parts["xl/workbook.xml"] = edit_workbook(parts["xl/workbook.xml"], edit)
    parts.pop("xl/calcChain.xml", None)  # Excel rebuilds it
    with zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def _keyed(rows) -> dict[tuple[str, ...], str]:
    out: dict[tuple[str, ...], str] = {}
    for kind, where, key, value in rows:
        if kind == "formula":
            tag = re.search(r'N\("(\w+)"\)', value)
            out["formula", tag[1] if tag else f"{where}!{key}"] = f"{where}!{key} {value}"
        elif kind == "merge":
            out["merge", where, value] = value
        elif kind == "hyperlink":
            out["hyperlink", where, value] = key  # by its location, which never changes
        elif kind == "name":
            out["name", key] = value
        elif kind in ("cf", "dv", "cf_x14", "dv_x14"):
            out[kind, where, key] = value
    return out


@pytest.fixture(scope="module")
def base(tmp_path_factory) -> Path:
    from capture.structure_probe import build

    path = tmp_path_factory.mktemp("structure") / "base.xlsx"
    build(path)
    _as_excel_writes(path)
    return path


# How Excel writes T's conditional format and validation naming another sheet (its unedited save
# of the base): wholly as x14 halves, with nothing in the plain elements.
_X14 = (
    '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    "<x14:conditionalFormattings><x14:conditionalFormatting "
    'xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
    '<x14:cfRule type="expression" priority="1" id="{00000000-000E-0000-0100-000001000000}">'
    '<xm:f>S!$B$7&gt;0</xm:f><x14:dxf><fill><patternFill patternType="solid">'
    '<fgColor rgb="FFFFFF00"/></patternFill></fill></x14:dxf></x14:cfRule>'
    "<xm:sqref>D60</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext>"
    '<ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" '
    'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
    '<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">'
    '<x14:dataValidation type="list"><x14:formula1><xm:f>S!$B$5:$B$10</xm:f></x14:formula1>'
    "<xm:sqref>D61</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"
)


def _as_excel_writes(path: Path) -> None:
    """The base with the items openpyxl writes otherwise in Excel's own forms: the print names'
    sheet unquoted, and T's rules naming S as x14 halves (as Excel saved the base)."""
    import zipfile

    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode().replace("&apos;S&apos;!", "S!").replace("'S'!", "S!")
    parts["xl/workbook.xml"] = book.encode()
    t = _sheet_parts(path)["T"]
    xml = parts[t].decode()
    xml = re.sub(r"<conditionalFormatting\b.*?</conditionalFormatting>", "", xml, flags=re.S)
    xml = re.sub(r"<dataValidations\b.*?</dataValidations>", "", xml, flags=re.S)
    parts[t] = xml.replace("</worksheet>", _X14 + "</worksheet>").encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def _starting_differences(base: Path) -> set[tuple[str, ...]]:
    ours, excel = _keyed(record(base)), _keyed(BY_EDIT["none"])
    return {k for k in ours.keys() | excel.keys() if ours.get(k) != excel.get(k)}


def test_the_base_starts_as_excels(base):
    assert _starting_differences(base) == set()


WHOLE = [
    e
    for e in EDITS
    if e.id != "none"
    and BY_EDIT[e.id][0][3] == "saved"
    and e.id not in SKIPPED
    and (e.op in ("rename", "delete_sheet") or re.fullmatch(r"\d+:\d+|[A-Z]+:[A-Z]+", e.target))
]


@pytest.mark.parametrize("edit", WHOLE, ids=lambda e: e.id)
def test_the_parts_are_excels(edit, base, tmp_path):
    mover = _mover(edit)
    if mover.kind == "delete_sheet":
        mover = Edit(mover.kind, mover.sheet, sheets=mover.sheets, tables=mover.tables)
    out = tmp_path / "edited.xlsx"
    apply(base, out, mover)
    skip = _starting_differences(base)
    ours, excel = _keyed(record(out)), _keyed(r for r in BY_EDIT[edit.id] if r[0] != "result")
    wrong = sorted(
        (k, ours.get(k), excel.get(k))
        for k in ours.keys() | excel.keys()
        if k not in skip and ours.get(k) != excel.get(k)
    )
    assert wrong == []


@pytest.mark.parametrize("edit", EDITS, ids=lambda e: e.id)
def test_refusals_are_excels(edit, base):
    if edit.op in ("rename", "delete_sheet", "none"):
        return
    from tests.test_mover import to_edit

    parts = _sheet_parts(base)
    import zipfile

    with zipfile.ZipFile(base) as z:
        xml = z.read(parts[edit.sheet])
    result = BY_EDIT[edit.id][0][3]
    excel_declines = result.startswith("refused") or edit.id == "arr_del_inside"
    reason = refusal(to_edit(edit.op, edit.sheet, edit.target), xml)
    assert (reason is not None) == excel_declines, reason


# ins_cells_width shifts C7:H7, which holds formula cells (G7), and cells shifted across a span
# are not renumbered yet
SPANS = [
    e for e in EDITS if e.id not in {w.id for w in WHOLE} | SKIPPED | {"none", "ins_cells_width"}
]


@pytest.mark.parametrize(
    "edit",
    [e for e in SPANS if BY_EDIT[e.id][0][3] == "saved"],
    ids=lambda e: e.id,
)
def test_formulas_under_shifted_cells_are_excels(edit, base, tmp_path):
    # Cells shifted across column B only: no formula cell of the base moves (B holds numbers),
    # so every formula, a shared group split where its cells now read differently included, is
    # comparable; the cells themselves are not renumbered here (the module docstring says so).
    out = tmp_path / "edited.xlsx"
    apply(base, out, _mover(edit))
    ours = {k: v for k, v in _keyed(record(out)).items() if k[0] == "formula"}
    excel = {
        k: v
        for k, v in _keyed(r for r in BY_EDIT[edit.id] if r[0] != "result").items()
        if k[0] == "formula"
    }
    assert (
        sorted((k, ours.get(k), excel.get(k)) for k in ours | excel if ours.get(k) != excel.get(k))
        == []
    )
