"""A structural edit applied to a workbook's parts (``xlrecalc._structure``) against Excel's copies.

The capture's base workbook (``capture/structure_probe.py``'s ``build``) is edited part by part,
written as a plain zip (a program writes the parts through its part layer), and read back with the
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
from xlrecalc._grammar._mover import TABLE_EDITS, Edit
from xlrecalc._sheet_sizes import sheet_sizes
from xlrecalc._structure import (
    edit_chart,
    edit_comments,
    edit_drawing,
    edit_pivot_cache,
    edit_pivot_table,
    edit_sheet,
    edit_table,
    edit_threaded_comments,
    edit_vml,
    edit_workbook,
    effective_edit,
    refusal,
)

pytestmark = pytest.mark.filterwarnings(
    "ignore:structure.edit_chart is deprecated:DeprecationWarning"
)  # its results are still tested here

pytest.importorskip("openpyxl")  # the probe builds its base with it


def _sheet_parts(path: Path) -> dict[str, str]:
    import zipfile

    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    found = re.findall(r'<sheet\b[^>]*?name="([^"]*)"[^>]*?r:id="([^"]*)"', book)
    return {name: rels[rid] for name, rid in found}


def _drop_table(parts: dict[str, bytes], sheet_part: str, table_part: str) -> None:
    """A removed table's part, relationship, ``tablePart`` and content type taken out."""
    from pathlib import PurePosixPath

    p = PurePosixPath(sheet_part)
    rels_name = str(p.parent / "_rels" / (p.name + ".rels"))
    rid = next(k for k, v in _rels(parts, sheet_part).items() if v == table_part)
    rels = parts[rels_name].decode()
    parts[rels_name] = re.sub(rf'<Relationship\b[^>]*\bId="{rid}"[^>]*/>', "", rels).encode()
    xml = re.sub(rf'<tablePart\b[^>]*r:id="{rid}"[^>]*/>', "", parts[sheet_part].decode())
    left = len(re.findall(r"<tablePart\b", xml))
    xml = re.sub(r'(<tableParts\b[^>]*count=)"\d+"', rf'\g<1>"{left}"', xml)
    parts[sheet_part] = re.sub(r"<tableParts\b[^>]*>\s*</tableParts>", "", xml).encode()
    types = parts["[Content_Types].xml"].decode()
    parts["[Content_Types].xml"] = re.sub(
        rf'<Override\b[^>]*PartName="/{re.escape(table_part)}"[^>]*/>', "", types
    ).encode()
    del parts[table_part]


def apply(source: Path, target: Path, edit: Edit, platform: str = "windows") -> None:
    """``source`` with ``edit`` made, written to ``target``: the caller's glue, here a plain zip.

    The parts are rewritten by ``xlrecalc._structure`` and written with :mod:`zipfile`; a program
    writes them through its part layer instead (xlio's, which keeps every other part's stored
    bytes). Committed code uses only xlio's public names (``tests/test_io_boundary.py``). The
    edited sheet's tables decide the edit as made (``effective_edit``); its tables, drawing and
    notes follow it (anchors through the sheet's sizes on ``platform``), and every chart and pivot
    cache in the package.
    """
    import zipfile

    sheets = _sheet_parts(source)
    with zipfile.ZipFile(source) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    edited = sheets.get(edit.sheet)
    related = list(_rels(parts, edited).values()) if edited else []
    tables = [p for p in related if "/tables/" in p]
    made, cells = effective_edit(edit, [parts[p] for p in tables])
    styles = parts.get("xl/styles.xml")
    # the sheet's sizes before the edit, as the platform lays them out
    sizes = sheet_sizes(parts[edited], styles, platform=platform) if edited else None
    before = parts[edited] if edited else None  # a copy's or move's block, before the edit
    for name, part in sheets.items():
        if made.kind == "delete_sheet" and name == made.sheet:
            del parts[part]
            continue
        if part.startswith("xl/worksheets/"):
            here = name == made.sheet
            parts[part] = edit_sheet(
                parts[part],
                made,
                sheet=name,
                edited=here,
                cells=cells if here else None,
                source=before,
            )
    if made.kind in ("copy", "move") and edited:  # notes, drawings, tables of their own sheet
        for p in tables:
            parts[p] = edit_table(parts[p], made) or parts[p]
        for p in related:
            if "/comments" in p and p.endswith(".xml"):
                parts[p] = edit_comments(parts[p], made)
            elif p.endswith(".vml"):
                parts[p] = edit_vml(parts[p], made)
            elif re.search(r"/drawings/drawing\d+\.xml$", p):
                parts[p] = edit_drawing(parts[p], made)
    if made.kind in TABLE_EDITS:  # every table part of the workbook: its formulas may name it
        for p in [p for p in parts if re.fullmatch(r"xl/tables/table\d+\.xml", p)]:
            new = edit_table(parts[p], made)
            if new is None:
                _drop_table(parts, edited, p)
            else:
                parts[p] = new
    if made.kind in ("rows", "columns") and edited:
        for p in tables:
            new = edit_table(parts[p], made)
            if new is None:
                _drop_table(parts, edited, p)
            else:
                parts[p] = new
        for p in related:
            if re.search(r"/drawings/drawing\d+\.xml$", p):
                parts[p] = edit_drawing(parts[p], made, sizes=sizes)
            elif "/comments" in p and p.endswith(".xml"):
                parts[p] = edit_comments(parts[p], made)
            elif p.endswith(".vml"):
                parts[p] = edit_vml(parts[p], made)
            elif "/pivotTables/" in p:
                pivot = edit_pivot_table(parts[p], made)
                if pivot is None:  # the edit deletes the table: its part and relationship go
                    _drop_table(parts, edited, p)
                else:
                    parts[p] = pivot
            elif "/threadedComments/" in p:
                parts[p] = edit_threaded_comments(parts[p], made)
    for p in list(parts):
        if re.fullmatch(r"xl/charts/chart\d+\.xml", p):
            parts[p] = edit_chart(parts[p], made)
        elif re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", p):
            parts[p] = edit_pivot_cache(parts[p], made)
    parts["xl/workbook.xml"] = edit_workbook(parts["xl/workbook.xml"], made)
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
        elif kind in (*OBJECTS, "cf", "dv", "cf_x14", "dv_x14"):
            out[kind, where, key] = value
        elif kind == "note":
            out["note", where, value] = value
    return out


# The kinds of tables, charts, drawings and notes, compared item by item
OBJECTS = ("table", "anchor", "series", "note_vml", "table_detail", "marker")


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
    sheet unquoted, charts and drawings as ``_objects_as_excel_writes`` says, and T's rules naming
    S as x14 halves (as Excel saved the base)."""
    import zipfile

    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode().replace("&apos;S&apos;!", "S!").replace("'S'!", "S!")
    parts["xl/workbook.xml"] = book.encode()
    _objects_as_excel_writes(parts)
    t = _sheet_parts(path)["T"]
    xml = parts[t].decode()
    xml = re.sub(r"<conditionalFormatting\b.*?</conditionalFormatting>", "", xml, flags=re.S)
    xml = re.sub(r"<dataValidations\b.*?</dataValidations>", "", xml, flags=re.S)
    parts[t] = xml.replace("</worksheet>", _X14 + "</worksheet>").encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def _objects_as_excel_writes(parts: dict[str, bytes]) -> None:
    """Charts', drawings' and notes' items in Excel's forms: series formulas' sheet names quoted
    only where they need it, ``editAs`` omitted where it is the default, ``twoCell``, and a note
    without a box given the one Excel gives it (its unedited save of the base)."""
    for name, data in parts.items():
        if re.fullmatch(r"xl/charts/chart\d+\.xml", name):
            xml = re.sub(r"(?:'|&apos;)([A-Za-z]\w*)(?:'|&apos;)!", r"\1!", data.decode())
            parts[name] = xml.encode()
        elif re.fullmatch(r"xl/drawings/drawing\d+\.xml", name):
            parts[name] = data.replace(b' editAs="twoCell"', b"")
        elif name.endswith(".vml") and b"Anchor>" not in data:
            xml = re.sub(
                r"(<(\w+):SizeWithCells\s*/>)",
                r"\1<\2:Anchor>1, 6, 0, 2, 3, 8, 4, 1</\2:Anchor>",
                data.decode(),
            )
            parts[name] = xml.encode()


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


# Items not reproduced, (edit, key): strict, each must still differ. On a deleted sheet Excel
# files a series' categories under a filtered extension (c15:filteredCategoryTitle), leaving one
# <c:f>; both formulas are kept here, each #REF!.
NOT_REPRODUCED = {("del_sheet_first", ("series", "T", "1"))}


@pytest.mark.parametrize("edit", WHOLE, ids=lambda e: e.id)
def test_the_parts_are_excels(edit, base, tmp_path):
    from tests.test_mover import to_edit

    mover = to_edit(edit.op, edit.sheet, edit.target)  # the tables decide the edit as made
    out = tmp_path / "edited.xlsx"
    apply(base, out, mover, platform="mac")
    skip = _starting_differences(base)
    ours, excel = _keyed(record(out)), _keyed(r for r in BY_EDIT[edit.id] if r[0] != "result")
    wrong = sorted(
        (k, ours.get(k), excel.get(k))
        for k in ours.keys() | excel.keys()
        if k not in skip and ours.get(k) != excel.get(k)
    )
    listed = {k for e, k in NOT_REPRODUCED if e == edit.id}
    assert [w for w in wrong if w[0] not in listed] == []
    assert {w[0] for w in wrong} >= listed, "a listed item now matches: remove it"


@pytest.mark.parametrize("edit", EDITS, ids=lambda e: e.id)
def test_refusals_are_excels(edit, base):
    if edit.op in ("rename", "delete_sheet", "none"):
        return
    from tests.test_mover import to_edit

    parts = _sheet_parts(base)
    import zipfile

    with zipfile.ZipFile(base) as z:
        all_parts = {n: z.read(n) for n in z.namelist()}
    xml = all_parts[parts[edit.sheet]]
    tables = [all_parts[p] for p in _rels(all_parts, parts[edit.sheet]).values() if "/tables/" in p]
    result = BY_EDIT[edit.id][0][3]
    excel_declines = result.startswith("refused") or edit.id in SKIPPED
    reason = refusal(to_edit(edit.op, edit.sheet, edit.target), xml, tables)
    assert (reason is not None) == excel_declines, reason


SPANS = [e for e in EDITS if e.id not in {w.id for w in WHOLE} | SKIPPED | {"none"}]


@pytest.mark.parametrize(
    "edit",
    [e for e in SPANS if BY_EDIT[e.id][0][3] == "saved"],
    ids=lambda e: e.id,
)
def test_shifted_cells_are_excels(edit, base, tmp_path):
    # Cells shifted across a span: formulas (a shared group split where its cells now read
    # differently), merges the span cuts unmerged, hyperlinks, rules, notes and chart series
    out = tmp_path / "edited.xlsx"
    apply(base, out, _mover(edit), platform="mac")
    skip = _starting_differences(base)
    ours, excel = _keyed(record(out)), _keyed(r for r in BY_EDIT[edit.id] if r[0] != "result")
    wrong = sorted(
        (k, ours.get(k), excel.get(k))
        for k in ours.keys() | excel.keys()
        if k not in skip and ours.get(k) != excel.get(k)
    )
    assert wrong == []


@pytest.mark.parametrize("edit_id", ["tb_del_data", "del_sheet_first"])
def test_the_edit_as_made_is_the_movers(edit_id, base):
    # test_mover.py gives the mover these edits as Excel made them; the tables decide the same
    import zipfile

    from tests.test_mover import to_edit

    edit = next(e for e in EDITS if e.id == edit_id)
    with zipfile.ZipFile(base) as z:
        all_parts = {n: z.read(n) for n in z.namelist()}
    sheet = _sheet_parts(base)[edit.sheet]
    tables = [all_parts[p] for p in _rels(all_parts, sheet).values() if "/tables/" in p]
    made, _ = effective_edit(to_edit(edit.op, edit.sheet, edit.target), tables)
    assert made == _mover(edit)


# Excel for Windows' copies (tests/captures/windows/structure_edits.tsv): every edit it saves is
# compared kind by kind, from a base whose notes have Windows' own box; every edit it refuses
# (Excel for Mac silently skips two of them) is refused here.
WINDOWS = Path(__file__).with_name("captures") / "windows" / "structure_edits.tsv"


def _windows() -> dict[str, list[tuple[str, str, str, str]]]:
    out: dict[str, list[tuple[str, str, str, str]]] = {}
    for line in WINDOWS.read_text(encoding="utf-8").splitlines():
        if line and not line.startswith("#"):
            edit, kind, where, key, value = line.split("\t")
            out.setdefault(edit, []).append((kind, where, key, value))
    return out


BY_WINDOWS = _windows()


@pytest.fixture(scope="module")
def windows_base(tmp_path_factory) -> Path:
    import zipfile

    from capture.structure_probe import build

    path = tmp_path_factory.mktemp("structure_windows") / "base.xlsx"
    build(path)
    _as_excel_writes(path)
    box = next(v for k, _, _, v in BY_WINDOWS["none"] if k == "note_vml")
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    for name in [n for n in parts if n.endswith(".vml")]:
        parts[name] = parts[name].replace(b"1, 6, 0, 2, 3, 8, 4, 1", box.encode())
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def test_the_windows_base_starts_as_windows(windows_base):
    ours, excel = _keyed(record(windows_base)), _keyed(BY_WINDOWS["none"])
    assert sorted(k for k in ours.keys() | excel.keys() if ours.get(k) != excel.get(k)) == []


@pytest.mark.parametrize("edit", [e for e in EDITS if e.id != "none"], ids=lambda e: e.id)
def test_the_parts_are_windows(edit, windows_base, tmp_path):
    import zipfile

    from tests.test_mover import to_edit

    mover = to_edit(edit.op, edit.sheet, edit.target)
    if BY_WINDOWS[edit.id][0][3] != "saved":
        if edit.op in ("rename", "delete_sheet"):
            return
        with zipfile.ZipFile(windows_base) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        sheet = _sheet_parts(windows_base)[edit.sheet]
        tables = [parts[p] for p in _rels(parts, sheet).values() if "/tables/" in p]
        assert refusal(mover, parts[sheet], tables) is not None
        return
    out = tmp_path / "edited.xlsx"
    apply(windows_base, out, mover)
    ours = _keyed(record(out))
    excel = _keyed(r for r in BY_WINDOWS[edit.id] if r[0] != "result")
    wrong = sorted(
        (k, ours.get(k), excel.get(k))
        for k in ours.keys() | excel.keys()
        if ours.get(k) != excel.get(k)
    )
    listed = {k for e, k in NOT_REPRODUCED if e == edit.id}
    assert [w for w in wrong if w[0] not in listed] == []
    assert {w[0] for w in wrong} >= listed, "a listed item now matches: remove it"
