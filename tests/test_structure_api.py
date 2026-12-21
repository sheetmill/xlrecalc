"""``xlrecalc.structure``: the public structural edits.

The private layer is compared with Excel's copies in ``tests/test_structure.py`` and its
siblings. Here: every captured edit, made through the public constructors, is the edit those
tests apply, and each public function gives the private function's bytes for it on the captured
base, so the public layer gives what the captures hold.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from capture.structure_probe import EDITS, SHEETS, _rels

from tests.test_mover import to_edit
from tests.test_structure import _as_excel_writes, _sheet_parts
from xlrecalc import _structure, structure
from xlrecalc._prefixes import VML, plain
from xlrecalc.structure import Edit

pytestmark = pytest.mark.filterwarnings(
    "ignore:structure.edit_chart is deprecated:DeprecationWarning"
)  # its results are still tested here

CAPTURES = Path(__file__).with_name("captures")


def _col(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def public(op: str, sheet: str, target: str) -> Edit:
    """The probe's edit through the public constructors."""
    if op == "rename":
        return Edit.rename_sheet(sheet, target)
    if op == "delete_sheet":
        return Edit.delete_sheet(sheet, SHEETS)
    insert = op.startswith("insert")
    if m := re.fullmatch(r"(\d+):(\d+)", target):
        a, b = int(m[1]), int(m[2])
        make = Edit.insert_rows if insert else Edit.delete_rows
        return make(sheet, a, b - a + 1)
    if m := re.fullmatch(r"([A-Z]+):([A-Z]+)", target):
        a, b = _col(m[1]), _col(m[2])
        make = Edit.insert_columns if insert else Edit.delete_columns
        return make(sheet, a, b - a + 1)
    m = re.fullmatch(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?", target)
    assert m, target
    c1, r1 = _col(m[1]), int(m[2])
    c2, r2 = (_col(m[3]), int(m[4])) if m[3] else (c1, r1)
    if op in ("insert_down", "delete_up"):
        make = Edit.insert_rows if insert else Edit.delete_rows
        return make(sheet, r1, r2 - r1 + 1, span=(c1, c2))
    make = Edit.insert_columns if insert else Edit.delete_columns
    return make(sheet, c1, c2 - c1 + 1, span=(r1, r2))


CAPTURED = [e for e in EDITS if e.op != "none"]


def _shapes(part: bytes, edit: _structure.Edit) -> bytes:
    """The private layer's legacy drawing, as the public layer gives it: openpyxl names its
    namespaces ns0, ns1, ns2, which the public layer gives the names Excel writes first, keeping
    the part as it was where the edit changes nothing."""
    own = plain(part, VML)
    assert own != part
    made = _structure.edit_vml(own, edit)
    return part if made == own else made


@pytest.mark.parametrize("edit", CAPTURED, ids=lambda e: e.id)
def test_the_constructors_make_the_captured_edits(edit):
    assert public(edit.op, edit.sheet, edit.target)._edit == to_edit(
        edit.op, edit.sheet, edit.target
    )


@pytest.fixture(scope="module")
def parts(tmp_path_factory) -> tuple[dict[str, bytes], dict[str, str]]:
    pytest.importorskip("openpyxl")  # the captured base is built with it
    from capture.structure_probe import build

    path: Path = tmp_path_factory.mktemp("structure_api") / "base.xlsx"
    build(path)
    _as_excel_writes(path)
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}, _sheet_parts(path)


@pytest.mark.parametrize("edit", CAPTURED, ids=lambda e: e.id)
def test_each_function_gives_the_private_layers_bytes(edit, parts):
    all_parts, sheets = parts
    made_public = public(edit.op, edit.sheet, edit.target)
    private = to_edit(edit.op, edit.sheet, edit.target)
    edited = sheets[edit.sheet]
    related = list(_rels(all_parts, edited).values())
    tables = [all_parts[p] for p in related if "/tables/" in p]
    pivots = [all_parts[p] for p in related if "/pivotTables/" in p]
    got = structure.refusal(made_public, all_parts[edited], tables, pivots)
    private_got = _structure.refusal(private, all_parts[edited], tables, pivots)
    assert (got.code, got.message) == private_got if got else private_got is None
    made, cells = structure.effective_edit(made_public, tables)
    made_private, cells_private = _structure.effective_edit(private, tables)
    assert made._edit == made_private
    assert cells == cells_private
    for name, part in sheets.items():
        here = name == edit.sheet
        assert structure.edit_sheet(
            all_parts[part], made, sheet=name, edited=here, cells=cells if here else None
        ) == _structure.edit_sheet(
            all_parts[part], made_private, sheet=name, edited=here,
            cells=cells_private if here else None,
        )  # fmt: skip
    for table in tables:
        assert structure.edit_table(table, made) == _structure.edit_table(table, made_private)
    for p in related:
        part = all_parts[p]
        if "/comments" in p and p.endswith(".xml"):
            assert structure.edit_notes(part, made) == _structure.edit_comments(part, made_private)
        elif p.endswith(".vml"):
            assert structure.edit_note_shapes(part, made) == _shapes(part, made_private)
        elif "/threadedComments/" in p:
            assert structure.edit_threaded_comments(part, made) == (
                _structure.edit_threaded_comments(part, made_private)
            )
    workbook = all_parts["xl/workbook.xml"]
    assert structure.edit_workbook(workbook, made) == _structure.edit_workbook(
        workbook, made_private
    )
    assert structure.move("S!B7+C8", made, host="T") == _structure.move(
        "S!B7+C8", made_private, host="T"
    )


def test_an_edit_is_made_only_by_its_constructors():
    with pytest.raises(TypeError, match="constructors"):
        Edit()
    edit = Edit.insert_rows("Data", 8, 2)
    with pytest.raises(AttributeError):
        edit.count = 3  # type: ignore[attr-defined]
    with pytest.raises(AttributeError):
        edit.kind  # type: ignore[attr-defined]  # noqa: B018
    assert edit == Edit.insert_rows("Data", 8, 2)
    assert hash(edit) == hash(Edit.insert_rows("Data", 8, 2))
    assert edit != Edit.delete_rows("Data", 8, 2)
    assert repr(edit) == "Edit.insert_rows('Data', 8, 2)"
    assert repr(Edit.delete_columns("Data", 3, span=(2, 4))) == (
        "Edit.delete_columns('Data', 3, 1, span=(2, 4))"
    )
    assert repr(Edit.rename_sheet("Data", "Sales")) == "Edit.rename_sheet('Data', 'Sales')"
    assert repr(Edit.delete_sheet("b", ["a", "B"])) == "Edit.delete_sheet('b', ['a', 'B'])"


@pytest.mark.parametrize(
    "make",
    [
        lambda: Edit.insert_rows("Data", 0),
        lambda: Edit.insert_rows("Data", 1, 0),
        lambda: Edit.delete_rows("Data", 1048576, 2),
        lambda: Edit.insert_columns("Data", 16385),
        lambda: Edit.insert_rows("Data", 1, span=(3, 2)),
        lambda: Edit.insert_columns("Data", 1, span=(1, 1048577)),
        lambda: Edit.insert_rows("Data", True),
        lambda: Edit.insert_rows("", 1),
        lambda: Edit.rename_sheet("Data", ""),
        lambda: Edit.delete_sheet("Gone", ["Data"]),
    ],
)
def test_an_edit_outside_the_sheet_is_refused(make):
    with pytest.raises(ValueError, match=r"outside|span|name|among"):
        make()


def test_the_xml_is_given_by_position():
    edit = Edit.rename_sheet("Data", "Sales")
    with pytest.raises(TypeError):
        structure.edit_workbook(xml=b"<workbook/>", edit=edit)  # type: ignore[call-arg]


def test_it_is_public():
    assert set(structure.__all__) == {
        "Edit", "Refusal", "Sizes", "edit_chart", "edit_control_properties", "edit_drawing",
        "edit_note_shapes", "edit_notes",
        "edit_pivot_cache", "edit_pivot_table", "edit_sheet", "edit_table",
        "edit_threaded_comments", "edit_workbook", "effective_edit", "fill_table_column", "move",
        "names_read",
        "qualify", "refusal", "sheet_sizes",
    }  # fmt: skip


_SHEET = (
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac">'
    '<dimension ref="{dim}"/><sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/>'
    "<sheetData>{rows}</sheetData></worksheet>"
)


def _sheet(dim: str, rows: str) -> bytes:
    return _SHEET.format(dim=dim, rows=rows).encode()


def test_a_row_the_delete_empties_goes_and_the_dimension_shrinks():
    rows = (
        '<row r="1" spans="1:5" x14ac:dyDescent="0.25">'
        '<c r="A1"><v>1</v></c><c r="E1"><v>2</v></c></row>'
        '<row r="9" x14ac:dyDescent="0.25"><c r="E9"><v>3</v></c></row>'
        '<row r="10" ht="30" customHeight="1"><c r="E10"><v>4</v></c></row>'
    )  # fmt: skip
    edit = Edit.delete_columns("S", 5)
    out = structure.edit_sheet(_sheet("A1:E10", rows), edit, sheet="S", edited=True).decode()
    assert '<row r="9"' not in out  # emptied, nothing else held
    assert '<row r="10" ht="30" customHeight="1"/>' in out  # its height kept
    assert '<dimension ref="A1"/>' in out


def test_a_row_a_shift_makes_takes_the_sheets_descent():
    rows = (
        '<row r="1" x14ac:dyDescent="0.25"><c r="A1"><v>1</v></c></row>'
        '<row r="2" x14ac:dyDescent="0.25"><c r="A2"><v>2</v></c></row>'
    )
    edit = Edit.insert_rows("S", 1, 2, span=(1, 1))  # A1:A2 shifted down
    out = structure.edit_sheet(_sheet("A1:A2", rows), edit, sheet="S", edited=True).decode()
    assert '<row r="3" x14ac:dyDescent="0.25"><c r="A3">' in out
    assert '<row r="4" x14ac:dyDescent="0.25"><c r="A4">' in out
    assert '<dimension ref="A3:A4"/>' in out


def _objects_base(path: Path) -> Path:
    from capture.structure_objects_probe import build

    from tests.test_structure import _objects_as_excel_writes

    build(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    _objects_as_excel_writes(parts)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def _more_base(path: Path) -> Path:
    from tests.test_structure_more import CAPTURED as MORE
    from tests.test_structure_more import _base

    return _base(path, MORE)


@pytest.mark.parametrize("probe", ["structure_objects", "structure_more"])
def test_the_notes_functions_give_the_private_layers_bytes(probe, tmp_path):
    pytest.importorskip("openpyxl")  # the probes build their bases with it
    from importlib import import_module

    edits = import_module(f"capture.{probe}_probe").EDITS
    make = _objects_base if probe == "structure_objects" else _more_base
    path = make(tmp_path / "base.xlsx")
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheets = _sheet_parts(path)
    seen = set()
    for e in edits:
        if e.op in ("none", "rename", "delete_sheet"):
            continue
        made, private = public(e.op, e.sheet, e.target), to_edit(e.op, e.sheet, e.target)
        for p in _rels(parts, sheets[e.sheet]).values():
            part = parts[p]
            if "/comments" in p and p.endswith(".xml"):
                seen.add("notes")
                assert structure.edit_notes(part, made) == _structure.edit_comments(part, private)
            elif p.endswith(".vml"):
                seen.add("shapes")
                assert structure.edit_note_shapes(part, made) == _shapes(part, private)
            elif "/threadedComments/" in p:
                seen.add("threaded")
                assert structure.edit_threaded_comments(part, made) == (
                    _structure.edit_threaded_comments(part, private)
                )
    assert seen >= ({"notes", "shapes"} if probe == "structure_objects" else {"threaded"})


_ARRAY_DOWN = '<row r="1"><c r="A1"><f t="array" ref="A1:A3">1</f></c></row>'
_ARRAY_ACROSS = '<row r="1"><c r="A1"><f t="array" ref="A1:C1">1</f></c></row>'
_LAST_ROW = '<row r="1048576"><c r="A1048576"><v>1</v></c></row>'


@pytest.mark.parametrize(
    ("make", "rows", "code"),
    [
        (lambda: Edit.insert_rows("S", 2), _ARRAY_DOWN, "rows.legacy_array"),
        (lambda: Edit.delete_columns("S", 2), _ARRAY_ACROSS, "columns.legacy_array"),
        (lambda: Edit.insert_rows("S", 1, span=(1, 1)), _LAST_ROW, "cells.off_grid"),
    ],
)
def test_a_refusal_has_a_code_and_a_message(make, rows, code):
    sheet = f"<worksheet><sheetData>{rows}</sheetData></worksheet>".encode()
    got = structure.refusal(make(), sheet)
    assert got is not None
    assert got.code == code
    assert str(got) == got.message
    with pytest.raises(AttributeError):
        got.code = "x"  # type: ignore[misc]


@pytest.mark.parametrize("probe", ["structure_objects", "structure_more"])
def test_the_drawing_chart_and_pivot_functions_give_the_private_layers_bytes(probe, tmp_path):
    pytest.importorskip("openpyxl")  # the probes build their bases with it
    from importlib import import_module

    from xlrecalc._sheet_sizes import sheet_sizes as private_sizes

    edits = import_module(f"capture.{probe}_probe").EDITS
    make = _objects_base if probe == "structure_objects" else _more_base
    path = make(tmp_path / "base.xlsx")
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheets = _sheet_parts(path)
    styles = parts.get("xl/styles.xml")
    seen = set()
    for e in edits:
        if e.op == "none":
            continue
        made, private = public(e.op, e.sheet, e.target), to_edit(e.op, e.sheet, e.target)
        for p, part in parts.items():
            if re.fullmatch(r"xl/charts/chart\d+\.xml", p):
                seen.add("chart")
                assert structure.edit_chart(part, made) == _structure.edit_chart(part, private)
            elif re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", p):
                seen.add("cache")
                assert structure.edit_pivot_cache(part, made) == (
                    _structure.edit_pivot_cache(part, private)
                )
        if e.op in ("rename", "delete_sheet"):
            continue
        sheet_xml = parts[sheets[e.sheet]]
        for platform in ("windows", "mac"):
            sizes = structure.sheet_sizes(sheet_xml, styles, platform=platform)
            theirs = private_sizes(sheet_xml, styles, platform=platform)
            for p in _rels(parts, sheets[e.sheet]).values():
                if re.search(r"/drawings/drawing\d+\.xml$", p):
                    seen.add("drawing")
                    assert structure.edit_drawing(parts[p], made, sizes=sizes) == (
                        _structure.edit_drawing(parts[p], private, sizes=theirs)
                    )
                elif "/pivotTables/" in p:
                    seen.add("pivot")
                    assert structure.edit_pivot_table(parts[p], made) == (
                        _structure.edit_pivot_table(parts[p], private)
                    )
    # structure_more's pivot table is on a sheet no captured row or column edit touches
    assert seen >= ({"drawing", "chart"} if probe == "structure_objects" else {"cache"})


def test_sizes_are_made_by_sheet_sizes():
    with pytest.raises(TypeError, match="sheet_sizes"):
        structure.Sizes()
    sizes = structure.sheet_sizes(b"<worksheet><sheetData/></worksheet>", platform="mac")
    with pytest.raises(AttributeError):
        sizes.rows = {}  # type: ignore[attr-defined]


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_sizes_are_the_sheet_grids(platform):
    """xlformat's SheetGrid walks the lines: heights cut to whole device units, hidden lines 0."""
    import xlformat

    from xlrecalc._sheet_sizes import sheet_sizes as private_sizes

    xml = (
        b'<worksheet><sheetFormatPr defaultRowHeight="15"/><cols><col min="2" max="2" width="20"/>'
        b'<col min="3" max="4" width="9" hidden="1"/></cols><sheetData><row r="2" ht="14.7"/>'
        b'<row r="3" ht="30" hidden="1"/><row r="5" hidden="1"/></sheetData></worksheet>'
    )
    got = private_sizes(xml, None, platform=platform)
    grid = xlformat.SheetGrid(
        column_widths={2: 20.0},
        row_heights={2: 14.7},
        hidden_columns=[3, 4],
        hidden_rows=[3, 5],
        default_row_height=15.0,
        normal_font=("Calibri", 11),
        platform=platform,
    )
    assert got.rows[1] == round((grid.row_top(3) - grid.row_top(2)) * 12700)
    # 14.7 points: 19.6 pixels drawn 19 on Windows, 14 points on the Mac (cut, not rounded)
    assert got.rows[1] == (19 * 9525 if platform == "windows" else 14 * 12700)
    assert got.rows[2] == got.rows[4] == 0
    assert got.columns[2] == got.columns[3] == 0
    assert got.columns[1] == round((grid.column_left(3) - grid.column_left(2)) * 12700)
    assert got.row == round(grid.row_top(2) * 12700)


def _rows_capture(platform: str) -> dict[str, list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    out: dict[str, list[str]] = {}
    for line in (folder / "structure_rows.tsv").read_text(encoding="utf-8").splitlines():
        if line and not line.startswith("#"):
            edit, kind, *rest = line.split("\t")
            if kind != "result":
                out.setdefault(edit, []).append("\t".join([kind, *rest]))
    return out


def _as_excel_saves(xml: str, descent: str) -> str:
    """openpyxl's sheet as Excel saves it, as far as the records go: each row's descent, and a
    record for each cell the merge M1:N2 covers (they carry its fill)."""
    xml = xml.replace(
        "<worksheet ",
        '<worksheet xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" ',
        1,
    )
    xml = re.sub(
        r"<sheetFormatPr\b([^>]*?)/>",
        rf'<sheetFormatPr\1 x14ac:dyDescent="{descent}"/>',
        xml,
    )
    xml = re.sub(r'(<c r="M1"[^>]*>.*?</c>)', r'\1<c r="N1" s="1"/>', xml, count=1)
    xml = re.sub(
        r'(<row r="2"[^>]*>.*?)(</row>)', r'\1<c r="M2" s="1"/><c r="N2" s="1"/>\2', xml, count=1
    )
    return re.sub(r"<row\b([^>]*?)(/?)>", rf'<row\1 x14ac:dyDescent="{descent}"\2>', xml)


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_rows_and_records_after_an_edit_are_excels(platform, tmp_path):
    # Capture structure_rows: rows an edit empties go, the dimension is the box of the cells left,
    # a row a shift makes takes the sheet's descent, a cut merge keeps no empty covered record
    pytest.importorskip("openpyxl")
    from capture.structure_rows_probe import EDITS, build, rows

    def norm(records: list[str]) -> list[str]:
        return sorted(re.sub(r"s=\d+", "s", r) for r in records)

    captured = _rows_capture(platform)
    descent = "0.2" if platform == "mac" else "0.25"
    base = tmp_path / "base.xlsx"
    build(base)
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    name = "xl/worksheets/sheet1.xml"
    parts[name] = _as_excel_saves(parts[name].decode(), descent).encode()
    for e in EDITS:
        xml = parts[name]
        if e.op != "none":
            made, _cells = structure.effective_edit(public(e.op, e.sheet, e.target), [])
            xml = structure.edit_sheet(xml, made, sheet="S", edited=True)
        out = tmp_path / f"{e.id}.xlsx"
        with zipfile.ZipFile(out, "w") as z:
            z.writestr(name, xml)
        ours = ["\t".join(r) for r in rows(out)]
        assert norm(ours) == norm(captured[e.id]), e.id


def _sheet_capture(platform: str) -> dict[str, list[str]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    out: dict[str, list[str]] = {}
    for line in (folder / "structure_sheet.tsv").read_text(encoding="utf-8").splitlines():
        if line and not line.startswith("#"):
            edit, kind, *rest = line.split("\t")
            out.setdefault(edit, []).append("\t".join([kind, *rest]))
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
def test_the_sheets_filter_and_breaks_after_an_edit_are_excels(platform, tmp_path):
    # Capture structure_sheet: the sheet's own auto filter, its filtered columns and its page
    # breaks; cells shifted through the filter are refused. (Excel keeps no sort state openpyxl
    # writes, so none is compared.)
    pytest.importorskip("openpyxl")
    from capture.structure_sheet_probe import EDITS, build, sheet_items

    captured = _sheet_capture(platform)
    base = tmp_path / "base.xlsx"
    build(base)
    with zipfile.ZipFile(base) as z:
        name = "xl/worksheets/sheet1.xml"
        xml = z.read(name).decode()
    xml = re.sub(r"<sortState\b.*?</sortState>", "", xml, flags=re.S)
    xml = xml.replace(' min="0"', "")
    for e in EDITS:
        result = next(r for r in captured[e.id] if r.startswith("result"))
        edit = public(e.op, e.sheet, e.target) if e.op != "none" else None
        if edit is not None and result.split("\t")[-1].startswith("refused"):
            got = structure.refusal(edit, xml.encode())
            assert got is not None, e.id
            assert got.code == "cells.auto_filter"
            continue
        out_xml = xml.encode()
        if edit is not None:
            assert structure.refusal(edit, out_xml) is None, e.id
            made, _cells = structure.effective_edit(edit, [])
            out_xml = structure.edit_sheet(out_xml, made, sheet="S", edited=True)
        out = tmp_path / f"{e.id}.xlsx"
        with zipfile.ZipFile(out, "w") as z:
            z.writestr(name, out_xml)
        ours = ["\t".join(r) for r in sheet_items(out)]
        assert sorted(ours) == sorted(r for r in captured[e.id] if not r.startswith("result"))
