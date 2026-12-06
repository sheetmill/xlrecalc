"""Tables converted and renamed, columns renamed (``xlrecalc._structure``) against Excel's copies
on both platforms (capture ``structure_table_names``).

Each captured edit is made by the ``Edit`` that names it on the probe's base, written as a plain zip
(``tests.test_structure.apply``) and read back with the probe's own ``items``. Compared: every
formula's stored text and attributes (not its value: nothing is recalculated here), the defined
names, the tables (columns, calculated column and total row formulas) and the constants of the
table's sheet. A rename Excel does not make as asked (the Windows name box leaves the table as it
was, the Mac's object model takes another name, either one cuts a long name or changes another
column's) is refused.
"""

from __future__ import annotations

import re
import zipfile
from collections import defaultdict
from pathlib import Path

import pytest
from capture import structure_table_names_probe as probe
from capture.structure_probe import _cell_text

from tests.test_structure import _sheet_parts, apply
from xlrecalc._grammar._mover import Edit
from xlrecalc._structure import refusal

pytest.importorskip("openpyxl")  # the probe builds its base with it

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("mac", "windows")


def _rows(platform: str) -> dict[str, list[tuple[str, ...]]]:
    name = f"{probe.NAME}.tsv"
    path = CAPTURES / (name if platform == "mac" else f"windows/{name}")
    out: dict[str, list[tuple[str, ...]]] = defaultdict(list)
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            edit, *rest = line.split("\t")
            out[edit].append(tuple(rest))
    return out


def made_as(edit: probe.Edit) -> Edit | None:
    """The structural edit a captured one is; ``None`` for a formula or value entered."""
    if edit.op == "convert":
        return Edit("convert_table", "S", table="Tb")
    if edit.op == "rename_table":
        return Edit("rename_table", "S", table="Tb", name=edit.value)
    if edit.target == "C2" and edit.op in ("set_value", "clear"):
        new = "" if edit.op == "clear" else edit.value
        return Edit("rename_column", "S", table="Tb", column="Amount", name=new)
    if edit.op == "insert_right":
        return Edit("columns", "S", 5, 1)
    if edit.op == "delete_left":
        return Edit("columns", "S", 3, -1)
    if edit.op == "insert_down":
        return Edit("rows", "S", 4, 1)
    if edit.op == "rename":
        return Edit("rename", "S", name=edit.target)
    if edit.op == "delete_sheet":
        return Edit("delete_sheet", "S", sheets=("S", "O"))
    return None


def _key(rows) -> set[tuple[str, ...]]:
    """The rows compared: a formula's attributes and text, names, tables, constants' text."""
    out: set[tuple[str, ...]] = set()
    for kind, where, key, value in rows:
        if kind == "formula":
            attrs, text = value.split("|")[:2]
            out.add((kind, where, key, f"{attrs}|{text}"))
        elif kind == "cell":
            out.add((kind, where, key, value.split("|", 1)[1]))
        elif kind in ("name", "scope", "table", "table_name"):
            out.add((kind, where, key, value))
    return out


def _items(path: Path) -> set[tuple[str, ...]]:
    """The probe's records of a workbook, as the capture writes them."""
    return _key([tuple(map(_cell_text, r)) for r in probe.items(path)])


@pytest.fixture(scope="module")
def base(tmp_path_factory) -> Path:
    path = tmp_path_factory.mktemp(probe.NAME) / "base.xlsx"
    probe.build(path)
    return path


def _taken(edit: probe.Edit, rows) -> bool:
    """Whether Excel made the rename as asked: the table or the column has the name given."""
    value = _cell_text(edit.value)
    if edit.op == "rename_table":
        names = {(r[2], r[3]) for r in rows if r[0] == "table_name" and r[1] == "S"}
        return names == {(value, value)}
    if edit.op == "clear":
        return False  # the column is named Column1
    columns = next(r[3] for r in rows if r[0] == "table" and r[1] == "S").split(";", 3)[3]
    names = [c.split("~")[0] for c in columns.split("|")]
    return names[1] == value and names[2] == "Rate"


CASES = [
    (p, e)
    for p in PLATFORMS
    for e in probe.EDITS
    if made_as(e) is not None and e.route in ("both", "mac" if p == "mac" else "windows")
]


@pytest.mark.parametrize(("platform", "edit"), CASES, ids=lambda x: getattr(x, "id", x))
def test_table_edits_are_excels(platform, edit, base, tmp_path):
    rows = _rows(platform)
    saved = rows[edit.id][0][3].split()[0] == "saved"
    made = made_as(edit)
    assert made is not None
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = _sheet_parts(base)["S"]
    tables = [v for k, v in parts.items() if "/tables/" in k]
    names = [re.search(rb'displayName="([^"]*)"', t)[1].decode() for t in tables]  # type: ignore[index]
    got = refusal(made, parts[sheet], tables, workbook=parts["xl/workbook.xml"], table_names=names)
    if not saved or (
        edit.op in ("rename_table", "set_value", "clear") and not _taken(edit, rows[edit.id])
    ):
        assert got is not None
        assert got[0].startswith("table.")
        return
    assert got is None
    out = tmp_path / "edited.xlsx"
    apply(base, out, made, platform=platform)
    start = _items(base) ^ _key(rows["none"])
    ours, excel = _items(out), _key(rows[edit.id])
    assert {r for r in ours ^ excel if r not in start} == set()


TABLE = (
    b'<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="Tb" '
    b'displayName="Tb" ref="B2:D5" totalsRowCount="1"><autoFilter ref="B2:D4"/>'
    b'<tableColumns count="3"><tableColumn id="1" name="Item"/>'
    b'<tableColumn id="2" name="Amount"/><tableColumn id="3" name="Line_x000a_Two">'
    b"<calculatedColumnFormula>Tb[[#This Row],[Amount]]*2</calculatedColumnFormula>"
    b"</tableColumn></tableColumns></table>"
)


def _made(edit: Edit) -> Edit:
    from xlrecalc._structure import effective_edit

    return effective_edit(edit, [TABLE])[0]


def test_an_unqualified_reference_reads_the_table_holding_its_cell():
    """Another writer's ``[@Amount]`` or ``[Amount]`` in the table, where Excel names the table."""
    from xlrecalc._grammar._mover import move

    convert = _made(Edit("convert_table", "S", table="tb"))
    assert move("[@Amount]*2", convert, host="S", cell=(3, 4)) == "S!$C3*2"
    assert move("SUM([Amount])", convert, host="S", cell=(5, 3)) == "SUM(S!$C$3:$C$4)"
    assert move("SUM([Amount])", convert, host="T", cell=(5, 3)) == "SUM([Amount])"  # no table
    rename = _made(Edit("rename_column", "S", table="Tb", column="amount", name="Qty #"))
    assert move("[@Amount]+[Item]", rename, host="S", cell=(3, 4)) == "[@Qty '#]+[Item]"
    assert move("SUM(Tb[[Amount]:[Item]])", rename, host="T") == "SUM(Tb[[Qty '#]:[Item]])"


def test_a_this_row_reference_without_its_cell_reads_the_data_rows():
    """Captured outside the rows (I17: ``S!$B3:$G5``); a defined name has no cell (not captured)."""
    from xlrecalc._grammar._mover import move

    convert = _made(Edit("convert_table", "S", table="Tb"))
    assert move("Tb[[#This Row],[Amount]]", convert, host=None) == "S!$B3:$D4"
    assert move("Tb[#Totals]", _made(Edit("convert_table", "S", table="Tb")), host=None) == (
        "S!$B$5:$D$5"
    )


def test_a_column_name_with_a_line_break_is_found_and_written_escaped():
    from xlrecalc._structure import edit_table

    made = _made(Edit("rename_column", "S", table="Tb", column="Line\nTwo", name="One\nLine"))
    xml = edit_table(TABLE, made)
    assert xml is not None
    assert b'name="One_x000a_Line"' in xml
    assert b'name="Amount"' in xml


def test_a_pivot_cache_reading_the_table_follows_it():
    """Not captured: a pivot table's source given by the table's name."""
    from xlrecalc._structure import edit_pivot_cache

    cache = b'<cacheSource type="worksheet"><worksheetSource name="Tb"/></cacheSource>'
    renamed = edit_pivot_cache(cache, _made(Edit("rename_table", "S", table="Tb", name="Sales")))
    assert renamed == b'<cacheSource type="worksheet"><worksheetSource name="Sales"/></cacheSource>'
    converted = edit_pivot_cache(cache, _made(Edit("convert_table", "S", table="Tb")))
    assert converted == (
        b'<cacheSource type="worksheet"><worksheetSource ref="B2:D4" sheet="S"/></cacheSource>'
    )


def test_the_public_edits_name_themselves():
    from xlrecalc.structure import Edit as Public

    assert repr(Public.convert_to_range("S", "Tb")) == "Edit.convert_to_range('S', 'Tb')"
    assert repr(Public.rename_table("S", "Tb", "Sales")) == "Edit.rename_table('S', 'Tb', 'Sales')"
    assert repr(Public.rename_table_column("S", "Tb", "A", "B")) == (
        "Edit.rename_table_column('S', 'Tb', 'A', 'B')"
    )
    with pytest.raises(ValueError, match="non-empty"):
        Public.rename_table("S", "Tb", "")


def test_a_table_or_column_the_sheet_lacks_is_an_error():
    from xlrecalc._structure import effective_edit

    with pytest.raises(ValueError, match="no table 'Nope'"):
        effective_edit(Edit("convert_table", "S", table="Nope"), [TABLE])
    with pytest.raises(ValueError, match="no column 'Nope'"):
        refusal(Edit("rename_column", "S", table="Tb", column="Nope", name="X"), b"", [TABLE])


def test_rows_inserted_into_a_table_take_its_calculated_columns():
    """Captured (insert_row); a row past the table's data rows takes none."""
    from xlrecalc._structure import effective_edit

    inside = effective_edit(Edit("rows", "S", 4, 2), [TABLE])[0]
    assert inside.fills == (
        (4, 4, "Tb[[#This Row],[Amount]]*2"),
        (5, 4, "Tb[[#This Row],[Amount]]*2"),
    )
    assert effective_edit(Edit("rows", "S", 7, 1), [TABLE])[0].fills == ()


FILLS = [
    (p, e)
    for p in PLATFORMS
    for e in probe.EDITS
    if e.op == "set_formula" and e.route in ("both", "mac" if p == "mac" else "windows")
]


@pytest.mark.parametrize(("platform", "edit"), FILLS, ids=lambda x: getattr(x, "id", x))
def test_a_formula_entered_in_a_table_fills_as_excel(platform, edit, base, tmp_path):
    """``structure.fill_table_column``, or the one cell where it gives ``None``."""
    from xlrecalc import file_formula
    from xlrecalc._structure import _Formula, _set_cells
    from xlrecalc.structure import fill_table_column

    rows = _rows(platform)
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = _sheet_parts(base)["S"]
    table = next(k for k, v in parts.items() if "/tables/" in k and b'displayName="Tb"' in v)
    text = file_formula(edit.value, dynamic=False)
    got = fill_table_column(parts[sheet], parts[table], edit.target, text, sheet="S")
    if got is None:  # the caller sets the cell, its references named as Excel stores them
        from xlrecalc._grammar._structured import qualify
        from xlrecalc._structure import _geometry, _table

        tb = _geometry(_table(parts[table].decode()), "S")
        cells = {edit.target: _Formula(qualify(text, {"tb": tb}, tb))}
        parts[sheet] = _set_cells(parts[sheet].decode(), cells).encode()
    else:
        parts[sheet], parts[table] = got
    out = tmp_path / "filled.xlsx"
    with zipfile.ZipFile(out, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    start = _items(base) ^ _key(rows["none"])
    ours, excel = _items(out), _key(rows[edit.id])
    assert {r for r in ours ^ excel if r not in start} == set()


@pytest.mark.parametrize(("platform", "edit"), FILLS, ids=lambda x: getattr(x, "id", x))
def test_workbook_set_formula_fills_a_table_column_as_excel(platform, edit, base, tmp_path):
    """The cells holding formulas, each formula's text and every value, as Excel saved them."""
    import xlrecalc

    rows = _rows(platform)
    wb = xlrecalc.load(base, platform=platform)
    wb.set_formula(f"S!{edit.target}", edit.value)
    out = tmp_path / "set.xlsx"
    wb.save(out)

    def formulas(found) -> dict[tuple[str, str], tuple[str, str, str]]:
        return {
            (r[1], r[2]): (r[3].split("|")[1], r[3].split("|")[3], r[3].split("|")[4])
            for r in found
            if r[0] == "formula" and r[1] == "S"
        }

    ours = formulas([tuple(map(_cell_text, r)) for r in probe.items(out)])
    excel = formulas(rows[edit.id])
    texts = {k: v[0] for k, v in ours.items()}
    # Excel writes the A1 fill as one shared formula: its members hold no text
    shared = {k for k, v in excel.items() if not v[0]}
    assert {k: v[0] for k, v in excel.items() if k not in shared} == {
        k: t for k, t in texts.items() if k not in shared
    }
    assert set(ours) == set(excel)
    assert {k: v[1:] for k, v in ours.items()} == {k: v[1:] for k, v in excel.items()}


def test_with_the_option_off_only_the_cell_is_set(base):
    import xlrecalc

    wb = xlrecalc.load(base)
    wb.set_formula("S!F4", "=[@Amount]*3", fill_table_column=False)
    assert wb.formula("S!F4") == "=[@Amount]*3"
    assert wb.formula("S!F3") is None


def test_the_public_move_takes_the_formulas_cell():
    from xlrecalc.structure import Edit as Public
    from xlrecalc.structure import effective_edit, move

    made, _ = effective_edit(Public.convert_to_range("S", "Tb"), [TABLE])
    assert move("Tb[[#This Row],[Amount]]*2", made, host="S", cell="E4") == "S!$C4*2"
    assert move("Tb[[#This Row],[Amount]]*2", made, host="S") == "S!$B3:$D4*2"
    assert move("[@Amount]", made, host="S", cell="C3") == "S!$C3"
    with pytest.raises(ValueError, match="address"):
        move("1", made, host="S", cell="3C")


def _workbook_tables(path: Path) -> list[tuple[str, bytes]]:
    """Every table part of a workbook with its sheet's name."""
    from capture.structure_probe import _rels

    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    out = []
    for name, part in _sheet_parts(path).items():
        out += [(name, parts[t]) for t in _rels(parts, part).values() if "/tables/" in t]
    return out


@pytest.mark.parametrize("copy", ["typed", "set_text"])
def test_qualify_gives_the_stored_form_of_typed_formulas(copy, tmp_path):
    """Capture ``structured_refs``' typed copies (Windows: keys and ``Range.Formula2``)."""
    from capture import structured_refs_probe as refs

    from xlrecalc import file_formula
    from xlrecalc.structure import qualify

    base = tmp_path / "refs.xlsx"
    refs.build(base)
    tables = _workbook_tables(base)
    stored = {}
    for line in (CAPTURES / "windows/structured_refs.tsv").read_text("utf-8").splitlines():
        fields = line.split("\t")
        if fields[0] == copy and fields[1] == "formula":
            stored[f"{fields[2]}!{fields[3]}"] = fields[4].split("|")[1]
    for cell, typed in refs.TYPED:
        sheet, ref = cell.split("!")
        got = qualify(file_formula("=" + typed, dynamic=False), tables, sheet=sheet, cell=ref)
        assert _cell_text(got) == stored[cell], cell


@pytest.mark.parametrize("platform", PLATFORMS)
def test_qualify_gives_the_stored_form_in_a_table(platform, base):
    """Capture ``structure_table_names``: formulas entered in the table, both platforms."""
    from xlrecalc import file_formula
    from xlrecalc.structure import qualify

    rows = _rows(platform)
    tables = _workbook_tables(base)
    for edit in probe.EDITS:
        if edit.op != "set_formula" or edit.route == "windows":
            continue
        got = qualify(file_formula(edit.value, dynamic=False), tables, sheet="S", cell=edit.target)
        stored = next(
            r[3].split("|")[1] for r in rows[edit.id] if r[:3] == ("formula", "S", edit.target)
        )
        if stored:  # a shared formula's member holds no text
            assert got == stored, edit.id


def test_qualify_refuses_a_reference_naming_no_table_outside_every_table(base):
    from xlrecalc.structure import qualify

    with pytest.raises(ValueError, match="names no table"):
        qualify("[[#This Row],[Amount]]", _workbook_tables(base), sheet="S", cell="K20")
    with pytest.raises(ValueError, match="address"):
        qualify("1", [], sheet="S", cell="20K")


@pytest.mark.parametrize(("platform", "edit"), FILLS, ids=lambda x: getattr(x, "id", x))
def test_workbook_save_marks_the_filled_column_as_excel(platform, edit, base, tmp_path):
    """The saved table part's columns: the calculated column formula Excel recorded."""
    import xlrecalc

    wb = xlrecalc.load(base, platform=platform)
    wb.set_formula(f"S!{edit.target}", edit.value)
    out = tmp_path / "set.xlsx"
    wb.save(out)
    tables = {r for r in _items(out) if r[0] == "table"}
    assert tables == {r for r in _key(_rows(platform)[edit.id]) if r[0] == "table"}


# xlio's capture table_dxf, alike on Excel for Mac and Excel for Windows: a formula typed into an
# empty table column (B2:E7, E the column) whose blank cells carry formats of their own (each
# "cell format", "bold" added to the font). Expected: each cell's number format after the fill
# (+b where bold), and the column's data format (its dxf's number format).
TABLE_DXF = {
    "typed later": (
        ("E3 0.000", "E5 0.00"),
        "E5",
        ("0.000", "0.00", "0.00", "0.00", "0.00"),
        "0.00",
    ),
    "typed first": (
        ("E3 0.00", "E5 0.000"),
        "E3",
        ("0.00", "0.00", "0.000", "0.00", "0.00"),
        "0.00",
    ),
    "typed bold": (("E3 bold 0.00",), "E3", ("0.00+b", "0.00", "0.00", "0.00", "0.00"), "0.00"),
    "built-in": (("E3 0%",), "E3", ("0%", "0%", "0%", "0%", "0%"), "0%"),
    "every row": (tuple(f"E{r} 0.00" for r in range(3, 8)), "E3", ("0.00",) * 5, "0.00"),
}


@pytest.mark.parametrize("case", list(TABLE_DXF))
def test_a_fill_gives_its_cells_and_column_the_typed_cells_number_format(case, tmp_path):
    """xlio's capture ``table_dxf`` (both platforms): ``Workbook.set_formula``, then ``save``."""
    import openpyxl
    from openpyxl.styles import Font
    from openpyxl.worksheet.table import Table

    import xlrecalc

    formats, typed, expected, column_format = TABLE_DXF[case]
    path = tmp_path / "base.xlsx"
    book = openpyxl.Workbook()
    ws = book.active
    ws.title = "Data"
    for k, head in enumerate(("Item", "Qty", "Price", "Total")):
        ws.cell(2, 2 + k, head)
    for r in range(3, 8):
        ws.cell(r, 2, f"i{r}")
        ws.cell(r, 3, float(r))
        ws.cell(r, 4, r / 2)
    for spec in formats:
        ref, *rest = spec.split()
        ws[ref].number_format = rest[-1]
        if "bold" in rest:
            ws[ref].font = Font(bold=True)
    ws.add_table(Table(displayName="Tb", ref="B2:E7"))
    book.save(path)
    wb = xlrecalc.load(path)
    wb.set_formula(f"Data!{typed}", f"=C{typed[1:]}*D{typed[1:]}")
    out = tmp_path / "out.xlsx"
    wb.save(out)
    saved = openpyxl.load_workbook(out)["Data"]
    got = tuple(
        saved[f"E{r}"].number_format + ("+b" if saved[f"E{r}"].font.b else "") for r in range(3, 8)
    )
    assert got == expected
    with zipfile.ZipFile(out) as z:
        table = z.read("xl/tables/table1.xml").decode()
        styles = z.read("xl/styles.xml").decode()
    dxf = re.search(r'name="Total"[^>]*?dataDxfId="(\d+)"', table)
    assert dxf is not None
    dxfs = re.findall(r"<dxf>(.*?)</dxf>", styles, re.S)
    code = re.search(r'formatCode="([^"]*)"', dxfs[int(dxf[1])])
    assert code is not None
    assert code[1] == column_format
