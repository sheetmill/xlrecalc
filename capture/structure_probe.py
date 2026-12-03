"""How Excel moves references when rows, columns and sheets change: capture ``structure_edits``.

    uv run python -m capture.structure_probe run          # Excel for Mac: every edit
    uv run python -m capture.structure_probe run EDIT...  # only the edits named (a subset)
    uv run python -m capture.structure_probe base OUT     # write the base workbook only
    uv run python -m capture.structure_probe job JOB OUT  # Windows: write the job
    uv run python -m capture.structure_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. One base workbook (``build``): sheet ``S`` is the one edited, with numbers in
B5:H10 (the band the row and column edits cut through), a dynamic array at F5 spilling F5:F10, a
shared formula over G5:G10, formulas in column N reading their own sheet, a merge B12:C13, an
internal hyperlink at B15, notes at B7 and E5, conditional formats and validation over B5:B10
and C5:H10, three charts anchored over P6:X12 (``editAs`` twoCell, oneCell, absolute), a legacy
array formula L25:L27 over B25:B27, and a table ``Tb`` at J30:K36 (header row 30). ``T`` holds
formulas reading ``S`` in every form a reference takes, a chart whose series read ``S``, a
conditional format, a validation and a hyperlink naming ``S``; ``W`` holds the 3-D references
(sheets in order ``S``, ``T``, ``U``, ``W``, ``E``); ``E`` has numbers in A1048576 and XFD1.
Defined names: workbook scope, ``S``'s scope, a relative one, print area and titles, a 3-D one.
Every formula carries a tag, ``N("t07")``, so that it is found wherever an edit moves it.

For each edit (``EDITS``), Excel opens the base, makes that one edit
(``structure_edit.applescript``: ``Range.Insert``/``Range.Delete`` with a shift, ``Worksheet.Name``,
``Worksheet.Delete``) and saves a copy, or refuses it, which is recorded. The ``none`` edit saves
the base unedited, the reference for every other. From each copy every place a reference can live is
recorded as Excel wrote it: each formula (cell, text, ``t``, ``ref``, ``si``), defined names,
merges, hyperlinks, conditional-format and validation ranges and formulas (their ``x14`` forms too),
table ranges, chart series formulas, drawing anchors, note anchors and the sheets' order. Writes
``tests/captures/structure_edits.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import sys
import zipfile
from collections.abc import Callable
from pathlib import Path, PurePosixPath
from typing import NamedTuple

from capture import _cli

HERE = Path(__file__).resolve().parent
NAME = "structure_edits"
SHEETS = ("S", "T", "U", "W", "E")


class Edit(NamedTuple):
    id: str
    op: str  # an edit structure_edit.applescript knows
    sheet: str
    target: str
    question: str


EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    # rows through the band B5:H10
    Edit("ins_row_first", "insert_down", "S", "5:5", "a row inserted at a range's first row"),
    Edit("ins_row_inside", "insert_down", "S", "7:7", "a row inserted inside a range"),
    Edit("ins_row_past", "insert_down", "S", "11:11", "a row inserted just past a range's end"),
    Edit("ins_rows_two", "insert_down", "S", "7:8", "two rows inserted inside a range"),
    Edit("del_row_inside", "delete_up", "S", "7:7", "a row deleted inside a range"),
    Edit("del_rows_all", "delete_up", "S", "5:10", "every row of a range deleted"),
    Edit("del_row_first", "delete_up", "S", "5:5", "a range's first row deleted"),
    Edit("del_row_last", "delete_up", "S", "10:10", "a range's last row deleted"),
    Edit("del_rows_over_start", "delete_up", "S", "3:6", "rows deleted across a range's start"),
    Edit("del_rows_over_end", "delete_up", "S", "9:12", "rows deleted across a range's end"),
    # columns through the band
    Edit("ins_col_first", "insert_right", "S", "C:C", "a column inserted at a range's first"),
    Edit("ins_col_inside", "insert_right", "S", "E:E", "a column inserted inside a range"),
    Edit("ins_col_past", "insert_right", "S", "I:I", "a column inserted just past a range's end"),
    Edit("ins_cols_two", "insert_right", "S", "E:F", "two columns inserted inside a range"),
    Edit("del_col_inside", "delete_left", "S", "E:E", "a column deleted inside a range"),
    Edit("del_cols_all", "delete_left", "S", "C:H", "every column of a range deleted"),
    Edit("del_col_first", "delete_left", "S", "C:C", "a range's first column deleted"),
    Edit("del_col_last", "delete_left", "S", "H:H", "a range's last column deleted"),
    # cells, not whole rows
    Edit("ins_cell_down", "insert_down", "S", "B7", "one cell inserted, cells below shifted down"),
    Edit("del_cell_up", "delete_up", "S", "B7", "one cell deleted, cells below shifted up"),
    Edit("ins_cells_width", "insert_down", "S", "C7:H7", "cells across C:H inserted, shifted down"),
    # the table Tb, J30:K36, header row 30
    Edit("tb_ins_first", "insert_down", "S", "31:31", "a row inserted at a table's first data row"),
    Edit("tb_ins_inside", "insert_down", "S", "33:33", "a row inserted inside a table"),
    Edit("tb_ins_past", "insert_down", "S", "37:37", "a row inserted just past a table"),
    Edit("tb_del_inside", "delete_up", "S", "33:33", "a row deleted inside a table"),
    Edit("tb_del_header", "delete_up", "S", "30:30", "a table's header row deleted"),
    Edit("tb_del_data", "delete_up", "S", "31:36", "every data row of a table deleted"),
    # the legacy array formula L25:L27
    Edit("arr_ins_inside", "insert_down", "S", "26:26", "a row inserted through a legacy array"),
    Edit("arr_del_inside", "delete_up", "S", "26:26", "a row deleted through a legacy array"),
    Edit("arr_ins_first", "insert_down", "S", "25:25", "a row inserted at a legacy array's top"),
    Edit("arr_ins_cell", "insert_down", "S", "L26", "a cell inserted inside a legacy array"),
    Edit("arr_del_all", "delete_up", "S", "25:27", "every row of a legacy array deleted"),
    # the grid's edge
    Edit("edge_ins_row", "insert_down", "E", "5:5", "a row inserted with A1048576 not blank"),
    Edit("edge_ins_col", "insert_right", "E", "C:C", "a column inserted with XFD1 not blank"),
    # sheets
    Edit("ren_space", "rename", "S", "New Name", "renamed to a name with a space"),
    Edit("ren_apostrophe", "rename", "S", "O'Brien", "renamed to a name with an apostrophe"),
    Edit("ren_digits", "rename", "S", "2024", "renamed to a name of digits"),
    Edit("ren_cell", "rename", "S", "A1", "renamed to a name that reads as a cell"),
    Edit("ren_r1c1", "rename", "S", "R1C1", "renamed to a name that reads as R1C1"),
    Edit("ren_plain", "rename", "S", "Data_1", "renamed to a plain name"),
    Edit("del_sheet_first", "delete_sheet", "S", "-", "a 3-D reference's first sheet deleted"),
    Edit("del_sheet_middle", "delete_sheet", "T", "-", "a sheet inside 3-D references deleted"),
    Edit("del_sheet_last", "delete_sheet", "U", "-", "a 3-D reference's last sheet deleted"),
)

# Formulas on T reading S (T does not move under S's edits): tag, formula (file form, no "=").
ON_T: tuple[tuple[str, str], ...] = (
    ("t01", "S!B7"),
    ("t02", "S!$B$7"),
    ("t03", "S!$B7"),
    ("t04", "S!B$7"),
    ("t05", "SUM(S!B5:B10)"),
    ("t06", "SUM(S!$B$5:$B$10)"),
    ("t07", "SUM(S!B1:B4)"),
    ("t08", "SUM(S!B12:B20)"),
    ("t09", "SUM(S!B3:B12)"),
    ("t10", "S!B5"),
    ("t11", "S!B10"),
    ("t12", "S!B11"),
    ("t13", "S!B4"),
    ("t14", "SUM(S!5:10)"),
    ("t15", "SUM(S!7:7)"),
    ("t16", "SUM(S!$5:$5)"),
    ("t17", "SUM(S!B:B)"),
    ("t18", "SUM(S!C:H)"),
    ("t19", "SUM(S!$E:$E)"),
    ("t20", "SUM(S!C5:H5)"),
    ("t21", "S!E5"),
    ("t22", "S!C5"),
    ("t23", "S!H5"),
    ("t24", "S!I5"),
    ("t25", "SUM(S!C5:H10)"),
    ("t26", "SUM(S!B5:H10)"),
    ("t27", "S!B1048576"),
    ("t28", "SUM(S!B1048570:B1048576)"),
    ("t29", "S!XFD5"),
    ("t30", "SUM(S!XFA5:XFD5)"),
    ("t31", "SUM(S!B1048576:B1048576)"),
    ("t32", "SUM(_xlfn.ANCHORARRAY(S!F5))"),
    ("t33", 'INDIRECT("S!B7")'),
    ("t34", "OFFSET(S!B7,1,0)"),
    ("t35", "SUM(OFFSET(S!B5,2,0,3,1))"),
    ("t36", "SUM(nWB)"),
    ("t37", "S!nS"),
    ("t38", "nRel"),
    ("t39", "SUM(Tb[Val])"),
    ("t40", "SUM(Tb[[#All],[Val]])"),
    ("t41", "COUNTA(Tb[#Headers])"),
    ("t42", "SUM(S!K30:K36)"),
    ("t43", "SUM(S!L25:L27)"),
    ("t44", "SUM(S!G5:G10)"),
    ("t45", "E!A1048576"),
    ("t46", "E!XFD1"),
    ("t47", "T!B7"),
    ("t48", "SUM(nOff)"),
    ("t49", "S!B7:B7"),
    ("t50", "SUM(S!B7:C8)"),
)
# Formulas on S reading S (they move too): cell, tag, formula.
ON_S: tuple[tuple[str, str, str], ...] = (
    ("N2", "s01", "B7"),
    ("N7", "s02", "B7"),
    ("N20", "s03", "SUM(B5:B10)"),
    ("N21", "s04", "$B$7"),
    ("N8", "s05", "N7"),
    ("N3", "s06", "T!B7"),
    ("N22", "s07", "SUM(B:B)"),
    ("N23", "s08", "SUM(5:10)"),
    ("N9", "s09", "E7"),
)
# 3-D references, on W (sheets S, T, U, W, E in order): tag, formula.
ON_W: tuple[tuple[str, str], ...] = (
    ("w01", "SUM(S:U!B7)"),
    ("w02", "SUM(T:W!B7)"),
    ("w03", "SUM(S:U!B5:B10)"),
    ("w04", "SUM(S:W!B7)"),
    ("w05", "SUM(n3D)"),
)
NAMES: tuple[tuple[str, str | None, str], ...] = (  # name, scope sheet, text
    ("nWB", None, "S!$B$5:$B$10"),
    ("nS", "S", "S!$B$7"),
    ("nRel", None, "S!B7"),
    ("nOff", None, "OFFSET(S!$B$5,0,0,6,1)"),
    ("nT", None, "T!$B$7"),
    ("n3D", None, "S:U!$B$7"),
)


def _tagged(tag: str, formula: str) -> str:
    return f'{formula}+N("{tag}")'


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import openpyxl
    from openpyxl.chart import BarChart, Reference
    from openpyxl.comments import Comment
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import PatternFill
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.formula import ArrayFormula
    from openpyxl.worksheet.hyperlink import Hyperlink
    from openpyxl.worksheet.table import Table

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t, _, w, e = (wb.create_sheet(n) for n in SHEETS[1:])
    for r in range(5, 11):
        for c in range(2, 9):
            s.cell(r, c, float(r * 10 + c))
    for r in (1, 2, 3, 4, 11, 12, 20):
        s.cell(r, 2, float(r))
    for r in (25, 26, 27):
        s.cell(r, 2, float(r))
    s["L25"] = ArrayFormula("L25:L27", "=" + _tagged("arr", "B25:B27*2"))
    s["J30"], s["K30"] = "Key", "Val"
    for r in range(31, 37):
        s.cell(r, 10, f"k{r}")
        s.cell(r, 11, float(r))
    s.add_table(Table(displayName="Tb", ref="J30:K36"))
    for r in range(5, 11):  # the shared formula's cells; made shared below
        s.cell(r, 7, f"=B{r}*2")
    s["F5"] = "=0"  # the dynamic array's placeholder; replaced below
    for cell, tag, formula in ON_S:
        s[cell] = "=" + _tagged(tag, formula)
    s.merge_cells("B12:C13")
    s["B15"] = "link"
    s["B15"].hyperlink = Hyperlink(ref="B15", location="S!B5")
    s["B7"].comment = Comment("n7", "probe")
    s["E5"].comment = Comment("n5", "probe")
    fill = PatternFill("solid", fgColor="FFFF00")
    s.conditional_formatting.add("B5:B10", FormulaRule(formula=["B5>$C$5"], fill=fill))
    s.conditional_formatting.add("C5:H10", FormulaRule(formula=["C5>$B$7"], fill=fill))
    dv = DataValidation(type="list", formula1="$C$5:$C$10")
    dv.add("B5:B10")
    s.add_data_validation(dv)
    modes = ("twoCell", "oneCell", "absolute")
    for (c1, c2), mode in zip(((15, 18), (18, 21), (21, 24)), modes, strict=True):
        chart = BarChart()
        chart.add_data(Reference(s, min_col=2, min_row=5, max_row=10))
        chart.anchor = TwoCellAnchor(
            editAs=mode, _from=AnchorMarker(col=c1, row=5), to=AnchorMarker(col=c2, row=11)
        )
        s.add_chart(chart)
    s.print_area = "B5:H10"
    s.print_title_rows = "5:5"

    for k, (tag, formula) in enumerate(ON_T, 2):
        t.cell(k, 4, "=" + _tagged(tag, formula))
    t["D60"] = "x"
    t.conditional_formatting.add("D60", FormulaRule(formula=["S!$B$7>0"], fill=fill))
    dv = DataValidation(type="list", formula1="S!$B$5:$B$10")
    dv.add("D61")
    t.add_data_validation(dv)
    t["D62"] = "link"
    t["D62"].hyperlink = Hyperlink(ref="D62", location="S!B7")
    chart = BarChart()
    chart.add_data(Reference(s, min_col=2, min_row=5, max_row=10))
    chart.set_categories(Reference(s, min_col=3, min_row=5, max_row=10))
    t.add_chart(chart, "F2")
    for name in ("T", "U", "W"):
        wb[name]["B7"] = 7.0
    for k, (tag, formula) in enumerate(ON_W, 2):
        w.cell(k, 4, "=" + _tagged(tag, formula))
    e["A1048576"] = 1.0
    e["XFD1"] = 1.0
    for name, scope, text in NAMES:
        if scope is None:
            wb.defined_names[name] = DefinedName(name, attr_text=text)
        else:
            wb[scope].defined_names[name] = DefinedName(name, attr_text=text)
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)
    _shared_and_dynamic(path)


METADATA = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
    '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" '
    'pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" '
    'clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'
    '<futureMetadata name="XLDAPR" count="1"><bk><extLst>'
    '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
    '<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>'
    '</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
    "</metadata>"
)


def _shared_and_dynamic(path: Path) -> None:
    """G5:G10 as one shared formula, F5 as a dynamic array, as Excel writes them."""
    with zipfile.ZipFile(path) as z:
        parts = {name: z.read(name) for name in z.namelist()}
    name = "xl/worksheets/sheet1.xml"
    sheet = parts[name].decode()
    for r in range(5, 11):
        f = (
            f'<f t="shared" ref="G5:G10" si="0">{_tagged("sh", "B5*2").replace(chr(34), "&quot;")}'
            "</f>"
            if r == 5
            else '<f t="shared" si="0"/>'
        )
        sheet, n = re.subn(rf'<c r="G{r}"([^>]*)><f>[^<]*</f>(<v>[^<]*</v>|<v\s*/>)?</c>',
                           rf'<c r="G{r}"\1>{f}</c>', sheet, count=1)  # fmt: skip
        assert n == 1, f"G{r}"
    dynamic = _tagged("dyn", "_xlfn.SEQUENCE(6)").replace('"', "&quot;")
    sheet, n = re.subn(
        r'<c r="F5"([^>]*)><f>[^<]*</f>(<v>[^<]*</v>|<v\s*/>)?</c>',
        rf'<c r="F5" cm="1"><f t="array" ref="F5">{dynamic}</f></c>',
        sheet,
        count=1,
    )
    assert n == 1, "F5"
    parts[name] = sheet.encode()
    parts["xl/metadata.xml"] = METADATA.encode()
    rel = (
        '<Relationship Id="rIdMeta" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        'relationships/sheetMetadata" Target="metadata.xml"/></Relationships>'
    )
    rels = parts["xl/_rels/workbook.xml.rels"].decode().replace("</Relationships>", rel)
    parts["xl/_rels/workbook.xml.rels"] = rels.encode()
    override = (
        '<Override PartName="/xl/metadata.xml" ContentType="application/'
        'vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>'
    )
    types = parts["[Content_Types].xml"].decode().replace("</Types>", override)
    parts["[Content_Types].xml"] = types.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for part, data in parts.items():
            z.writestr(part, data)


# Reading a saved copy: every place a reference lives, as Excel wrote it.

_ATTR = re.compile(r'([\w:]+)="([^"]*)"')
_ANCHOR = r"<(?:\w+:)?(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b([^>]*)>(.*?)</(?:\w+:)?\1>"
_SERIES = r"<(?:\w+:)?f>(.*?)</(?:\w+:)?f>"


def _attrs(text: str) -> dict[str, str]:
    return {k.split(":")[-1]: _unescape(v) for k, v in _ATTR.findall(text)}


def _unescape(text: str) -> str:
    return (
        text.replace("&quot;", '"')
        .replace("&apos;", "'")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&amp;", "&")
    )


def _rels(parts: dict[str, bytes], part: str) -> dict[str, str]:
    """A part's relationships: id -> target part path."""
    p = PurePosixPath(part)
    rels = parts.get(str(p.parent / "_rels" / (p.name + ".rels")))
    if rels is None:
        return {}
    out = {}
    for m in re.finditer(r"<Relationship\b([^>]*)/?>", rels.decode()):
        a = _attrs(m.group(1))
        target = a["Target"]
        if a.get("TargetMode") == "External":
            continue
        path = PurePosixPath(target[1:]) if target.startswith("/") else p.parent / target
        parts_ = []
        for piece in path.parts:
            if piece == "..":
                parts_.pop()
            else:
                parts_.append(piece)
        out[a["Id"]] = "/".join(parts_)
    return out


def record(path: Path) -> list[tuple[str, str, str, str]]:
    """Every reference-bearing item of a saved workbook: (kind, where, key, value)."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    rows: list[tuple[str, str, str, str]] = []
    sheets = [_attrs(m.group(1)) for m in re.finditer(r"<sheet\b([^>]*)/>", book)]
    rows.append(("sheets", "-", "order", ",".join(s["name"] for s in sheets)))
    for m in re.finditer(r"<definedName\b([^>]*)>(.*?)</definedName>", book, re.S):
        a = _attrs(m.group(1))
        scope = a.get("localSheetId")
        where = "book" if scope is None else sheets[int(scope)]["name"]
        rows.append(("name", where, a["name"], _unescape(m.group(2))))
    for sheet in sheets:
        part = rels[sheet["id"]]
        xml = parts[part].decode()
        name = sheet["name"]
        for m in re.finditer(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', xml, re.S):
            body = m.group(3) or ""
            f = re.search(r"<f\b([^>]*?)(?:/>|>(.*?)</f>)", body, re.S)
            if f is None:
                continue
            a = _attrs(f.group(1))
            text = _unescape(f.group(2) or "")
            key = ",".join(f"{k}={a[k]}" for k in ("t", "ref", "si") if k in a)
            rows.append(("formula", name, m.group(1), f"{key}|{text}"))
        for m in re.finditer(r'<mergeCell ref="([^"]*)"', xml):
            rows.append(("merge", name, "-", m.group(1)))
        for m in re.finditer(r"<hyperlink\b([^>]*)/>", xml):
            a = _attrs(m.group(1))
            rows.append(("hyperlink", name, a.get("ref", ""), a.get("location", "")))
        for m in re.finditer(r"<conditionalFormatting\b([^>]*)>(.*?)</conditionalFormatting>",
                             xml, re.S):  # fmt: skip
            fs = [_unescape(x) for x in re.findall(r"<formula>(.*?)</formula>", m.group(2), re.S)]
            rows.append(("cf", name, _attrs(m.group(1)).get("sqref", ""), "|".join(fs)))
        for m in re.finditer(r"<x14:conditionalFormatting\b[^>]*>(.*?)</x14:conditionalFormatting>",
                             xml, re.S):  # fmt: skip
            fs = [_unescape(x) for x in re.findall(r"<xm:f>(.*?)</xm:f>", m.group(1), re.S)]
            sq = re.search(r"<xm:sqref>(.*?)</xm:sqref>", m.group(1))
            rows.append(("cf_x14", name, sq.group(1) if sq else "", "|".join(fs)))
        for m in re.finditer(r"<dataValidation\b([^>]*)>(.*?)</dataValidation>", xml, re.S):
            fs = [_unescape(x) for x in re.findall(r"<formula\d>(.*?)</formula\d>", m.group(2))]
            rows.append(("dv", name, _attrs(m.group(1)).get("sqref", ""), "|".join(fs)))
        for m in re.finditer(r"<x14:dataValidation\b[^>]*>(.*?)</x14:dataValidation>", xml, re.S):
            fs = [_unescape(x) for x in re.findall(r"<xm:f>(.*?)</xm:f>", m.group(1), re.S)]
            sq = re.search(r"<xm:sqref>(.*?)</xm:sqref>", m.group(1))
            rows.append(("dv_x14", name, sq.group(1) if sq else "", "|".join(fs)))
        sheet_rels = _rels(parts, part)
        for m in re.finditer(r'<(?:\w+:)?tablePart\b[^>]*\br:id="([^"]*)"', xml):
            table = parts[sheet_rels[m.group(1)]].decode()
            a = _attrs(re.search(r"<(?:\w+:)?table\b([^>]*)>", table).group(1))  # type: ignore[union-attr]
            rows.append(("table", name, a.get("displayName", ""), a.get("ref", "")))
        for m in re.finditer(r'<(?:\w+:)?drawing\b[^>]*\br:id="([^"]*)"', xml):
            drawing_part = sheet_rels[m.group(1)]
            drawing = parts[drawing_part].decode()
            drels = _rels(parts, drawing_part)
            anchors = re.finditer(_ANCHOR, drawing, re.S)
            for k, anchor in enumerate(anchors, 1):
                marks = [
                    f"{x.group(1)}:{x.group(2)},{x.group(3)}"
                    for x in re.finditer(
                        r"<(?:\w+:)?(from|to)><(?:\w+:)?col>(\d+)</(?:\w+:)?col>.*?<(?:\w+:)?row>(\d+)<",
                        anchor.group(3),
                        re.S,
                    )
                ]
                mode = _attrs(anchor.group(2)).get("editAs", "")
                rows.append(("anchor", name, f"{k}:{anchor.group(1)}:{mode}", " ".join(marks)))
                chart = re.search(r'<(?:\w+:)?chart\b[^>]*r:id="([^"]*)"', anchor.group(3))
                if chart:
                    xml_chart = parts[drels[chart.group(1)]].decode()
                    fs = [_unescape(x) for x in re.findall(_SERIES, xml_chart)]
                    rows.append(("series", name, str(k), "|".join(fs)))
        for m in re.finditer(r'<(?:\w+:)?legacyDrawing\b[^>]*\br:id="([^"]*)"', xml):
            vml = parts[sheet_rels[m.group(1)]].decode()
            for shape in re.finditer(r"<(?:\w+:)?ClientData\b.*?</(?:\w+:)?ClientData>", vml, re.S):
                row = re.search(r"<(?:\w+:)?Row>(\d+)<", shape.group(0))
                col = re.search(r"<(?:\w+:)?Column>(\d+)<", shape.group(0))
                box = re.search(r"<(?:\w+:)?Anchor>\s*(.*?)\s*<", shape.group(0), re.S)
                rows.append(
                    (
                        "note_vml",
                        name,
                        f"{row.group(1) if row else ''},{col.group(1) if col else ''}",
                        box.group(1) if box else "",
                    )
                )
        for target in sheet_rels.values():
            if PurePosixPath(target).name.startswith("comment"):
                for ref in re.findall(r'<(?:\w+:)?comment ref="([^"]*)"', parts[target].decode()):
                    rows.append(("note", name, "-", ref))
    return rows


def _run(only: list[str]) -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    edits = [e for e in EDITS if not only or e.id in only]
    unknown = set(only) - {e.id for e in EDITS}
    if unknown:
        sys.exit(f"unknown edits: {sorted(unknown)}")
    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    base = CONTAINER / f"xlrecalc_{NAME}_base.xlsx"
    base.unlink(missing_ok=True)
    build(base)
    version = excel_version()
    body: list[str] = []
    try:
        for edit in edits:
            copy = CONTAINER / f"xlrecalc_{NAME}_{edit.id}.xlsx"
            copy.unlink(missing_ok=True)
            out = osascript(
                "structure_edit.applescript", str(base), str(copy), edit.op, edit.sheet, edit.target
            )
            fields = out.split(chr(31))
            body.append("\t".join([edit.id, "result", "-", "-", " ".join(fields)]))
            print(edit.id, " ".join(fields), flush=True)
            if fields[0] == "saved":
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in record(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_probe.py (base: build; edits: EDITS; each edit made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in edits),
        "# columns: edit, kind, where (sheet), key, value; kind result: saved, or refused with",
        "#   Excel's error number and message; kind formula: key the cell, value t=,ref=,si=|text",
    ]
    out_path = CAPTURES / f"{NAME}.tsv"
    if only:
        out_path = CAPTURES.parent.parent / "capture" / "build" / f"{NAME}_subset.tsv"
        out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {out_path}")


def _cell_text(text: str) -> str:
    return text.replace("\\", "\\\\").replace("\t", "\\t").replace("\n", "\\n")


_SHIFTS = {"insert_down": "down", "insert_right": "right", "delete_up": "up", "delete_left": "left"}


def _step(edit: Edit) -> dict[str, object] | None:
    """The job step making ``edit`` (the job format's structural operations)."""
    if edit.op == "none":
        return None
    if edit.op == "rename":
        return {"op": "rename_sheet", "sheet": edit.sheet, "name": edit.target}
    if edit.op == "delete_sheet":
        return {"op": "delete_sheet", "sheet": edit.sheet}
    op = "insert" if edit.op.startswith("insert") else "delete"
    return {"op": op, "range": f"{edit.sheet}!{edit.target}", "shift": _SHIFTS[edit.op]}


def job(
    job_id: str,
    out: Path,
    *,
    name: str = NAME,
    edits: tuple[Edit, ...] | None = None,
    builder: Callable[[Path], None] | None = None,
) -> Path:
    """Windows: each edit on its own copy of the base, then saved as a copy.

    ``name``, ``edits`` and ``builder`` are another probe's (``structure_objects``,
    ``structure_more``), this one's by default.
    """
    edits = EDITS if edits is None else edits
    builder = build if builder is None else builder
    import json
    import shutil
    import tempfile

    from capture.job import REQUIRES

    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / "base.xlsx"
        builder(base)
        for edit in edits:
            file = f"{name}_{edit.id}.xlsx"
            shutil.copyfile(base, folder / "files" / file)
            step = _step(edit)
            steps: list[dict[str, object]] = [{"op": "open"}]
            if step is not None:
                steps.append(step)
            steps += [
                {"op": "save_as", "name": f"{edit.id}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            books.append({"file": file, "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlrecalc",
        "purpose": f"probe {name}: each structural edit made on a copy of one base, then saved",
        "requires": REQUIRES,
        "limits": {"job_seconds": 3600, "step_seconds": 600},
        "audit": False,
        "workbooks": books,
    }
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def _saved(steps: list[dict[str, object]]) -> bool:
    """Whether a book's steps saved its copy: every step ok but a failed ``close`` after them."""
    return all(st["status"] == "ok" for st in steps[:-1]) and steps[-1].get("op") == "close"


def read(
    job_dir: Path,
    result: Path,
    *,
    name: str = NAME,
    edits: tuple[Edit, ...] | None = None,
    recorders: tuple[Callable[[Path], list[tuple[str, str, str, str]]], ...] | None = None,
    generator: str = "capture/structure_probe.py",
) -> Path:
    """Windows: ``tests/captures/windows/<name>.tsv`` and the job beside it.

    ``recorders`` read each saved copy (``record`` by default; another probe adds its own). A
    copy saved before Excel failed to close it is read, and the failure named in the header.
    """
    edits = EDITS if edits is None else edits
    recorders = (record,) if recorders is None else recorders
    import hashlib
    import json
    import shutil

    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    body: list[str] = []
    closing: list[str] = []
    for edit, wb in zip(edits, outcome["workbooks"], strict=True):
        steps = wb["steps"]
        made = steps[1] if _step(edit) is not None else {"status": "ok"}
        if made["status"] == "refused":
            error = made.get("error", {})
            result_text = f"refused {error.get('number')} {error.get('description')}"
        elif made["status"] != "ok" or not _saved(steps):
            sys.exit(f"{edit.id}: {made['status']} / {wb['status']}")
        else:
            result_text = "saved"
            if wb["status"] != "ok":  # the copy was saved, then Excel failed to close it
                error = steps[-1].get("error", {})
                closing.append(
                    f"# close: {edit.id}: saved, then Excel failed to close the copy "
                    f"({error.get('hresult')})"
                )
        body.append("\t".join([edit.id, "result", "-", "-", result_text]))
        if result_text == "saved":
            saved = result / "artifacts" / f"{edit.id}.saved.xlsx"
            found = [r for recorder in recorders for r in recorder(saved)]
            body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in found]
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {name}",
        f"# generator: {generator} (job: each edit on a copy of the base, saved)",
        f"# method: the job beside this file ({name}.job.json)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in edits),
        *closing,
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        f"# columns: as tests/captures/{name}.tsv",
    ]
    path = CAPTURES / "windows" / f"{name}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{name}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_probe", __doc__)
    running = _cli.action(actions, "run", "Excel for Mac's capture (every edit, or those named)")
    running.add_argument("edits", nargs="*", metavar="EDIT")
    based = _cli.action(actions, "base", "write the base workbook only")
    based.add_argument("out", type=Path, metavar="OUT")
    jobs = _cli.action(actions, "job", "Windows: write the job")
    jobs.add_argument("job_id", metavar="JOB")
    jobs.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "Windows: the capture from the job's result")
    reading.add_argument("job_dir", type=Path, metavar="JOB_DIR")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "run":
        _run(args.edits)
    elif args.action == "base":
        build(args.out)
        print(args.out)
    elif args.action == "job":
        print(job(args.job_id, args.out))
    else:
        print(read(args.job_dir, args.result))


if __name__ == "__main__":
    main()
