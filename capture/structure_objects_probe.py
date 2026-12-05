"""Tables, drawings, charts and notes under structural edits: capture ``structure_objects``.

    uv run python -m capture.structure_objects_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_objects_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_objects_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_objects_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. The forms capture ``structure_edits`` leaves out, on sheet ``S``: a table ``Items``
at B3:D9 with a totals row (row 9) and an autoFilter, and a table ``Pair`` at G20:H21 with one
data row; formulas in row 1 reading both tables by structured references, and Items' Val column
(C4:C8, C4:C9) and the same rows beside the table (F4:F8) by plain ones, with a defined name
``Vals`` and a conditional format over C4:C8; charts anchored with
offsets (``twoCellAnchor`` with ``editAs`` omitted and ``oneCell``, a ``oneCellAnchor`` and an
``absoluteAnchor`` element) over K12:P20; notes at N30 and N40 whose boxes start at rows 28 and 3.
A sheet ``Other`` and a chart sheet ``Plot`` hold charts reading ``S``. Each edit is made by
``structure_edit.applescript`` on a fresh open of the base and the copy recorded by
``capture/structure_probe.py``'s ``record``, with what that leaves out (``details``): each table's
autoFilter, totals row and column names, each anchor's markers with their offsets, and the
values of S!B1:H25. Writes ``tests/captures/structure_objects.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import _ANCHOR, Edit, _attrs, _cell_text, _rels, _unescape, record

NAME = "structure_objects"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("tb_del_data_totals", "delete_up", "S", "4:8", "every data row of a table with totals"),
    Edit("tb_del_last_data", "delete_up", "S", "8:8", "a table's last data row, above its totals"),
    Edit("tb_del_whole", "delete_up", "S", "3:9", "every row of a table, header to totals"),
    Edit("tb_del_header_data", "delete_up", "S", "3:5", "a table's header and two data rows"),
    Edit("tb_del_totals", "delete_up", "S", "9:9", "a table's totals row deleted"),
    Edit("tb_ins_totals", "insert_down", "S", "9:9", "a row inserted at a table's totals row"),
    Edit("tb_ins_past", "insert_down", "S", "10:10", "a row inserted just past the totals row"),
    Edit("tb_col_ins_inside", "insert_right", "S", "C:C", "a column inserted inside a table"),
    Edit("tb_col_ins_first", "insert_right", "S", "B:B", "a column inserted at a table's first"),
    Edit("tb_col_ins_past", "insert_right", "S", "E:E", "a column inserted just past a table"),
    Edit(
        "tb_col_del_inside", "delete_left", "S", "C:C", "a table's column a formula reads deleted"
    ),
    Edit("tb_col_del_all", "delete_left", "S", "B:D", "every column of a table deleted"),
    Edit("tb2_del_only_row", "delete_up", "S", "21:21", "a table's only data row deleted"),
    Edit("anc_ins_from_row", "insert_down", "S", "12:12", "a row inserted at an anchor's from row"),
    Edit("anc_ins_to_row", "insert_down", "S", "16:16", "a row inserted at an anchor's to row"),
    Edit("anc_del_from_rows", "delete_up", "S", "12:13", "rows deleted through an anchor's from"),
    Edit("anc_del_to_row", "delete_up", "S", "16:16", "an anchor's to row deleted"),
    Edit("anc_del_from_col", "delete_left", "S", "K:K", "an anchor's from column deleted"),
    Edit("note_ins_between", "insert_down", "S", "31:31", "a row inserted below a note's cell"),
    Edit("note_ins_above", "insert_down", "S", "25:26", "rows inserted above both notes' cells"),
    Edit("note_del_above", "delete_up", "S", "24:27", "rows deleted above both notes' cells"),
    Edit("note_del_col", "delete_left", "S", "N:N", "the notes' column deleted"),
    Edit("ren_s", "rename", "S", "Data Sheet", "the sheet the charts read renamed"),
    Edit("del_sheet_s", "delete_sheet", "S", "-", "the sheet the charts read deleted"),
)

# Each note's cell and the box its VML anchor gives it (LeftColumn, LeftOffset, TopRow, TopOffset,
# RightColumn, RightOffset, BottomRow, BottomOffset; 0-based)
NOTES = (("N30", "14, 15, 27, 10, 16, 15, 31, 4"), ("N40", "14, 15, 2, 10, 16, 15, 6, 4"))
_OFFSET = 95250  # EMU, an anchor marker's offset into its cell


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import openpyxl
    from openpyxl.chart import BarChart, Reference
    from openpyxl.comments import Comment
    from openpyxl.drawing.spreadsheet_drawing import (
        AbsoluteAnchor,
        AnchorMarker,
        OneCellAnchor,
        TwoCellAnchor,
    )
    from openpyxl.drawing.xdr import XDRPoint2D, XDRPositiveSize2D
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import PatternFill
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.filters import AutoFilter
    from openpyxl.worksheet.table import Table, TableColumn

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    other = wb.create_sheet("Other")
    for k, name in enumerate(("Key", "Val", "Sum")):
        s.cell(3, 2 + k, name)
    for r in range(4, 9):
        s.cell(r, 2, float(r))
        s.cell(r, 3, float(r * 10))
        s.cell(r, 4, float(r * 100))
    s["B9"] = "Total"
    s["C9"] = "=SUBTOTAL(109,Items[Val])"
    s["D9"] = "=SUBTOTAL(109,Items[Sum])"
    tb1 = Table(displayName="Items", ref="B3:D9", totalsRowCount=1)
    tb1.tableColumns = [
        TableColumn(id=1, name="Key", totalsRowLabel="Total"),
        TableColumn(id=2, name="Val", totalsRowFunction="sum"),
        TableColumn(id=3, name="Sum", totalsRowFunction="sum"),
    ]
    tb1.autoFilter = AutoFilter(ref="B3:D8")
    s.add_table(tb1)
    s["G20"], s["H20"], s["G21"], s["H21"] = "A", "B", 1.0, 2.0
    s.add_table(Table(displayName="Pair", ref="G20:H21"))
    for col, formula in zip(
        "PQRSTUVW",
        (
            'SUM(Items[Val])+N("tv")',
            'SUM(Items[Sum])+N("ts")',
            'Items[[#Totals],[Val]]+N("tt")',
            'ROWS(Items)+N("tr")',
            'SUM(Pair[B])+N("t2")',
            'SUM(C4:C8)+N("rc")',
            'SUM(C4:C9)+N("rt")',
            'SUM(F4:F8)+N("rf")',
        ),
        strict=True,
    ):
        s[f"{col}1"] = "=" + formula

    wb.defined_names["Vals"] = DefinedName("Vals", attr_text="S!$C$4:$C$8")
    fill = PatternFill("solid", fgColor="FFFF00")
    s.conditional_formatting.add("C4:C8", FormulaRule(formula=["C4>0"], fill=fill))

    def chart(values: str, categories: str | None = None) -> BarChart:
        c = BarChart()
        c.add_data(Reference(s, range_string=values))
        if categories:
            c.set_categories(Reference(s, range_string=categories))
        return c

    for mode, (c1, c2) in (("twoCell", (10, 12)), ("oneCell", (13, 15))):
        c = chart("S!C4:C8")
        c.anchor = TwoCellAnchor(
            editAs=mode,
            _from=AnchorMarker(col=c1, colOff=_OFFSET, row=11, rowOff=_OFFSET),
            to=AnchorMarker(col=c2, colOff=_OFFSET, row=15, rowOff=_OFFSET),
        )
        s.add_chart(c)
    size = XDRPositiveSize2D(cx=1828800, cy=914400)
    c = chart("S!D4:D8")
    c.anchor = OneCellAnchor(
        _from=AnchorMarker(col=10, colOff=_OFFSET, row=19, rowOff=_OFFSET), ext=size
    )
    s.add_chart(c)
    c = chart("S!D4:D8")
    c.anchor = AbsoluteAnchor(pos=XDRPoint2D(x=9144000, y=4572000), ext=size)
    s.add_chart(c)
    for cell, _ in NOTES:
        s[cell] = cell
        s[cell].comment = Comment(cell, "probe")
    other.add_chart(chart("S!C4:C8", "S!B4:B8"), "B2")
    plot = wb.create_chartsheet("Plot")
    plot.add_chart(chart("S!D4:D8"))
    wb.save(path)
    _note_boxes(path)


def _note_boxes(path: Path) -> None:
    """Each note's VML box set to ``NOTES``' (openpyxl writes none; Excel then places it)."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    for name in [n for n in parts if n.endswith(".vml")]:
        vml = parts[name].decode()
        for cell, box in NOTES:
            col, row = ord(cell[0]) - 65, int(cell[1:]) - 1  # one letter
            shape = re.compile(
                rf"(<(\w+):SizeWithCells\s*/>)((?:(?!</\2:ClientData>).)*?"
                rf"<\2:Row>{row}</\2:Row>\s*<\2:Column>{col}</\2:Column>)",
                re.S,
            )
            vml, n = shape.subn(rf"\g<1><\g<2>:Anchor>{box}</\g<2>:Anchor>\g<3>", vml)
            assert n == 1, (cell, n)
        parts[name] = vml.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def details(path: Path) -> list[tuple[str, str, str, str]]:
    """What ``record`` leaves out: tables' parts, anchors' offsets, S!B1:H25's values."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    strings = [
        _unescape("".join(re.findall(r"<t\b[^>]*>(.*?)</t>", si, re.S)))
        for si in re.findall(
            r"<si>(.*?)</si>", parts.get("xl/sharedStrings.xml", b"").decode(), re.S
        )
    ]
    rows: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<sheet\b([^>]*)/>", book):
        sheet = _attrs(m.group(1))
        part = rels[sheet["id"]]
        xml = parts[part].decode()
        name = sheet["name"]
        sheet_rels = _rels(parts, part)
        for t in re.finditer(r'<(?:\w+:)?tablePart\b[^>]*\br:id="([^"]*)"', xml):
            table = parts[sheet_rels[t.group(1)]].decode()
            a = _attrs(re.search(r"<(?:\w+:)?table\b([^>]*)>", table).group(1))  # type: ignore[union-attr]
            af = re.search(r'<(?:\w+:)?autoFilter\b[^>]*\bref="([^"]*)"', table)
            columns = [
                _unescape(c)
                for c in re.findall(r'<(?:\w+:)?tableColumn\b[^>]*?\bname="([^"]*)"', table)
            ]
            value = (
                f"ref={a.get('ref', '')};autoFilter={af.group(1) if af else ''};"
                f"header={a.get('headerRowCount', '1')};totals={a.get('totalsRowCount', '0')};"
                f"columns={','.join(columns)}"
            )
            rows.append(("table_detail", name, a.get("displayName", ""), value))
        for d in re.finditer(r'<(?:\w+:)?drawing\b[^>]*\br:id="([^"]*)"', xml):
            drawing = parts[sheet_rels[d.group(1)]].decode()
            for k, anchor in enumerate(re.finditer(_ANCHOR, drawing, re.S), 1):
                marks = [
                    f"{x.group(1)}:{x.group(2)},{x.group(3)},{x.group(4)},{x.group(5)}"
                    for x in re.finditer(
                        r"<(?:\w+:)?(from|to)>\s*<(?:\w+:)?col>(\d+)</(?:\w+:)?col>\s*"
                        r"<(?:\w+:)?colOff>(-?\d+)</(?:\w+:)?colOff>\s*<(?:\w+:)?row>(\d+)"
                        r"</(?:\w+:)?row>\s*<(?:\w+:)?rowOff>(-?\d+)<",
                        anchor.group(3),
                    )
                ]
                mode = _attrs(anchor.group(2)).get("editAs", "")
                rows.append(("marker", name, f"{k}:{anchor.group(1)}:{mode}", " ".join(marks)))
        if name in ("S", "Data Sheet"):
            for c in re.finditer(r'<c r="([A-H])(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', xml, re.S):
                if int(c.group(2)) > 25:
                    continue
                kind = _attrs(c.group(3)).get("t", "n")
                if kind == "inlineStr":  # another writer's; Excel writes shared strings
                    inline = "".join(re.findall(r"<t\b[^>]*>(.*?)</t>", c.group(4) or "", re.S))
                    rows.append(("value", name, c.group(1) + c.group(2), f"s:{_unescape(inline)}"))
                    continue
                v = re.search(r"<v>(.*?)</v>", c.group(4) or "")
                if v is None:
                    continue
                text = strings[int(v.group(1))] if kind == "s" else _unescape(v.group(1))
                rows.append(("value", name, c.group(1) + c.group(2), f"{kind}:{text}"))
    return rows


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    base = CONTAINER / f"xlrecalc_{NAME}_base.xlsx"
    base.unlink(missing_ok=True)
    build(base)
    version = excel_version()
    body: list[str] = []
    try:
        for edit in EDITS:
            copy = CONTAINER / f"xlrecalc_{NAME}_{edit.id}.xlsx"
            copy.unlink(missing_ok=True)
            out = osascript(
                "structure_edit.applescript", str(base), str(copy), edit.op, edit.sheet, edit.target
            )
            fields = out.split(chr(31))
            body.append("\t".join([edit.id, "result", "-", "-", " ".join(fields)]))
            print(edit.id, " ".join(fields), flush=True)
            if fields[0] == "saved":
                found = record(copy) + details(copy)
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in found]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_objects_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: as tests/captures/structure_edits.tsv; kinds table_detail, marker (from/to:",
        "#   col,colOff,row,rowOff) and value (t:text) from details",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


RECORDERS = (record, details)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_objects_probe", __doc__)
    _cli.action(actions, "run", "Excel for Mac's capture")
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
        _run()
    elif args.action == "job":
        print(structure.job(args.job_id, args.out, name=NAME, edits=EDITS, builder=build))
    elif args.action == "read":
        print(
            structure.read(
                args.job_dir,
                args.result,
                name=NAME,
                edits=EDITS,
                recorders=RECORDERS,
                generator=f"capture/{NAME}_probe.py",
            )
        )
    else:
        build(args.out)
        print(args.out)


if __name__ == "__main__":
    main()
