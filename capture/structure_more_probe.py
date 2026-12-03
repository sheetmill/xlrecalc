"""Shifted cells, table columns, pivot sources, threaded comments: capture ``structure_more``.

    uv run python -m capture.structure_more_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_more_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_more_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_more_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. The forms captures ``structure_edits`` and ``structure_objects`` leave out, on
sheet ``S``: numbers in B5:H10 with a shared formula over G5:G10 (``B5*2``) and formulas in columns
U and W reading the band and rows 10:11; merges B12:C13 and E11:F12 (across a span's edge),
D15:E16 and J10:K11 (inside one); a hyperlink at D20; a table ``Items`` at J3:L9 (header 3, totals
9); a range R3:S8 that a pivot cache reads (its pivot table on sheet ``P``); a threaded comment at
Q12 with the note Excel keeps beside it. Edits shift cells right and left (a cell, two rows),
down and up through a merge, insert two columns into the table, delete its data and totals rows
together, cut the pivot's source, delete the threaded comment's row, rename and delete ``S``.
Each edit is made by
``structure_edit.applescript`` on a fresh open of the base and the copy recorded by
``capture/structure_probe.py``'s ``record``, ``capture/structure_objects_probe.py``'s ``details``
and ``extras`` here (the pivot cache's source, the pivot table's place, the threaded comments).
Writes ``tests/captures/structure_more.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_objects_probe import details
from capture.structure_probe import Edit, _attrs, _cell_text, _rels, _unescape, record

NAME = "structure_more"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("sh_right_cell", "insert_right", "S", "C10", "one cell inserted, cells right shifted"),
    Edit("sh_left_cell", "delete_left", "S", "C10", "one cell deleted, cells right shifted left"),
    Edit("sh_right_rows", "insert_right", "S", "C10:C11", "cells across rows 10:11 shifted right"),
    Edit("sh_left_rows", "delete_left", "S", "C10:C11", "cells across rows 10:11 shifted left"),
    Edit("sh_down_inside", "insert_down", "S", "D14:E14", "cells shifted down through a merge"),
    Edit("sh_up_inside", "delete_up", "S", "D14:E14", "cells shifted up onto a merge"),
    Edit("tb_cols_two", "insert_right", "S", "K:L", "two columns inserted inside a table"),
    Edit("tb_del_data_totals", "delete_up", "S", "4:9", "a table's data and totals rows deleted"),
    Edit("pv_ins_inside", "insert_down", "S", "5:5", "a row inserted inside a pivot's source"),
    Edit("pv_ins_past", "insert_down", "S", "9:9", "a row inserted just past a pivot's source"),
    Edit("pv_del_inside", "delete_up", "S", "6:6", "a row deleted inside a pivot's source"),
    Edit("pv_ins_col", "insert_right", "S", "S:S", "a column inserted inside a pivot's source"),
    Edit("pv_del_col", "delete_left", "S", "S:S", "a pivot source's last column deleted"),
    Edit("tc_del_row", "delete_up", "S", "12:12", "a threaded comment's row deleted"),
    Edit("ren_s", "rename", "S", "Data Sheet", "the sheet the pivot reads renamed"),
    Edit("del_sheet_s", "delete_sheet", "S", "-", "the sheet the pivot reads deleted"),
)

PERSON = "{6B0A1B9E-1C2D-4E5F-8A9B-0C1D2E3F4A5B}"
COMMENT = "{1F2E3D4C-5B6A-4978-8695-A4B3C2D1E0F9}"
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_THREADED = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import openpyxl
    from openpyxl.comments import Comment
    from openpyxl.worksheet.hyperlink import Hyperlink
    from openpyxl.worksheet.table import Table, TableColumn

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    wb.create_sheet("P")
    for r in range(5, 11):
        for c in range(2, 9):
            s.cell(r, c, float(r * 10 + c))
        s.cell(r, 7, f"=B{r}*2")
    for k, formula in enumerate(
        ('C7+N("u1")', 'SUM(C6:E8)+N("u2")', 'H7+N("u3")', 'D16+N("u4")', 'SUM(D14:E18)+N("u5")'),
        5,
    ):
        s.cell(k, 21, "=" + formula)
    s["B12"], s["D15"], s["J10"], s["E11"] = "m1", "m2", "m3", "m4"
    for merge in ("B12:C13", "D15:E16", "J10:K11", "E11:F12"):
        s.merge_cells(merge)
    for cell, formula in (
        ("U10", 'C10+N("u6")'),
        ("U11", 'SUM(C10:E11)+N("u7")'),
        ("W5", 'H10+N("u8")'),
        ("W6", 'J10+N("u9")'),
    ):
        s[cell] = "=" + formula
    s["D20"] = "link"
    s["D20"].hyperlink = Hyperlink(ref="D20", location="S!B5")
    for k, name in enumerate(("Key", "Val", "Sum")):
        s.cell(3, 10 + k, name)
    for r in range(4, 9):
        s.cell(r, 10, float(r))
        s.cell(r, 11, float(r * 10))
        s.cell(r, 12, float(r * 100))
    s["J9"], s["K9"], s["L9"] = "Total", "=SUBTOTAL(109,Items[Val])", "=SUBTOTAL(109,Items[Sum])"
    items = Table(displayName="Items", ref="J3:L9", totalsRowCount=1)
    items.tableColumns = [
        TableColumn(id=1, name="Key", totalsRowLabel="Total"),
        TableColumn(id=2, name="Val", totalsRowFunction="sum"),
        TableColumn(id=3, name="Sum", totalsRowFunction="sum"),
    ]
    s.add_table(items)
    s["R3"], s["S3"] = "Name", "Amt"
    for r in range(4, 9):
        s.cell(r, 18, f"n{r}")
        s.cell(r, 19, float(r))
    s["Q12"] = "tc"
    s["Q12"].comment = Comment("[Threaded comment] tc", f"tc={COMMENT}")
    wb.save(path)
    _patch(path)


def _add(parts: dict[str, bytes], name: str, xml: str, content_type: str) -> None:
    parts[name] = xml.encode()
    types = parts["[Content_Types].xml"].decode()
    override = f'<Override PartName="/{name}" ContentType="{content_type}"/>'
    parts["[Content_Types].xml"] = types.replace("</Types>", override + "</Types>").encode()


def _relate(parts: dict[str, bytes], source: str, rid: str, kind: str, target: str) -> None:
    folder, _, file = source.rpartition("/")
    rels_name = f"{folder}/_rels/{file}.rels"
    rel = f'<Relationship Id="{rid}" Type="{kind}" Target="{target}"/>'
    rels = (
        parts[rels_name].decode()
        if rels_name in parts
        else '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        "</Relationships>"
    )
    parts[rels_name] = rels.replace("</Relationships>", rel + "</Relationships>").encode()


def _patch(path: Path) -> None:
    """The shared formula, the pivot cache and table, and the threaded comment, as Excel writes
    them (openpyxl writes none of them)."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    name = "xl/worksheets/sheet1.xml"
    sheet = parts[name].decode()
    for r in range(5, 11):
        f = '<f t="shared" ref="G5:G10" si="0">B5*2</f>' if r == 5 else '<f t="shared" si="0"/>'
        sheet, n = re.subn(rf'<c r="G{r}"([^>]*)><f>[^<]*</f>(<v>[^<]*</v>|<v\s*/>)?</c>',
                           rf'<c r="G{r}"\1>{f}</c>', sheet, count=1)  # fmt: skip
        assert n == 1, f"G{r}"
    parts[name] = sheet.encode()
    add_pivot(parts, "R3:S8", "S", "xl/worksheets/sheet2.xml")
    office = "http://schemas.microsoft.com/office"
    threaded = (
        f'<ThreadedComments xmlns="{_THREADED}" xmlns:x="{_MAIN}">'
        f'<threadedComment ref="Q12" dT="2026-12-03T00:00:00.00" personId="{PERSON}" '
        f'id="{COMMENT}"><text>tc</text></threadedComment></ThreadedComments>'
    )
    _add(parts, "xl/threadedComments/threadedComment1.xml", threaded,
         "application/vnd.ms-excel.threadedcomments+xml")  # fmt: skip
    persons = (
        f'<personList xmlns="{_THREADED}" xmlns:x="{_MAIN}"><person displayName="probe" '
        f'id="{PERSON}" userId="probe" providerId="None"/></personList>'
    )
    _add(parts, "xl/persons/person.xml", persons, "application/vnd.ms-excel.person+xml")
    _relate(parts, "xl/worksheets/sheet1.xml", "rIdTc",
            f"{office}/2017/10/relationships/threadedComment",
            "../threadedComments/threadedComment1.xml")  # fmt: skip
    _relate(parts, "xl/workbook.xml", "rIdPs", f"{office}/2017/10/relationships/person",
            "persons/person.xml")  # fmt: skip
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for part, data in parts.items():
            z.writestr(part, data)


def add_pivot(parts: dict[str, bytes], ref: str, sheet: str, host: str) -> None:
    """An empty pivot table on the sheet part ``host`` at A3, its cache reading ``sheet!ref``.

    Refreshed on opening; its fields are Name and Amt, the source's header.
    """
    cache = (
        f'<pivotCacheDefinition xmlns="{_MAIN}" xmlns:r="{_REL}" saveData="0" refreshOnLoad="1" '
        'createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="0">'
        f'<cacheSource type="worksheet"><worksheetSource ref="{ref}" sheet="{sheet}"/>'
        "</cacheSource>"
        '<cacheFields count="2"><cacheField name="Name" numFmtId="0"><sharedItems/></cacheField>'
        '<cacheField name="Amt" numFmtId="0"><sharedItems containsSemiMixedTypes="0" '
        'containsString="0" containsNumber="1" minValue="4" maxValue="8"/></cacheField>'
        "</cacheFields></pivotCacheDefinition>"
    )
    sml = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    _add(parts, "xl/pivotCache/pivotCacheDefinition1.xml", cache, sml + ".pivotCacheDefinition+xml")
    table = (
        f'<pivotTableDefinition xmlns="{_MAIN}" name="PT" cacheId="1" dataCaption="Values" '
        'updatedVersion="6" minRefreshableVersion="3" createdVersion="6" useAutoFormatting="1" '
        'itemPrintTitles="1" indent="0" outline="1" outlineData="1">'
        '<location ref="A3:C20" firstHeaderRow="1" firstDataRow="1" firstDataCol="0"/>'
        '<pivotFields count="2"><pivotField showAll="0"/><pivotField showAll="0"/></pivotFields>'
        "</pivotTableDefinition>"
    )
    _add(parts, "xl/pivotTables/pivotTable1.xml", table, sml + ".pivotTable+xml")
    rel = _REL + "/"
    _relate(parts, "xl/pivotTables/pivotTable1.xml", "rId1", rel + "pivotCacheDefinition",
            "../pivotCache/pivotCacheDefinition1.xml")  # fmt: skip
    _relate(parts, host, "rIdPv", rel + "pivotTable",
            "../pivotTables/pivotTable1.xml")  # fmt: skip
    _relate(parts, "xl/workbook.xml", "rIdPc", rel + "pivotCacheDefinition",
            "pivotCache/pivotCacheDefinition1.xml")  # fmt: skip
    book = parts["xl/workbook.xml"].decode()
    caches = '<pivotCaches><pivotCache cacheId="1" r:id="rIdPc"/></pivotCaches>'
    book, n = re.subn(r"(<calcPr\b[^>]*/>)", r"\1" + caches, book, count=1)
    assert n == 1, "calcPr"
    parts["xl/workbook.xml"] = book.encode()


def extras(path: Path) -> list[tuple[str, str, str, str]]:
    """Pivot caches' sources, pivot tables' places and threaded comments' cells."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    rows: list[tuple[str, str, str, str]] = []
    for name in sorted(parts):
        xml = parts[name].decode("utf-8", "replace")
        if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", name):
            src = re.search(r"<(?:\w+:)?worksheetSource\b([^>]*)/?>", xml)
            a = _attrs(src.group(1)) if src else {}
            value = ";".join(f"{k}={a[k]}" for k in ("ref", "sheet", "name") if k in a)
            rows.append(("pivot_source", "-", name.rsplit("/", 1)[1], value))
        elif re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", name):
            loc = re.search(r'<(?:\w+:)?location\b[^>]*\bref="([^"]*)"', xml)
            rows.append(("pivot_place", "-", name.rsplit("/", 1)[1], loc.group(1) if loc else ""))
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    for m in re.finditer(r"<sheet\b([^>]*)/>", book):
        sheet = _attrs(m.group(1))
        for target in _rels(parts, rels[sheet["id"]]).values():
            if "/threadedComments/" in target:
                for c in re.findall(r'<(?:\w+:)?threadedComment\b[^>]*\bref="([^"]*)"',
                                    parts[target].decode()):  # fmt: skip
                    rows.append(("threaded", sheet["name"], "-", _unescape(c)))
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
                found = record(copy) + details(copy) + extras(copy)
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in found]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_more_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: as tests/captures/structure_objects.tsv; kinds pivot_source, pivot_place and",
        "#   threaded from extras",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


RECORDERS = (record, details, extras)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_more_probe", __doc__)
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
