"""A sheet's sparklines, ignored errors and protected ranges after structural edits.

    uv run python -m capture.structure_ranges_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_ranges_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_ranges_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_ranges_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. On sheet ``S``: numbers in B2:E5; a group of sparklines at F2:F5, each over its
row's B:E; a lone sparkline at H2 over B2:B5; on sheet ``T`` a sparkline at B2 over ``S!B2:E2``
(sparklines, ignored errors and protected ranges are written into the base's XML by hand). Ignored
errors on ``S``: numbers stored as text over ``A2:A5 C7``, formula over ``D7:E8``; protected
ranges ``P1`` over B2:C3 and ``P2`` over ``E2:E10 G1``. Edits insert and delete rows and columns
inside, above and through the data and the sparklines' cells, and shift cells. Each edit is made
as ``capture/structure_more_probe.py`` makes its own; the copy is recorded by ``range_items``.
Writes ``tests/captures/structure_ranges.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import Edit, _attrs, _cell_text, _rels, _unescape

NAME = "structure_ranges"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("ins_row_above", "insert_down", "S", "1:1", "a row inserted above everything"),
    Edit("ins_row_inside", "insert_down", "S", "3:3", "a row inserted inside the data"),
    Edit("ins_row_end", "insert_down", "S", "6:6", "a row inserted just past the data"),
    Edit("del_row_data", "delete_up", "S", "3:3", "a data row and its sparkline deleted"),
    Edit("del_rows_first", "delete_up", "S", "2:2", "the first row, with H2's sparkline"),
    Edit("ins_col_inside", "insert_right", "S", "C:C", "a column inserted inside the data"),
    Edit("del_col_data", "delete_left", "S", "C:C", "a data column deleted"),
    Edit("del_col_spark", "delete_left", "S", "F:F", "the sparklines' column deleted"),
    Edit("del_col_first", "delete_left", "S", "B:B", "the data's first column deleted"),
    Edit("shift_down", "insert_down", "S", "F3:F3", "a sparkline's cell shifted down"),
    Edit("shift_right", "insert_right", "S", "B3:E3", "a data row shifted right"),
    Edit("del_cells_left", "delete_left", "S", "C2:C5", "data cells shifted left"),
)

_SPARK = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XM = "http://schemas.microsoft.com/office/excel/2006/main"


def _group(pairs: list[tuple[str, str]]) -> str:
    lines = "".join(
        f"<x14:sparkline><xm:f>{f}</xm:f><xm:sqref>{at}</xm:sqref></x14:sparkline>"
        for f, at in pairs
    )
    colors = "".join(
        f'<x14:{k} rgb="FF{v}"/>'
        for k, v in (
            ("colorSeries", "376092"),
            ("colorNegative", "D00000"),
            ("colorAxis", "000000"),
            ("colorMarkers", "D00000"),
            ("colorFirst", "D00000"),
            ("colorLast", "D00000"),
            ("colorHigh", "D00000"),
            ("colorLow", "D00000"),
        )
    )
    return (
        f'<x14:sparklineGroup displayEmptyCellsAs="gap">{colors}'
        f"<x14:sparklines>{lines}</x14:sparklines></x14:sparklineGroup>"
    )


def _sparklines(groups: list[list[tuple[str, str]]]) -> str:
    body = "".join(_group(g) for g in groups)
    return (
        f'<extLst><ext uri="{_SPARK}" xmlns:x14="{_X14}">'
        f'<x14:sparklineGroups xmlns:xm="{_XM}">{body}</x14:sparklineGroups></ext></extLst>'
    )


def build(path: Path) -> None:
    """The base workbook (openpyxl's, sparklines and ignored errors added to its sheets' XML)."""
    import openpyxl

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t = wb.create_sheet("T")
    for r in range(2, 6):
        for c in range(2, 6):
            s.cell(r, c, float(r * 10 + c))
    for r in range(2, 6):
        s.cell(r, 1, str(r))  # numbers stored as text
    s["C7"] = "7"
    s["D7"], s["E7"], s["D8"], s["E8"] = "=1", "=1", "=2", "=2"
    t["A1"] = "t"
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = "xl/worksheets/sheet1.xml"
    xml = parts[sheet].decode("utf-8")
    ignored = (
        '<ignoredErrors><ignoredError sqref="A2:A5 C7" numberStoredAsText="1"/>'
        '<ignoredError sqref="D7:E8" formula="1"/></ignoredErrors>'
    )
    protected = (
        '<protectedRanges><protectedRange sqref="B2:C3" name="P1"/>'
        '<protectedRange sqref="E2:E10 G1" name="P2"/></protectedRanges>'
    )
    xml = xml.replace("</sheetData>", "</sheetData>" + protected, 1)
    xml = xml.replace("</worksheet>", ignored + "</worksheet>")
    rows = [(f"S!B{r}:E{r}", f"F{r}") for r in range(2, 6)]
    xml = xml.replace("</worksheet>", _sparklines([rows, [("S!B2:B5", "H2")]]) + "</worksheet>")
    parts[sheet] = xml.encode("utf-8")
    other = "xl/worksheets/sheet2.xml"
    xml = parts[other].decode("utf-8")
    parts[other] = xml.replace(
        "</worksheet>", _sparklines([[("S!B2:E2", "B2")]]) + "</worksheet>"
    ).encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def range_items(path: Path) -> list[tuple[str, str, str, str]]:
    """Every sheet's sparklines, ignored errors and protected ranges."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode("utf-8")
    rels = _rels(parts, "xl/workbook.xml")
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<sheet\b([^>]*)/>", book):
        a = _attrs(m.group(1))
        xml = parts[rels[a["id"]]].decode("utf-8")
        name = a["name"]
        for k, g in enumerate(
            re.finditer(r"<x14:sparklineGroup\b.*?</x14:sparklineGroup>", xml, re.S), 1
        ):
            for s in re.finditer(
                r"<xm:f>(.*?)</xm:f>\s*<xm:sqref>(.*?)</xm:sqref>", g.group(0), re.S
            ):
                out.append(("sparkline", name, f"{k}:{s.group(2)}", _unescape(s.group(1))))
        for e in re.finditer(r"<ignoredError\b([^>]*?)/>", xml):
            ea = _attrs(e.group(1))
            kinds = ",".join(sorted(k for k in ea if k != "sqref"))
            out.append(("ignored_error", name, kinds, ea.get("sqref", "")))
        for p in re.finditer(r"<protectedRange\b([^>]*?)/?>", xml):
            pa = _attrs(p.group(1))
            out.append(("protected_range", name, pa.get("name", ""), pa.get("sqref", "")))
    return out


RECORDERS = (range_items,)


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
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in range_items(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_ranges_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: edit, kind, sheet, key, value; sparkline: key group:cell, value its data;",
        "#   ignored_error: key its kinds, value its sqref; protected_range: key its name, value",
        "#   its sqref",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_ranges_probe", __doc__)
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


if __name__ == "__main__":
    main()
