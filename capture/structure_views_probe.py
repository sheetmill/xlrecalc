"""A sheet's own view and its custom views after structural edits.

    uv run python -m capture.structure_views_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_views_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_views_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_views_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. On sheet ``S``: numbers in B2:E12; its view's top-left cell B3, frozen at C4,
its selection D6:E8 with the active cell E7; a custom view ``V1`` (and the workbook's entry for
it) with the top-left cell C5, its selection C7:D9 with the active cell D8, a row break before
row 9 and a column break before column D, written into the base's XML by hand (openpyxl writes
none). Edits as ``capture/structure_ranges_probe.py``'s, each made as
``capture/structure_more_probe.py`` makes its own; the copy is recorded by ``view_items``.
Writes ``tests/captures/structure_views.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import _attrs, _cell_text
from capture.structure_ranges_probe import EDITS as RANGE_EDITS

NAME = "structure_views"
EDITS = RANGE_EDITS
GUID = "{6F9A2C1E-5B4D-4E2A-9C3B-1A2B3C4D5E6F}"


def build(path: Path) -> None:
    """The base workbook (openpyxl's, its views written into the parts by hand)."""
    import openpyxl

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    for r in range(2, 13):
        for c in range(2, 6):
            s.cell(r, c, float(r * 10 + c))
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = "xl/worksheets/sheet1.xml"
    xml = parts[sheet].decode("utf-8")
    view = (
        '<sheetViews><sheetView tabSelected="1" topLeftCell="B3" workbookViewId="0">'
        '<pane xSplit="2" ySplit="3" topLeftCell="C4" activePane="bottomRight" state="frozen"/>'
        '<selection pane="topRight"/><selection pane="bottomLeft"/>'
        '<selection pane="bottomRight" activeCell="E7" sqref="D6:E8"/></sheetView></sheetViews>'
    )
    xml = re.sub(r"<sheetViews>.*?</sheetViews>", view, xml, count=1, flags=re.S)
    custom = (
        f'<customSheetViews><customSheetView guid="{GUID}" topLeftCell="C5">'
        '<selection activeCell="D8" sqref="C7:D9"/>'
        '<rowBreaks count="1" manualBreakCount="1"><brk id="8" max="16383" man="1"/></rowBreaks>'
        '<colBreaks count="1" manualBreakCount="1"><brk id="3" max="1048575" man="1"/></colBreaks>'
        '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" '
        'footer="0.3"/></customSheetView></customSheetViews>'
    )
    xml = xml.replace("</sheetData>", "</sheetData>" + custom, 1)
    parts[sheet] = xml.encode("utf-8")
    book = parts["xl/workbook.xml"].decode("utf-8")
    entry = (
        f'<customWorkbookViews><customWorkbookView name="V1" guid="{GUID}" windowWidth="800" '
        'windowHeight="600" activeSheetId="1"/></customWorkbookViews>'
    )
    book = re.sub(r"(<calcPr\b[^>]*/>)", r"\1" + entry, book, count=1)  # after calcPr
    parts["xl/workbook.xml"] = book.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def view_items(path: Path) -> list[tuple[str, str, str, str]]:
    """Sheet ``S``'s view (top-left cell, pane, selections) and custom views."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    out: list[tuple[str, str, str, str]] = []
    for kind, tag in (("sheet_view", "sheetView"), ("custom_view", "customSheetView")):
        for v in re.finditer(rf"<{tag}\b([^>]*)>(.*?)</{tag}>", xml, re.S):
            out.append((kind, "S", "topLeftCell", _attrs(v.group(1)).get("topLeftCell", "-")))
            for p in re.finditer(r"<pane\b([^>]*?)/>", v.group(2)):
                a = _attrs(p.group(1))
                split = f"{a.get('xSplit', '-')},{a.get('ySplit', '-')}"
                out.append((kind, "S", "pane", f"{a.get('topLeftCell', '-')} split {split}"))
            for sel in re.finditer(r"<selection\b([^>]*?)/>", v.group(2)):
                a = _attrs(sel.group(1))
                key = f"selection {a.get('pane', '-')}"
                out.append((kind, "S", key, f"{a.get('activeCell', '-')} {a.get('sqref', '-')}"))
            for b in re.finditer(r"<(row|col)Breaks\b.*?</\1Breaks>", v.group(2), re.S):
                ids = re.findall(r'<brk\b[^>]*?\bid="(\d+)"', b.group(0))
                out.append((kind, "S", f"{b.group(1)}_breaks", ",".join(ids)))
    return out


RECORDERS = (view_items,)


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
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in view_items(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_views_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: edit, kind (sheet_view or custom_view: key what, value the cell or range),",
        "#   sheet, key, value",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_views_probe", __doc__)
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
