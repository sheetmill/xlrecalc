"""A sheet's scenarios, data consolidation, cell watches and web publish items after edits.

    uv run python -m capture.structure_extras_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_extras_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_extras_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_extras_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. On sheet ``S``: numbers in B2:E5; a scenario ``Sc1`` changing B2 and C3, the
scenarios' result cells D5; data consolidation from S!B2:C5 and T!B2:C5; cell watches on B3 and
E9; a web publish item of B2:C5. All four are written into the base's XML by hand (openpyxl
writes none). Edits as ``capture/structure_ranges_probe.py``'s, each made as
``capture/structure_more_probe.py`` makes its own; the copy is recorded by ``extra_items``.
Writes ``tests/captures/structure_extras.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import _attrs, _cell_text, _rels
from capture.structure_ranges_probe import EDITS as RANGE_EDITS

NAME = "structure_extras"
EDITS = RANGE_EDITS


def build(path: Path) -> None:
    """The base workbook (openpyxl's, the four elements added to sheet S's XML)."""
    import openpyxl

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t = wb.create_sheet("T")
    for r in range(2, 6):
        for c in range(2, 6):
            s.cell(r, c, float(r * 10 + c))
            t.cell(r, c, float(r * 10 + c))
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = "xl/worksheets/sheet1.xml"
    xml = parts[sheet].decode("utf-8")
    after_data = (
        '<scenarios current="0" show="0" sqref="D5">'
        '<scenario name="Sc1" count="2" user="probe"><inputCells r="B2" val="1"/>'
        '<inputCells r="C3" val="2"/></scenario></scenarios>'
        '<dataConsolidate function="sum"><dataRefs count="2">'
        '<dataRef ref="B2:C5" sheet="S"/><dataRef ref="B2:C5" sheet="T"/></dataRefs>'
        "</dataConsolidate>"
    )
    xml = xml.replace("</sheetData>", "</sheetData>" + after_data, 1)
    at_end = (
        '<cellWatches><cellWatch r="B3"/><cellWatch r="E9"/></cellWatches>'
        '<webPublishItems count="1"><webPublishItem id="1234" divId="probe_1234" '
        'sourceType="range" sourceRef="B2:C5" destinationFile="probe.htm"/></webPublishItems>'
    )
    xml = xml.replace("</worksheet>", at_end + "</worksheet>")
    parts[sheet] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def extra_items(path: Path) -> list[tuple[str, str, str, str]]:
    """Every sheet's scenarios, data consolidation, cell watches and web publish items."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode("utf-8")
    rels = _rels(parts, "xl/workbook.xml")
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<sheet\b([^>]*)/>", book):
        a = _attrs(m.group(1))
        xml = parts[rels[a["id"]]].decode("utf-8")
        name = a["name"]
        for sc in re.finditer(r"<scenarios\b([^>]*)>(.*?)</scenarios>", xml, re.S):
            out.append(("scenario_results", name, "-", _attrs(sc.group(1)).get("sqref", "")))
            for one in re.finditer(r"<scenario\b([^>]*)>(.*?)</scenario>", sc.group(2), re.S):
                title = _attrs(one.group(1)).get("name", "")
                for cell in re.finditer(r'<inputCells\b[^>]*?\br="([^"]*)"', one.group(2)):
                    out.append(("scenario_cell", name, title, cell.group(1)))
        for d in re.finditer(r"<dataRef\b([^>]*?)/?>", xml):
            da = _attrs(d.group(1))
            out.append(("consolidation", name, da.get("sheet", "-"), da.get("ref", "")))
        for w in re.finditer(r'<cellWatch\b[^>]*?\br="([^"]*)"', xml):
            out.append(("cell_watch", name, "-", w.group(1)))
        for p in re.finditer(r"<webPublishItem\b([^>]*?)/?>", xml):
            pa = _attrs(p.group(1))
            out.append(("web_publish", name, pa.get("id", ""), pa.get("sourceRef", "")))
    return out


RECORDERS = (extra_items,)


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
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in extra_items(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_extras_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: edit, kind, sheet, key, value; scenario_cell: key the scenario, value its",
        "#   cell; scenario_results: value the scenarios' sqref; consolidation: key the sheet,",
        "#   value the ref; cell_watch: value the cell; web_publish: key its id, value its",
        "#   sourceRef",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_extras_probe", __doc__)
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
