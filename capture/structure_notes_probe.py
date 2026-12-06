"""Notes' boxes and rows after structural edits, over rows and columns of other sizes.

    uv run python -m capture.structure_notes_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_notes_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_notes_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_notes_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. On sheet ``S``: numbers in A1:A12; rows of their own heights (row 2 at 60 points,
row 4 at 8, row 6 at 30, row 9 hidden) and columns of their own widths (B at 30 characters, D at 3);
notes at B3, C5, E8, B11 and on G7, an empty cell in a row holding only A7. Excel makes the notes,
so that it lays out their boxes: on the Mac ``capture/add_notes.applescript`` adds them to the base
and saves it, and each edit is made on that save; on Windows each workbook's job adds them
(``add_note``) before its edit. The ``none`` edit is the reference for every other. Edits insert and
delete rows and columns above, through and beside the rows and columns of other sizes, shift cells,
and empty row 7 by a shift. Each edit is made as ``capture/structure_more_probe.py`` makes its own;
the copy is recorded by ``note_items`` here: each note's cell, its box's anchor (column, offset,
row, offset at each corner), its box's style, and the sheet's row records.
Writes ``tests/captures/structure_notes.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import Edit, _attrs, _cell_text, _rels

NAME = "structure_notes"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("ins_row_top", "insert_down", "S", "1:1", "a row inserted above every note"),
    Edit("ins_rows_tall", "insert_down", "S", "3:4", "rows inserted below the tall row 2"),
    Edit("del_row_tall", "delete_up", "S", "2:2", "the tall row deleted above the notes"),
    Edit("del_row_short", "delete_up", "S", "4:4", "the short row deleted between notes"),
    Edit("del_row_hidden", "delete_up", "S", "9:9", "the hidden row deleted"),
    Edit("ins_col_wide", "insert_right", "S", "B:B", "a column inserted before the wide B"),
    Edit("del_col_wide", "delete_left", "S", "B:B", "the wide column deleted"),
    Edit("del_col_narrow", "delete_left", "S", "D:D", "the narrow column deleted"),
    Edit("shift_down", "insert_down", "S", "B1:C2", "cells shifted down over the notes"),
    Edit("shift_left_g7", "delete_left", "S", "A7:A7", "row 7's only cell shifted out"),
    Edit("shift_up_g7", "delete_up", "S", "G6:G6", "G7's note shifted up into row 6"),
)
NOTES = ("B3", "C5", "E8", "B11", "G7")


def build(path: Path) -> None:
    """The base workbook (openpyxl's: Excel saves it before each edit's copy is read)."""
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for r in range(1, 13):
        ws.cell(r, 1, float(r))
    for r, height in ((2, 60), (4, 8), (6, 30)):
        ws.row_dimensions[r].height = height
    ws.row_dimensions[9].hidden = True
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["D"].width = 3
    wb.save(path)


def note_items(path: Path, sheet_name: str = "S") -> list[tuple[str, str, str, str]]:
    """The first sheet's notes (cell, anchor, style) and its row records, named ``sheet_name``."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = next(n for n in parts if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
    xml = parts[sheet].decode("utf-8")
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<row\b([^>]*?)(/>|>(.*?)</row>)", xml, re.S):
        a = _attrs(m.group(1))
        keep = ",".join(f"{k}={a[k]}" for k in ("ht", "customHeight", "hidden", "s") if k in a)
        cells = ",".join(re.findall(r'<c r="([A-Z]+\d+)"', m.group(3) or ""))
        out.append(("row", sheet_name, a.get("r", "?"), f"{keep}|{cells}"))
    rels = _rels(parts, sheet)
    for m in re.finditer(r'<(?:\w+:)?legacyDrawing\b[^>]*\br:id="([^"]*)"', xml):
        vml = parts[rels[m.group(1)]].decode("utf-8")
        for shape in re.finditer(r"<v:shape\b([^>]*)>(.*?)</v:shape>", vml, re.S):
            body = shape.group(2)
            row = re.search(r"<x:Row>(\d+)<", body)
            col = re.search(r"<x:Column>(\d+)<", body)
            box = re.search(r"<x:Anchor>\s*(.*?)\s*<", body, re.S)
            style = _attrs(shape.group(1)).get("style", "")
            where = f"{row.group(1) if row else ''},{col.group(1) if col else ''}"
            out.append(("note_anchor", sheet_name, where, box.group(1) if box else ""))
            out.append(("note_style", sheet_name, where, style))
    return out


RECORDERS = (note_items,)


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    plain = CONTAINER / f"xlrecalc_{NAME}_plain.xlsx"
    base = CONTAINER / f"xlrecalc_{NAME}_base.xlsx"
    plain.unlink(missing_ok=True)
    base.unlink(missing_ok=True)
    build(plain)
    osascript("add_notes.applescript", str(plain), *(f"S!{c}" for c in NOTES), str(base))
    plain.unlink()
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
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in note_items(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_notes_probe.py (base: build, its notes added by",
        "#   capture/add_notes.applescript; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: edit, kind (row: attributes|cells; note_anchor: the VML Anchor; note_style),",
        "#   sheet, key (row number, or the note's 0-based row,column), value",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def job(job_id: str, out: Path) -> Path:
    """Windows: each edit on its own copy of the base, its notes added first, then saved."""
    import json

    folder = structure.job(job_id, out, name=NAME, edits=EDITS, builder=build)
    manifest = json.loads((folder / "job.json").read_text(encoding="utf-8"))
    notes = [{"op": "add_note", "range": f"S!{c}", "text": f"note on {c}"} for c in NOTES]
    for book in manifest["workbooks"]:
        book["steps"][1:1] = notes
    manifest["purpose"] = f"probe {NAME}: notes added, then each structural edit, then saved"
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def read(job_dir: Path, result: Path) -> Path:
    """Windows: the capture, the notes' steps set aside (structure_probe.read reads the rest)."""
    import json
    import tempfile

    with tempfile.TemporaryDirectory() as tmp:
        here = Path(tmp)
        outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
        for wb in outcome["workbooks"]:
            added, wb["steps"][1 : 1 + len(NOTES)] = wb["steps"][1 : 1 + len(NOTES)], []
            if any(s["status"] != "ok" for s in added):
                raise SystemExit(f"a note was not added: {[s['status'] for s in added]}")
        (here / "result").mkdir()
        (here / "result" / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
        (here / "result" / "artifacts").symlink_to((result / "artifacts").resolve())
        return structure.read(
            job_dir,
            here / "result",
            name=NAME,
            edits=EDITS,
            recorders=RECORDERS,
            generator=f"capture/{NAME}_probe.py",
        )


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_notes_probe", __doc__)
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
        print(job(args.job_id, args.out))
    elif args.action == "read":
        print(read(args.job_dir, args.result))
    else:
        build(args.out)


if __name__ == "__main__":
    main()
