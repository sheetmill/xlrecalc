"""Cells shifted inside a table, through the object model and through the menus or keys.

    uv run python -m capture.structure_tables_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_tables_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_tables_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_tables_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. On sheet ``S``: a table ``Tb`` at B2:D8 (header row 2, columns ``C1``..``C3``) with
numbers, numbers in column A and F beside it, and formulas in column H reading the table's cells;
sheet ``T`` reads them by cell and by structured reference. Edits shift cells inside the table,
narrower than it and across its width, partly outside it, down, up, left and right: through the
object model (``Range.Insert``/``Range.Delete``, made as ``capture/structure_more_probe.py`` makes
its own) and as a person does, through the menus on the Mac (Insert > Cells, Edit > Delete:
``capture/structure_menu.applescript``) and the keys on Windows (the ribbon's Home > Insert > Insert
Cells and Home > Delete > Delete Cells by their key tips, the job's ``press_keys``). Each copy is
recorded as ``capture/structure_probe.py`` records its own, with the tables' details and the cells
of ``S``.
Writes ``tests/captures/structure_tables.tsv``.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_copy_probe import cells
from capture.structure_objects_probe import details
from capture.structure_probe import Edit, _cell_text

NAME = "structure_tables"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("down_narrow", "insert_down", "S", "C4:C5", "cells shifted down inside, narrower"),
    Edit("down_full", "insert_down", "S", "B4:D5", "cells shifted down across the table"),
    Edit("up_narrow", "delete_up", "S", "C4:C5", "cells deleted inside, shifted up"),
    Edit("up_full", "delete_up", "S", "B4:D5", "cells deleted across the table, up"),
    Edit("left_narrow", "delete_left", "S", "C4:C5", "cells deleted inside, shifted left"),
    Edit("right_narrow", "insert_right", "S", "C4:C5", "cells shifted right inside"),
    Edit("down_partly", "insert_down", "S", "A4:C4", "cells shifted down, partly inside"),
    Edit("up_partly", "delete_up", "S", "C7:C10", "cells deleted up, partly inside"),
    Edit("left_partly", "delete_left", "S", "C1:C3", "cells deleted left, partly inside"),
    Edit("menu_insert", "menu_insert", "S", "C4:C5", "Insert > Cells inside, narrower"),
    Edit("menu_delete", "menu_delete", "S", "C4:C5", "Edit > Delete inside, narrower"),
    Edit("menu_insert_full", "menu_insert", "S", "B4:D5", "Insert > Cells across the table"),
    Edit("menu_insert_wide", "menu_insert", "S", "C4:D4", "Insert > Cells, wider than tall"),
    Edit("menu_delete_wide", "menu_delete", "S", "C4:D4", "Edit > Delete, wider than tall"),
)


def build(path: Path) -> None:
    """The base workbook (openpyxl's)."""
    import openpyxl
    from openpyxl.worksheet.table import Table

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t = wb.create_sheet("T")
    for c, name in enumerate(("C1", "C2", "C3"), 2):
        s.cell(2, c, name)
    for r in range(3, 9):
        for c in range(2, 5):
            s.cell(r, c, float(r * 10 + c))
    for r in range(1, 13):
        s.cell(r, 1, float(r))
        s.cell(r, 6, float(100 + r))
    s.add_table(Table(displayName="Tb", ref="B2:D8"))
    s["H4"] = '=C4+N("h4")'
    s["H5"] = '=SUM(B3:D8)+N("h5")'
    s["H6"] = '=SUM(C3:C8)+N("h6")'
    t["A1"] = '=S!C5+N("t1")'
    t["A2"] = '=SUM(S!B3:D8)+N("t2")'
    t["A3"] = '=SUM(Tb[C2])+N("t3")'
    t["A4"] = '=S!F5+N("t4")'
    t["A5"] = '=S!A5+N("t5")'
    wb.save(path)


def table_items(path: Path) -> list[tuple[str, str, str, str]]:
    """Every reference-bearing item, the tables' details and the cells of ``S``."""
    rows = structure.record(path) + details(path)
    return rows + cells(path, {"S"})


RECORDERS = (table_items,)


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
            if edit.op.startswith("menu_"):
                item = "Insert>Cells" if edit.op == "menu_insert" else "Edit>Delete"
                out = osascript(
                    "structure_menu.applescript",
                    str(base),
                    edit.sheet,
                    edit.target,
                    item,
                    str(copy),
                )
            else:
                out = osascript(
                    "structure_edit.applescript",
                    str(base),
                    str(copy),
                    edit.op,
                    edit.sheet,
                    edit.target,
                )
            fields = out.split(chr(31))
            body.append("\t".join([edit.id, "result", "-", "-", " ".join(fields)]))
            print(edit.id, " ".join(fields), flush=True)
            if fields[0] == "saved":
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in table_items(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_tables_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript, or the menu_ edits by",
        "#   capture/structure_menu.applescript, on a fresh open of the base, then saved)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: as tests/captures/structure_edits.tsv, with table_detail (key the table,",
        "#   value its ref, autoFilter, header and totals counts and columns) and cell records",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def _as_saves() -> tuple[Edit, ...]:
    """The edits, the menu ones as unedited saves (their keys are added to the job apart)."""
    return tuple(e._replace(op="none") if e.op.startswith("menu_") else e for e in EDITS)


def read(job_dir: Path, result: Path) -> Path:
    """Windows: the capture (``structure_probe.read``), each edit named as it was made."""
    path = structure.read(
        job_dir,
        result,
        name=NAME,
        edits=_as_saves(),
        recorders=RECORDERS,
        generator=f"capture/{NAME}_probe.py",
    )
    text = path.read_text(encoding="utf-8")
    for edit, saved in zip(EDITS, _as_saves(), strict=True):
        if edit != saved:
            text = text.replace(
                f"# edit: {saved.id}\t{saved.op}\t", f"# edit: {edit.id}\t{edit.op} (keys)\t", 1
            )
    path.write_text(text, encoding="utf-8")
    return path


def job(job_id: str, out: Path) -> Path:
    """Windows: each edit on its own copy of the base; the menu edits by the keyboard."""
    import json

    plain = tuple(e for e in EDITS if not e.op.startswith("menu_"))
    folder = structure.job(job_id, out, name=NAME, edits=_as_saves(), builder=build)
    manifest = json.loads((folder / "job.json").read_text(encoding="utf-8"))
    for edit, book in zip(EDITS, manifest["workbooks"], strict=True):
        if edit in plain:
            continue
        tips = ["h", "i", "i"] if edit.op == "menu_insert" else ["h", "d", "d"]
        book["steps"][1:1] = [
            {
                "op": "press_keys",
                "sheet": edit.sheet,
                "select": edit.target,
                "keys": [{"key": "alt"}, *tips, {"wait": 1}],
            }
        ]
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_tables_probe", __doc__)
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
