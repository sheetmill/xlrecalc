"""Excel's four table commands, and Insert > Cells on a square selection, inside a table.

    uv run python -m capture.structure_table_commands_probe run         # Excel for Mac
    uv run python -m capture.structure_table_commands_probe base OUT    # write the base only
    uv run python -m capture.structure_table_commands_probe job JOB OUT    # Windows: the job
    uv run python -m capture.structure_table_commands_probe read JOB_DIR RESULT  # the capture

Non-interactive. The base is ``capture/structure_tables_probe.py``'s (a table ``Tb`` at B2:D8).
Each edit selects a range and gives one of Excel's table commands as a person does: Insert Table
Rows Above, Insert Table Columns to the Left, Delete Table Rows, Delete Table Columns, on a range
of three rows and two columns inside the table and on one partly outside it; and Insert > Cells
on a square selection inside the table (documentation of the menus' own choice). On the Mac
through the menu bar (``capture/structure_menu.applescript``, the items in ``MAC_ITEMS``), on
Windows through the ribbon's key tips (Home > Insert, Home > Delete: ``WINDOWS_TIPS``). Each
copy is recorded as ``capture/structure_tables_probe.py`` records its own.
Writes ``tests/captures/structure_table_commands.tsv``.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import Edit, _cell_text
from capture.structure_tables_probe import build, table_items

NAME = "structure_table_commands"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("rows_above", "rows_above", "S", "C4:D6", "Insert Table Rows Above, 3 rows by 2"),
    Edit("columns_left", "columns_left", "S", "C4:D6", "Insert Table Columns to the Left"),
    Edit("delete_rows", "delete_rows", "S", "C4:D6", "Delete Table Rows, 3 rows by 2"),
    Edit("delete_columns", "delete_columns", "S", "C4:D6", "Delete Table Columns, 3 by 2"),
    Edit("rows_above_partly", "rows_above", "S", "A4:C6", "Insert Table Rows Above, partly"),
    Edit("columns_left_partly", "columns_left", "S", "A4:C6", "Insert Table Columns, partly"),
    Edit("delete_rows_partly", "delete_rows", "S", "A4:C6", "Delete Table Rows, partly"),
    Edit("delete_columns_partly", "delete_columns", "S", "A4:C6", "Delete Table Columns, partly"),
    Edit("cells_square", "cells", "S", "C4:D5", "Insert > Cells on a square selection"),
    Edit("columns_left_first", "columns_left", "S", "B4:B5", "Insert Table Columns, first column"),
    Edit("columns_left_past", "columns_left", "S", "C4:E5", "Insert Table Columns, past its edge"),
)
# The Mac's menu bar has no table commands by name: inside a table its Insert > Rows and Columns
# and Edit > Delete Row are the table's; there is no Delete Column (reported as missing)
MAC_ITEMS = {
    "rows_above": "Insert>Rows",
    "columns_left": "Insert>Columns",
    "delete_rows": "Edit>Delete Row",
    "delete_columns": "Edit>Delete Column",
    "cells": "Insert>Cells",
}
WINDOWS_TIPS: dict[str, list[object]] = {
    "rows_above": ["h", "i", "a"],
    "columns_left": ["h", "i", "l"],
    "delete_rows": ["h", "d", "l"],
    "delete_columns": ["h", "d", "m"],
    "cells": ["h", "i", "i"],
}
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
            if edit.op == "none":
                out = osascript(
                    "structure_edit.applescript", str(base), str(copy), "none", edit.sheet, "-"
                )
            else:
                out = osascript(
                    "structure_menu.applescript",
                    str(base),
                    edit.sheet,
                    edit.target,
                    MAC_ITEMS[edit.op],
                    str(copy),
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
        "# generator: capture/structure_table_commands_probe.py (base: structure_tables' build;",
        "#   edits: EDITS; each made by capture/structure_menu.applescript, the menu items in",
        "#   MAC_ITEMS, on a fresh open of the base, then saved)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: as tests/captures/structure_edits.tsv, with table_detail (key the table,",
        "#   value its ref, autoFilter, header and totals counts and columns) and cell records",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def _as_saves() -> tuple[Edit, ...]:
    """The edits as unedited saves (their keys are added to the job apart)."""
    return tuple(e._replace(op="none") for e in EDITS)


def read(job_dir: Path, result: Path) -> Path:
    """Windows: ``tests/captures/windows/structure_table_commands.tsv`` and the job beside it.

    A command the ribbon does not offer leaves its key tips open, and the step fails: recorded as
    refused, with the runner's message.
    """
    import hashlib
    import json
    import shutil
    import sys

    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    if header["manifest_sha256"] != hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    body: list[str] = []
    for edit, wb in zip(EDITS, outcome["workbooks"], strict=True):
        steps = wb["steps"]
        failed = next((s for s in steps[1:] if s["status"] != "ok"), None)
        if failed is not None:
            message = str((failed.get("error") or {}).get("message", failed["status"]))
            body.append("\t".join([edit.id, "result", "-", "-", f"refused {message}"]))
            continue
        saved = result / "artifacts" / f"{edit.id}.saved.xlsx"
        body.append("\t".join([edit.id, "result", "-", "-", "saved"]))
        body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in table_items(saved)]
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        f"# generator: capture/{NAME}_probe.py (job: each edit on a copy of the base, by keys)",
        f"# method: the job beside this file ({NAME}.job.json)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        f"# columns: as tests/captures/{NAME}.tsv",
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def job(job_id: str, out: Path) -> Path:
    """Windows: each edit on its own copy of the base, made by the ribbon's key tips."""
    import json

    folder = structure.job(job_id, out, name=NAME, edits=_as_saves(), builder=build)
    manifest = json.loads((folder / "job.json").read_text(encoding="utf-8"))
    for edit, book in zip(EDITS, manifest["workbooks"], strict=True):
        if edit.op == "none":
            continue
        book["steps"][1:1] = [
            {
                "op": "press_keys",
                "sheet": edit.sheet,
                "select": edit.target,
                "keys": [{"key": "alt"}, *WINDOWS_TIPS[edit.op], {"wait": 1}],
            }
        ]
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_table_commands_probe", __doc__)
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
