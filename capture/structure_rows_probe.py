"""Rows and cell records after structural edits: capture ``structure_rows``.

    uv run python -m capture.structure_rows_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_rows_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_rows_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_rows_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. What the other structure captures leave out: which ``<row>`` and ``<c>`` records
a saved copy holds after an edit, and its ``<dimension>``. On sheet ``S``: numbers in A1:E3;
cells in column D alone on rows 20 to 22, and on row 23, whose height is set; numbers in K40:K41,
the sheet's last cells; a merge M1:N2 with a fill, so that its covered cells have records. Edits
delete columns D:E (rows 20 to 23 emptied), delete cells D20:D23 shifting up, insert cells
K40:K41 shifting down (rows made past the sheet's last), and insert a cell at N1 shifting down,
which cuts the merge. Each edit is made as ``capture/structure_more_probe.py`` makes its own; the
copy is recorded by ``rows`` here. Writes ``tests/captures/structure_rows.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import Edit, _attrs, _cell_text

NAME = "structure_rows"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("cols_emptying", "delete_left", "S", "D:E", "columns deleted, rows 20:23 emptied"),
    Edit("up_emptying", "delete_up", "S", "D20:D23", "cells shifted up, rows 20:23 emptied"),
    Edit("down_past", "insert_down", "S", "K40:K41", "cells shifted down past the last row"),
    Edit(
        "merge_cut", "insert_down", "S", "N1", "a cell inserted, cells shifted down through a merge"
    ),
)


def build(path: Path) -> None:
    """The base workbook (openpyxl's: Excel saves it before each edit's copy is read)."""
    import openpyxl
    from openpyxl.styles import PatternFill

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for r in range(1, 4):
        for c in range(1, 6):
            ws.cell(r, c, r * 10 + c)
    for r in range(20, 24):
        ws.cell(r, 4, r)
    ws.row_dimensions[23].height = 30
    ws["K40"], ws["K41"] = 40, 41
    fill = PatternFill("solid", fgColor="FFFF00")
    for ref in ("M1", "N1", "M2", "N2"):
        ws[ref].fill = fill
    ws["M1"] = "merged"
    ws.merge_cells("M1:N2")
    wb.save(path)


def rows(path: Path) -> list[tuple[str, str, str, str]]:
    """Sheet ``S``'s dimension, each row's attributes but ``spans``, and each cell record."""
    with zipfile.ZipFile(path) as z:
        names = z.namelist()
        sheet = next(n for n in names if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
        xml = z.read(sheet).decode("utf-8")
    out: list[tuple[str, str, str, str]] = []
    dim = re.search(r'<dimension ref="([^"]*)"', xml)
    out.append(("dimension", "S", "-", dim.group(1) if dim else "-"))
    for m in re.finditer(r"<row\b([^>]*?)(/>|>(.*?)</row>)", xml, re.S):
        attrs = _attrs(m.group(1))
        r = attrs.pop("r", "?")
        attrs.pop("spans", None)
        out.append(("row", "S", r, " ".join(f"{k}={v}" for k, v in sorted(attrs.items()))))
        for c in re.finditer(r"<c\b([^>]*?)(/>|>(.*?)</c>)", m.group(3) or "", re.S):
            cell = _attrs(c.group(1))
            body = c.group(3) or ""
            held = "value" if re.search(r"<(v|f|is)\b", body) else "empty"
            style = f" s={cell['s']}" if "s" in cell else ""
            out.append(("cell", "S", cell.get("r", "?"), held + style))
    for m in re.finditer(r'<mergeCell ref="([^"]*)"', xml):
        out.append(("merge", "S", m.group(1), "-"))
    return out


RECORDERS = (rows,)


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
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in rows(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_rows_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: edit, kind (dimension, row, cell, merge), sheet, key, value: a row's",
        "#   attributes but spans; a cell's record, value (v, f or is) or empty, and its style",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_rows_probe", __doc__)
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
