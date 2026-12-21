"""A deleted sheet's own defined names: which Excel deletes, and which it keeps.

    uv run python -m capture.structure_names_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_names_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_names_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_names_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. Sheets ``A``, ``X`` and ``Y``, numbers in B1:B5 of each. Names local to ``X``:
``xUsed`` (read by a formula on ``A``, ``X!xUsed``), ``xFree`` (read by nothing), ``xSelf`` (read by
a formula on ``X`` itself), ``xByName`` (read by the workbook's name ``wbRef``) and ``xOther``
(``Y!$B$1``, read by nothing); ``yKeep``, local to ``Y``, and the workbook's ``wbX`` (``X!$B$5``),
as controls. The edit deletes ``X``, made as ``capture/structure_more_probe.py`` makes its own;
the copy's defined names and sheet ``A``'s formulas are recorded by ``name_items`` here. Writes
``tests/captures/structure_names.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import Edit, _attrs, _cell_text

NAME = "structure_names"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "A", "-", "the base as Excel saves it, unedited"),
    Edit("del_x", "delete_sheet", "X", "-", "the sheet holding the local names deleted"),
)
NAMES: tuple[tuple[str, str | None, str], ...] = (  # name, scope sheet, text
    ("xUsed", "X", "X!$B$1"),
    ("xFree", "X", "X!$B$2"),
    ("xSelf", "X", "X!$B$3"),
    ("xByName", "X", "X!$B$4"),
    ("xOther", "X", "Y!$B$1"),
    ("yKeep", "Y", "Y!$B$2"),
    ("wbX", None, "X!$B$5"),
    ("wbRef", None, "X!xByName"),
)
FORMULAS_ON_A = ("X!xUsed", "wbRef", "wbX", "Y!yKeep")


def build(path: Path) -> None:
    """The base workbook (openpyxl's: Excel saves it before each edit's copy is read)."""
    import openpyxl
    from openpyxl.workbook.defined_name import DefinedName

    wb = openpyxl.Workbook()
    a = wb.active
    a.title = "A"
    sheets = {"A": a, "X": wb.create_sheet("X"), "Y": wb.create_sheet("Y")}
    for k, ws in enumerate(sheets.values()):
        for r in range(1, 6):
            ws.cell(r, 2, float(100 * (k + 1) + r))
    for r, formula in enumerate(FORMULAS_ON_A, 1):
        a.cell(r, 1, "=" + formula)
    sheets["X"]["A1"] = "=xSelf"
    for name, scope, text in NAMES:
        if scope is None:
            wb.defined_names[name] = DefinedName(name, attr_text=text)
        else:
            sheets[scope].defined_names[name] = DefinedName(name, attr_text=text)
    wb.calculation.fullCalcOnLoad = True
    wb.save(path)


def name_items(path: Path) -> list[tuple[str, str, str, str]]:
    """Each defined name (scope by sheet name, or ``book``) and sheet ``A``'s formulas."""
    with zipfile.ZipFile(path) as z:
        book = z.read("xl/workbook.xml").decode("utf-8")
        sheets = [
            _attrs(m.group(1)).get("name", "?") for m in re.finditer(r"<sheet\b([^>]*)/>", book)
        ]
        first = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<definedName\b([^>]*)>(.*?)</definedName>", book, re.S):
        a = _attrs(m.group(1))
        local = a.get("localSheetId")
        scope = "book" if local is None else sheets[int(local)]
        out.append(("name", scope, a.get("name", "?"), m.group(2)))
    for m in re.finditer(r'<c r="(A\d+)"[^>]*>(.*?)</c>', first, re.S):
        f = re.search(r"<f>([^<]*)</f>", m.group(2))
        v = re.search(r"<v>([^<]*)</v>", m.group(2))
        out.append(
            ("formula", "A", m.group(1), f"{f.group(1) if f else '-'} = {v.group(1) if v else '-'}")
        )
    return out


RECORDERS = (name_items,)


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
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in name_items(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_names_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: edit, kind (name, formula), scope or sheet, name or cell, text",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_names_probe", __doc__)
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
