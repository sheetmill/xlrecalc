"""Anchors over rows and columns of different sizes, a pivot table's place: ``structure_places``.

    uv run python -m capture.structure_places_probe run                  # Excel for Mac
    uv run python -m capture.structure_places_probe base OUT             # the base workbook only
    uv run python -m capture.structure_places_probe job JOB OUT          # Windows: write the job
    uv run python -m capture.structure_places_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. Sheet ``S`` has rows of different heights (6: 30 pt, 8: 45 pt, 10: 7.5 pt; the
rest 15) and columns of different widths (B: 20, D: 5; the rest the default), with three charts:
a two-cell anchor and a ``oneCell`` one over B5:E12 (markers with offsets), and a ``oneCell`` one
whose ``from`` lies inside the tall row 6. Sheet ``P`` holds an empty pivot table at A3 whose cache
reads S!R3:S8. Edits delete the anchors' ``from`` row and column (alone, and with the tall row),
delete and insert inside them, and insert and delete rows and columns above, through, beside and
below the pivot table. Each edit is made by ``structure_edit.applescript`` on a fresh open of the
base and the copy recorded by ``capture/structure_probe.py``'s ``record``,
``capture/structure_objects_probe.py``'s ``details`` (the markers with their offsets) and
``capture/structure_more_probe.py``'s ``extras`` (the pivot table's place). Writes
``tests/captures/structure_places.tsv``.
"""

from __future__ import annotations

import datetime as dt
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_more_probe import add_pivot, extras
from capture.structure_objects_probe import details
from capture.structure_probe import Edit, _cell_text, record

NAME = "structure_places"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("anc_del_from_row", "delete_up", "S", "5:5", "the anchors' from row deleted"),
    Edit("anc_del_from_tall", "delete_up", "S", "5:6", "the from row and the tall row deleted"),
    Edit("anc_del_inside_tall", "delete_up", "S", "8:8", "a tall row inside the anchors deleted"),
    Edit("anc_ins_inside", "insert_down", "S", "9:9", "a row inserted inside the anchors"),
    Edit("anc_del_from_col", "delete_left", "S", "B:B", "the anchors' wide from column deleted"),
    Edit("anc_del_inside_col", "delete_left", "S", "D:D", "a narrow column inside them deleted"),
    Edit("pv_ins_above", "insert_down", "P", "1:1", "a row inserted above a pivot table"),
    Edit("pv_del_above", "delete_up", "P", "1:1", "a row deleted above a pivot table"),
    Edit("pv_ins_col", "insert_right", "P", "A:A", "a column inserted at a pivot table's first"),
    Edit("pv_ins_through", "insert_down", "P", "5:5", "a row inserted through a pivot table"),
    Edit("pv_del_through", "delete_up", "P", "5:5", "a row deleted through a pivot table"),
    Edit("pv_ins_right", "insert_right", "P", "E:E", "a column inserted right of a pivot table"),
    Edit("pv_del_below", "delete_up", "P", "30:30", "a row deleted below a pivot table"),
)
RECORDERS = (record, details, extras)
_OFFSET = 95250  # EMU


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import openpyxl
    from openpyxl.chart import BarChart, Reference
    from openpyxl.drawing.spreadsheet_drawing import AnchorMarker, TwoCellAnchor

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    wb.create_sheet("P")
    for row, height in ((6, 30.0), (8, 45.0), (10, 7.5)):
        s.row_dimensions[row].height = height
    s.column_dimensions["B"].width = 20.0
    s.column_dimensions["D"].width = 5.0
    s["R3"], s["S3"] = "Name", "Amt"
    for r in range(4, 9):
        s.cell(r, 18, f"n{r}")
        s.cell(r, 19, float(r))
    anchors = (
        ("twoCell", (1, _OFFSET, 4, _OFFSET), (4, _OFFSET, 11, _OFFSET)),
        ("oneCell", (1, _OFFSET, 4, _OFFSET), (4, _OFFSET, 11, _OFFSET)),
        ("oneCell", (6, 0, 5, 2 * _OFFSET), (8, 0, 9, _OFFSET)),
    )
    for mode, (c1, co1, r1, ro1), (c2, co2, r2, ro2) in anchors:
        chart = BarChart()
        chart.add_data(Reference(s, range_string="S!S4:S8"))
        chart.anchor = TwoCellAnchor(
            editAs=mode,
            _from=AnchorMarker(col=c1, colOff=co1, row=r1, rowOff=ro1),
            to=AnchorMarker(col=c2, colOff=co2, row=r2, rowOff=ro2),
        )
        s.add_chart(chart)
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    add_pivot(parts, "R3:S8", "S", "xl/worksheets/sheet2.xml")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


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
                found = [r for recorder in RECORDERS for r in recorder(copy)]
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in found]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_places_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: as tests/captures/structure_more.tsv",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_places_probe", __doc__)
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
