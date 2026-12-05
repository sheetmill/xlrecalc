"""A sheet's own auto filter, sort state and page breaks after structural edits.

    uv run python -m capture.structure_sheet_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_sheet_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_sheet_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_sheet_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. On sheet ``S``: numbers in A1:D12 under a header row; the sheet's auto filter over
A1:D12 (not a table's), filtering its second column, with a sort state by column C; row breaks
before rows 6 and 9, column breaks before columns C and E. Edits insert and delete rows inside the
filter and through a break, insert a column before it and delete a column inside it, and shift
cells through it. Each edit is made as ``capture/structure_more_probe.py`` makes its own; the copy
is recorded by ``sheet_items`` here.
Writes ``tests/captures/structure_sheet.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import Edit, _attrs, _cell_text

NAME = "structure_sheet"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("ins_row_inside", "insert_down", "S", "4:4", "a row inserted inside the filter"),
    Edit("del_rows_break", "delete_up", "S", "5:6", "rows deleted through a row break"),
    Edit("ins_row_end", "insert_down", "S", "13:13", "a row inserted just past the filter"),
    Edit("ins_col_before", "insert_right", "S", "A:A", "a column inserted before the filter"),
    Edit("del_col_inside", "delete_left", "S", "B:B", "the filtered column deleted"),
    Edit("del_col_break", "delete_left", "S", "C:C", "a column deleted at a column break"),
    Edit("shift_down", "insert_down", "S", "B3:B4", "cells shifted down inside the filter"),
)


def build(path: Path) -> None:
    """The base workbook (openpyxl's: Excel saves it before each edit's copy is read)."""
    import openpyxl
    from openpyxl.worksheet.pagebreak import Break

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for c, name in enumerate("ABCD", 1):
        ws.cell(1, c, f"h{name}")
    for r in range(2, 13):
        for c in range(1, 5):
            ws.cell(r, c, r * 10 + c)
    ws.auto_filter.ref = "A1:D12"
    ws.auto_filter.add_filter_column(1, ["22", "32"])
    ws.auto_filter.add_sort_condition("C2:C12")
    for r in (5, 8):
        ws.row_breaks.append(Break(id=r))
    for c in (2, 4):
        ws.col_breaks.append(Break(id=c))
    wb.save(path)


def sheet_items(path: Path) -> list[tuple[str, str, str, str]]:
    """Sheet ``S``'s auto filter, its filtered columns, its sort state and its page breaks."""
    with zipfile.ZipFile(path) as z:
        sheet = next(n for n in z.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
        xml = z.read(sheet).decode("utf-8")
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<autoFilter\b([^>]*?)(/>|>(.*?)</autoFilter>)", xml, re.S):
        out.append(("auto_filter", "S", "-", _attrs(m.group(1)).get("ref", "-")))
        for f in re.finditer(
            r"<filterColumn\b([^>]*?)(/>|>(.*?)</filterColumn>)", m.group(3) or "", re.S
        ):
            values = " ".join(re.findall(r'<filter val="([^"]*)"', f.group(3) or ""))
            out.append(("filter_column", "S", _attrs(f.group(1)).get("colId", "?"), values))
    for m in re.finditer(r"<sortState\b([^>]*?)>(.*?)</sortState>", xml, re.S):
        out.append(("sort_state", "S", "-", _attrs(m.group(1)).get("ref", "-")))
        for c in re.finditer(r"<sortCondition\b([^>]*?)/?>", m.group(2)):
            out.append(("sort_condition", "S", "-", _attrs(c.group(1)).get("ref", "-")))
    for kind, tag in (("row_break", "rowBreaks"), ("column_break", "colBreaks")):
        block = re.search(rf"<{tag}\b[^>]*>(.*?)</{tag}>", xml, re.S)
        for b in re.finditer(r"<brk\b([^>]*?)/?>", block.group(1) if block else ""):
            a = _attrs(b.group(1))
            out.append(
                (kind, "S", a.get("id", "?"), f"min={a.get('min', '-')} max={a.get('max', '-')}")
            )
    return out


RECORDERS = (sheet_items,)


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
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in sheet_items(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_sheet_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: edit, kind (auto_filter, filter_column, sort_state, sort_condition,",
        "#   row_break, column_break), sheet, key, value",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_sheet_probe", __doc__)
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
