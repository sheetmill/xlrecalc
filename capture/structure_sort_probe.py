"""A sheet's sort state, from a sort Excel makes, after structural edits.

    uv run python -m capture.structure_sort_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_sort_probe base OUT    # write the base workbook only
    uv run python -m capture.structure_sort_probe job JOB OUT    # Windows: write the job
    uv run python -m capture.structure_sort_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. On sheet ``S``: a header row and numbers in A1:D12, which Excel sorts before
the edits, by column A, ascending, its first row a header: on the Mac through the object model
(``capture/structure_sort.applescript``, then each edit on that save), on Windows through the
ribbon's keys (Alt, A, S, A: Data > Sort A to Z) in each workbook's job before its edit. Edits
insert and delete rows inside and at the range, insert a column before it, delete its sorted and
another column, and shift cells. Each edit is made as ``capture/structure_more_probe.py`` makes
its own; the copy is recorded by ``sort_items``: the sheet's sort state, a range and conditions.
Writes ``tests/captures/structure_sort.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import zipfile
from pathlib import Path

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import Edit, _attrs, _cell_text

NAME = "structure_sort"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("ins_row_inside", "insert_down", "S", "4:4", "a row inserted inside the range"),
    Edit("ins_row_end", "insert_down", "S", "13:13", "a row inserted just past the range"),
    Edit("ins_row_above", "insert_down", "S", "1:1", "a row inserted above the range"),
    Edit("del_rows", "delete_up", "S", "5:6", "rows deleted inside the range"),
    Edit("ins_col_before", "insert_right", "S", "A:A", "a column inserted before the range"),
    Edit("del_col_sorted", "delete_left", "S", "A:A", "the sorted column deleted"),
    Edit("del_col_other", "delete_left", "S", "C:C", "another column deleted"),
    Edit("shift_down", "insert_down", "S", "B3:B4", "cells shifted down inside the range"),
)


def build(path: Path) -> None:
    """The plain base (openpyxl's: Excel sorts it before each edit's copy is read)."""
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    for c, name in enumerate("ABCD", 1):
        ws.cell(1, c, f"h{name}")
    for r in range(2, 13):
        for c in range(1, 5):
            ws.cell(r, c, float((r * 37 + c * 11) % 50))
    wb.save(path)


def sort_items(path: Path) -> list[tuple[str, str, str, str]]:
    """Sheet ``S``'s sort states: each one's range and its conditions' ranges."""
    with zipfile.ZipFile(path) as z:
        sheet = next(n for n in z.namelist() if re.fullmatch(r"xl/worksheets/sheet\d+\.xml", n))
        xml = z.read(sheet).decode("utf-8")
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<sortState\b([^>]*?)>(.*?)</sortState>", xml, re.S):
        where = (
            "auto_filter"
            if "<autoFilter" in xml[: m.start()] and "</autoFilter>" in xml[m.end() :]
            else "sheet"
        )
        out.append(("sort_state", "S", where, _attrs(m.group(1)).get("ref", "-")))
        for c in re.finditer(r"<sortCondition\b([^>]*?)/?>", m.group(2)):
            a = _attrs(c.group(1))
            out.append(("sort_condition", "S", a.get("descending", "0"), a.get("ref", "-")))
    return out


RECORDERS = (sort_items,)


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
    osascript("structure_sort.applescript", str(plain), "S", "A1:D12", str(base))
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
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in sort_items(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_sort_probe.py (base: build, sorted by",
        "#   capture/structure_sort.applescript; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: edit, kind (sort_state: key where it is, value its range; sort_condition:",
        "#   key descending, value its range), sheet, key, value",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


SORT_KEYS: list[object] = [{"key": "alt"}, "a", "s", "a"]


def job(job_id: str, out: Path) -> Path:
    """Windows: each edit on its own copy of the base, sorted first by the ribbon's keys."""
    import json

    folder = structure.job(job_id, out, name=NAME, edits=EDITS, builder=build)
    manifest = json.loads((folder / "job.json").read_text(encoding="utf-8"))
    sort = {"op": "press_keys", "sheet": "S", "select": "A1:D12", "keys": SORT_KEYS}
    for book in manifest["workbooks"]:
        book["steps"][1:1] = [sort]
    manifest["purpose"] = f"probe {NAME}: a sort by the ribbon's keys, then each edit, saved"
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def read(job_dir: Path, result: Path) -> Path:
    """Windows: the capture, the sort's step set aside (structure_probe.read reads the rest)."""
    import json
    import tempfile

    with tempfile.TemporaryDirectory() as tmp:
        here = Path(tmp) / "result"
        here.mkdir()
        outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
        for wb in outcome["workbooks"]:
            sort = wb["steps"].pop(1)
            if sort["status"] != "ok":
                raise SystemExit(f"the sort was not made: {sort['status']}")
        (here / "result.json").write_text(json.dumps(outcome), encoding="utf-8")
        (here / "artifacts").symlink_to((result / "artifacts").resolve())
        return structure.read(
            job_dir,
            here,
            name=NAME,
            edits=EDITS,
            recorders=RECORDERS,
            generator=f"capture/{NAME}_probe.py",
        )


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_sort_probe", __doc__)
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
