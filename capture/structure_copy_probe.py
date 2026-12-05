"""Ranges copied and moved, and sheets copied, as Excel makes them: capture ``structure_copy``.

    uv run python -m capture.structure_copy_probe run          # Excel for Mac: every edit
    uv run python -m capture.structure_copy_probe run EDIT...  # only the edits named (a subset)
    uv run python -m capture.structure_copy_probe base OUT     # write the base workbook only
    uv run python -m capture.structure_copy_probe job JOB OUT  # Windows: write the job
    uv run python -m capture.structure_copy_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. The base is ``capture/structure_probe.py``'s (``build``): sheet ``S`` with numbers
in B5:H10, a dynamic array at F5, a shared formula over G5:G10, formulas in column N, a merge, a
hyperlink, notes, conditional formats, validation, charts, a legacy array formula L25:L27 and a
table ``Tb`` at J30:K36; sheet ``T`` reading ``S`` in every form a reference takes; 3-D references
on ``W``; defined names of both scopes. Each edit (``EDITS``) is made on a fresh open of the base by
``capture/structure_copy.applescript``: a range copied (``Range.Copy`` with a destination) or moved
(``Range.Cut``, then ``Worksheet.Paste`` with a destination), the same through the keyboard (the
source selected, Command-C or Command-X, the destination selected, Command-V), or a sheet copied
(``Worksheet.Copy`` before or after a sheet). Each copy is recorded as
``capture/structure_probe.py`` records its own (every place a reference lives), with every cell's
style, type and value on the sheets the edit writes, and the sheets' order.
Writes ``tests/captures/structure_copy.tsv``. On Windows the job makes each edit with the job
format's ``copy_range``, ``cut_range`` and ``copy_sheet``, and the keyboard twins with
``press_keys`` (Ctrl+C or Ctrl+X on the source, Go To through Ctrl+G, Ctrl+V); ``read`` writes
``tests/captures/windows/structure_copy.tsv`` and the job beside it.
"""

from __future__ import annotations

import datetime as dt
import re
import sys
import zipfile
from pathlib import Path
from typing import NamedTuple

from capture import _cli
from capture import structure_probe as structure
from capture.structure_probe import _attrs, _cell_text, _rels, _unescape

NAME = "structure_copy"


class Edit(NamedTuple):
    id: str
    op: str  # an operation structure_copy.applescript knows
    sheet: str
    source: str
    to_sheet: str
    to: str
    question: str


EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "S", "-", "the base as Excel saves it, unedited"),
    # copies
    Edit("c_band", "copy", "S", "B5:H10", "S", "B40", "the band copied down: shared, spill, notes"),
    Edit("c_band_keys", "copy_keys", "S", "B5:H10", "S", "B40", "the same through the keyboard"),
    Edit("c_off_grid", "copy", "S", "N20:N23", "S", "N1", "formulas copied up past row 1"),
    Edit("c_off_keys", "copy_keys", "S", "N20:N23", "S", "N1", "the same through the keyboard"),
    Edit("c_right_edge", "copy", "S", "N2:N3", "S", "XFD2", "formulas copied right past XFD"),
    Edit("c_to_sheet", "copy", "S", "N2:N9", "T", "N2", "formulas copied to another sheet"),
    Edit("c_repeat", "copy", "S", "B2:B3", "S", "R40:S43", "a destination twice the source"),
    Edit("c_merge_link", "copy", "S", "B12:C15", "S", "B45", "a merge and a hyperlink copied"),
    Edit("c_array", "copy", "S", "L25:L27", "S", "M40", "a legacy array formula copied"),
    Edit("c_table", "copy", "S", "J30:K36", "S", "J50", "a whole table copied"),
    Edit("c_table_part", "copy", "S", "J31:K32", "S", "J60", "part of a table copied"),
    Edit("c_over_merge", "copy", "S", "B5:B6", "S", "C12", "pasted over part of a merge"),
    Edit("c_over_array", "copy", "S", "B5", "S", "L26", "pasted over part of a legacy array"),
    Edit("c_over_spill", "copy", "S", "B5", "S", "F7", "pasted over a spill's cell"),
    Edit("c_over_table", "copy", "S", "B5:D6", "S", "J35", "pasted over a table's last rows"),
    # moves
    Edit("m_band", "cut", "S", "B5:H10", "S", "B40", "the band moved: references follow"),
    Edit("m_band_keys", "cut_keys", "S", "B5:H10", "S", "B40", "the same through the keyboard"),
    Edit("m_cell", "cut", "S", "B7", "S", "Z7", "one cell with a note moved"),
    Edit("m_overlap", "cut", "S", "B5:C6", "S", "C6", "moved onto part of itself"),
    Edit("m_overwrite", "cut", "S", "B1:B4", "S", "B5", "moved over referenced cells"),
    Edit("m_over_keys", "cut_keys", "S", "B1:B4", "S", "B5", "the same through the keyboard"),
    Edit("m_to_sheet", "cut", "S", "B5:B10", "U", "C5", "moved to another sheet"),
    Edit("m_formulas", "cut", "S", "N2:N9", "S", "P2", "formulas moved: their targets kept"),
    Edit("m_rows", "cut", "S", "5:10", "S", "A40", "whole rows moved"),
    Edit("m_table", "cut", "S", "J30:K36", "S", "J50", "a whole table moved"),
    Edit("m_table_part", "cut", "S", "J31:K32", "S", "J60", "part of a table moved"),
    Edit("m_array_part", "cut", "S", "L26", "S", "M26", "part of a legacy array moved"),
    Edit("m_array", "cut", "S", "L25:L27", "S", "M40", "a whole legacy array moved"),
    Edit("m_spill_part", "cut", "S", "F6", "S", "Z6", "a spill's cell moved"),
    Edit("m_spill", "cut", "S", "F5", "S", "Z5", "a dynamic array's anchor moved"),
    Edit("m_into_merge", "cut", "S", "B20", "S", "C13", "moved into part of a merge"),
    # sheets
    Edit("s_after", "copy_sheet", "S", "-", "S", "after", "S copied right after itself"),
    Edit("s_end", "copy_sheet", "T", "-", "E", "after", "T (reading S) copied to the end"),
    Edit("s_inside_3d", "copy_sheet", "U", "-", "T", "before", "a copy inside a 3-D span"),
    Edit("s_first", "copy_sheet", "S", "-", "S", "before", "S copied before itself"),
)

_CELL = re.compile(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)


def cells(path: Path, sheets: set[str]) -> list[tuple[str, str, str, str]]:
    """Every cell record of the sheets named: (``cell``, sheet, reference, ``s=|t=|value``)."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<sheet\b([^>]*)/>", book):
        a = _attrs(m.group(1))
        if a["name"] not in sheets:
            continue
        xml = parts[rels[a["id"]]].decode()
        for c in _CELL.finditer(xml):
            ca = _attrs(c.group(2))
            v = re.search(r"<v>(.*?)</v>", c.group(3) or "", re.S)
            inline = re.search(r"<is>.*?<t[^>]*>(.*?)</t>", c.group(3) or "", re.S)
            value = _unescape(v.group(1)) if v else (_unescape(inline.group(1)) if inline else "")
            key = f"s={ca.get('s', '0')}|t={ca.get('t', 'n')}|{value}"
            out.append(("cell", a["name"], c.group(1), key))
        for r in re.finditer(r"<row\b([^>]*)>", xml):
            ra = _attrs(r.group(1))
            if "ht" in ra or "s" in ra or "hidden" in ra:
                extra = ",".join(
                    f"{k}={ra[k]}" for k in ("ht", "customHeight", "s", "hidden") if k in ra
                )
                out.append(("row", a["name"], ra.get("r", "?"), extra))
    return out


def _written(edit: Edit, order: list[str]) -> set[str]:
    if edit.op == "copy_sheet":
        return {n for n in order if n not in structure.SHEETS}
    return {edit.sheet, edit.to_sheet}


def _run(only: list[str]) -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    edits = [e for e in EDITS if not only or e.id in only]
    unknown = set(only) - {e.id for e in EDITS}
    if unknown:
        sys.exit(f"unknown edits: {sorted(unknown)}")
    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    base = CONTAINER / f"xlrecalc_{NAME}_base.xlsx"
    base.unlink(missing_ok=True)
    structure.build(base)
    version = excel_version()
    body: list[str] = []
    try:
        for edit in edits:
            copy = CONTAINER / f"xlrecalc_{NAME}_{edit.id}.xlsx"
            copy.unlink(missing_ok=True)
            args = (edit.op, edit.sheet, edit.source, edit.to_sheet, edit.to)
            out = osascript("structure_copy.applescript", str(base), str(copy), *args)
            fields = out.split(chr(31))
            body.append("\t".join([edit.id, "result", "-", "-", " ".join(fields)]))
            print(edit.id, " ".join(fields), flush=True)
            if fields[0] == "saved":
                rows = structure.record(copy) + cells(copy, _written(edit, fields[1:]))
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in rows]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_copy_probe.py (base: capture/structure_probe.py's build;",
        "#   edits: EDITS; each made by capture/structure_copy.applescript on a fresh open of the",
        "#   base, then saved as a copy)",
        *(
            f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.source}\t{e.to_sheet}\t{e.to}\t{e.question}"
            for e in edits
        ),
        "# columns: edit, kind, where (sheet), key, value; kind result: saved and the sheets in",
        "#   order, or refused with Excel's error number and message; other kinds as",
        "#   structure_edits.tsv, and cell (s=style|t=type|value) and row on the sheets written",
    ]
    out_path = CAPTURES / f"{NAME}.tsv"
    if only:
        out_path = CAPTURES.parent.parent / "capture" / "build" / f"{NAME}_subset.tsv"
        out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {out_path}")


def _steps(edit: Edit) -> list[dict[str, object]]:
    """The job steps making ``edit`` (none for the unedited save)."""
    if edit.op == "none":
        return []
    if edit.op in ("copy", "cut"):
        source = edit.source  # whole rows as the job format takes them: their cells
        if re.fullmatch(r"\d+:\d+", source):
            first, last = source.split(":")
            source = f"A{first}:XFD{last}"
        return [
            {
                "op": f"{edit.op}_range",
                "range": f"{edit.sheet}!{source}",
                "destination": f"{edit.to_sheet}!{edit.to}",
            }
        ]
    if edit.op == "copy_sheet":
        return [{"op": "copy_sheet", "sheet": edit.sheet, edit.to: edit.to_sheet}]
    letter = "c" if edit.op == "copy_keys" else "x"
    goto = edit.to if edit.to_sheet == edit.sheet else f"{edit.to_sheet}!{edit.to}"
    return [
        {
            "op": "press_keys",
            "sheet": edit.sheet,
            "select": edit.source,
            "keys": [
                {"chord": ["ctrl", letter]},
                {"chord": ["ctrl", "g"]},
                goto,
                {"key": "enter"},
                {"chord": ["ctrl", "v"]},
                {"key": "escape"},
            ],
        }
    ]


def job(job_id: str, out: Path) -> Path:
    """Windows: each edit on its own copy of the base, then saved as a copy."""
    import json
    import shutil
    import tempfile

    from capture.job import REQUIRES

    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / "base.xlsx"
        structure.build(base)
        for edit in EDITS:
            file = f"{NAME}_{edit.id}.xlsx"
            shutil.copyfile(base, folder / "files" / file)
            steps: list[dict[str, object]] = [{"op": "open"}, *_steps(edit)]
            steps += [
                {"op": "save_as", "name": f"{edit.id}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            books.append({"file": file, "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlrecalc",
        "purpose": f"probe {NAME}: each copy, move or sheet copy made on a copy of one base, saved",
        "requires": REQUIRES,
        "limits": {"job_seconds": 3600, "step_seconds": 600},
        "audit": False,
        "workbooks": books,
    }
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def read(job_dir: Path, result: Path) -> Path:
    """Windows: ``tests/captures/windows/structure_copy.tsv`` and the job beside it."""
    import hashlib
    import json
    import shutil

    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    body: list[str] = []
    for edit, wb in zip(EDITS, outcome["workbooks"], strict=True):
        steps = wb["steps"]
        made = steps[1 : 1 + len(_steps(edit))]
        refused = next((s for s in made if s["status"] == "refused"), None)
        if refused is not None:
            error = refused.get("error", {})
            text = f"refused {error.get('number')} {error.get('description')}"
            body.append("\t".join([edit.id, "result", "-", "-", text]))
            continue
        if any(s["status"] != "ok" for s in steps[:-1]):
            sys.exit(f"{edit.id}: {[s['status'] for s in steps]}")
        saved = result / "artifacts" / f"{edit.id}.saved.xlsx"
        rows = structure.record(saved)
        order = next(r[3] for r in rows if r[0] == "sheets").split(",")
        body.append("\t".join([edit.id, "result", "-", "-", " ".join(["saved", *order])]))
        rows += cells(saved, _written(edit, order))
        body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in rows]
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/structure_copy_probe.py (job: each edit on a copy of the base)",
        f"# method: the job beside this file ({NAME}.job.json)",
        *(
            f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.source}\t{e.to_sheet}\t{e.to}\t{e.question}"
            for e in EDITS
        ),
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        f"# columns: as tests/captures/{NAME}.tsv",
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_copy_probe", __doc__)
    running = _cli.action(actions, "run", "Excel for Mac's capture")
    running.add_argument("only", nargs="*", metavar="EDIT")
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
        _run(args.only)
    elif args.action == "job":
        print(job(args.job_id, args.out))
    elif args.action == "read":
        print(read(args.job_dir, args.result))
    else:
        structure.build(args.out)


if __name__ == "__main__":
    main()
