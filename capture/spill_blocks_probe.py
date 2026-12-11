"""Where a dynamic array spills over merged cells and into a table: ``spill_blocks``.

    uv run python -m capture.spill_blocks_probe run             # Excel for Mac
    uv run python -m capture.spill_blocks_probe job JOB OUT     # Windows: the job
    uv run python -m capture.spill_blocks_probe read JOB RESULT # Windows: the capture

Non-interactive. On sheet ``probe``, each case of ``CASES`` is a dynamic-array formula (the marker
as Excel saves it, ``capture/array_probe.py``) beside empty merged cells, inside a table or beside
one: spills whose range meets a merge, covers a merge or leaves it alone; a formula in a merged
cell; a formula in a table's data rows giving several values and one; spills into a table's data
rows and its totals row from outside, and spills beside a table. The tables: ``Tb`` at A20:C24 (its
column ``Z`` empty) and ``Tc`` at F20:H25 with a totals row (its columns ``F1`` and ``G1`` empty).
Excel opens the workbook, calculates and saves a copy; every cell of the copy is recorded, as in
``capture/array_ref_probe.py``. Writes ``tests/captures/spill_blocks.tsv``.
"""

from __future__ import annotations

import datetime as dt
import subprocess
import sys
from pathlib import Path

from capture import _cli
from capture.array_probe import add_dynamic
from capture.edition import edition_line
from capture.pipeline import CAPTURES, CONTAINER, excel_version

HERE = Path(__file__).resolve().parent
NAME = "spill_blocks"
SEQ = "_xlfn.SEQUENCE"

MERGES = ["A2:B2", "C3:D3", "I1:J1", "M1:N3", "P1:Q1", "S1:S2", "U5:V5"]
"""Empty merged cells beside the formulas of ``CASES``."""

CASES: list[tuple[str, str, str]] = [
    ("A1", f"{SEQ}(3)", "a spill whose second cell is a merge's first"),
    ("D1", f"{SEQ}(3)", "a spill whose third cell is inside a merge, not its first"),
    ("G1", f"{SEQ}(1,3)", "a spill whose last cell is a merge's first"),
    ("L1", f"{SEQ}(3)", "a spill beside a merge, not meeting it"),
    ("P1", f"{SEQ}(3)", "a formula in a merge's first cell, spilling down out of it"),
    ("S1", f"{SEQ}(3)", "a formula in a merge's first cell, spilling through the merge"),
    ("U4", f"{SEQ}(1)", "a single value above a merge"),
    ("U8", f"{SEQ}(2,2)", "a block spill clear of every merge"),
    ("C21", f"{SEQ}(2)", "a formula in a table's data rows giving two values"),
    ("C23", f"{SEQ}(1)", "a formula in a table's data rows giving one value"),
    ("E22", f"{SEQ}(1,3)", "a spill from outside into a table's empty data cells"),
    ("E25", f"{SEQ}(1,3)", "a spill from outside into a table's empty totals cells"),
    ("F27", f"{SEQ}(2)", "a spill just below a table's totals row"),
    ("J21", f"{SEQ}(2)", "a spill just right of a table"),
    ("C25", f"{SEQ}(2)", "a spill just below a table without totals, under its last column"),
]


def build(path: Path) -> None:
    """The workbook (openpyxl's, the dynamic arrays added to its XML)."""
    import openpyxl
    from openpyxl.worksheet.table import Table, TableColumn

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "probe"
    for area in MERGES:
        ws.merge_cells(area)
    ws.append([])
    for r, (x, y) in enumerate([("X", "Y"), (1, 10), (2, 20), (3, 30), (4, 40)], 20):
        ws.cell(r, 1, x)
        ws.cell(r, 2, y)
    ws.cell(20, 3, "Z")
    tb = Table(displayName="Tb", ref="A20:C24")
    ws.add_table(tb)
    for r, h in enumerate(["H", 1, 2, 3, 4], 20):
        ws.cell(r, 6, "F1" if r == 20 else None)
        ws.cell(r, 7, "G1" if r == 20 else None)
        ws.cell(r, 8, h)
    ws.cell(25, 8, "=SUBTOTAL(109,Tc[H])")
    tc = Table(displayName="Tc", ref="F20:H25", totalsRowCount=1)
    tc._initialise_columns()
    tc.tableColumns = [
        TableColumn(id=1, name="F1"),
        TableColumn(id=2, name="G1"),
        TableColumn(id=3, name="H", totalsRowFunction="sum"),
    ]
    ws.add_table(tc)
    dynamic = []
    for where, formula, _ in CASES:
        ws[where] = "=0"  # a placeholder cell, replaced by add_dynamic
        dynamic.append(("dynamic", where, formula))
    wb.save(path)
    add_dynamic(path, dynamic)


def _inputs() -> list[str]:
    out = ["\t".join(["merge", area]) for area in MERGES]
    out += ["\t".join(["input", "dynamic", where, repr(f), why]) for where, f, why in CASES]
    return out


def _body(copy: Path) -> list[str]:
    from capture.array_ref_probe import rows  # it builds its own workbook with openpyxl

    return _inputs() + [r for r in rows(copy) if r.startswith("cell")]


_HEADER = [
    "# merge rows: merge, its cells (empty); input rows: input, kind, anchor, formula (file form),",
    "#   the question",
    "# cell rows: cell, address, type, value (repr), formula (repr), f_t, f_ref, cm, vm",
]


def _run() -> None:
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / f"xlrecalc_{NAME}.xlsx"
    copy = CONTAINER / f"xlrecalc_{NAME}_saved.xlsx"
    for p in (src, copy):
        p.unlink(missing_ok=True)
    build(src)
    version = excel_version()
    result = subprocess.run(
        ["osascript", str(HERE / "save_copy.applescript"), str(src), str(copy)],
        capture_output=True,
        text=True,
    )
    if result.returncode:
        sys.exit(f"Excel did not open the workbook: {result.stderr.strip()}")
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        f"# generator: capture/{NAME}_probe.py",
        "# method: dynamic-array formulas beside merged cells and tables; Excel calculates and",
        "#   saves a copy; every cell of the copy is recorded",
        *_HEADER,
    ]
    body = _body(copy)
    (CAPTURES / f"{NAME}.tsv").write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {NAME}.tsv")
    for p in (src, copy):
        p.unlink(missing_ok=True)


FILE = f"{NAME}.xlsx"
SAVED = f"{NAME}.saved.xlsx"


def job(job_id: str, out: Path) -> Path:
    """The workbook opened, calculated and saved as a copy."""
    import tempfile

    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / FILE
        build(path)
        steps = [
            {"op": "open"},
            {"op": "calculate", "kind": "full"},
            {"op": "save_as", "name": SAVED, "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks: list[dict[str, object]] = [{"file": FILE, "steps": steps}]
        manifest = _manifest(job_id, f"probe {NAME}: opened, calculated, saved", workbooks)
        return _write_job(out / job_id, manifest, {FILE: path})


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/spill_blocks.tsv`` and its manifest."""
    import hashlib
    import json
    import shutil

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        f"# suite: {NAME}",
        f"# generator: capture/{NAME}_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens the workbook,",
        "#   calculates and saves a copy; every cell of the copy is recorded",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        *_HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    body = _body(result / "artifacts" / SAVED)
    path.write_text("\n".join([*out, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``run`` drives Excel for Mac)."""
    parser, actions = _cli.command(f"capture.{NAME}_probe", __doc__)
    _cli.action(actions, "run", "Excel for Mac's capture")
    jobbing = _cli.action(actions, "job", "write the Windows job")
    jobbing.add_argument("job", metavar="JOB")
    jobbing.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "read the Windows job's result into the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "run":
        _run()
    elif args.action == "job":
        print(job(args.job, args.out))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
