"""What Excel does with Set precision as displayed (``fullPrecision="0"``): capture ``precision``.

    uv run python -m capture.precision_probe run             # Excel for Mac
    uv run python -m capture.precision_probe job JOB OUT     # Windows: the job
    uv run python -m capture.precision_probe read JOB RESULT # Windows: the capture

Non-interactive. Two workbooks, ``on`` (``<calcPr fullPrecision="0">``) and ``off`` (the control),
each a sheet ``p`` whose row k holds, in A, a constant under a number format (:data:`ROWS`), and
formulas: B ``=Ak`` in General (what a formula reads), C ``=Ak`` in A's format (whether a result is
rounded), D ``=Ak*1000`` in General, E ``=1/3`` in A's format, F ``=Ek*3`` in General (whether a
reader sees E rounded). openpyxl writes the formulas without cached values, so Excel computes
them on opening. Excel opens each workbook and saves a copy (``open``), and opens it again, enters
1.23456 into A1 (whose format is ``0.00``) and saves a copy (``edit``). Each cell's value is read
from the copy's XML: the double the file stores. Writes ``tests/captures/precision.tsv`` (Mac) and
``tests/captures/windows/precision.tsv``.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import shutil
import sys
import tempfile
from pathlib import Path

from capture import _cli

ROWS: tuple[tuple[float, str], ...] = (
    (1.23456, "0.00"),
    (2.5, "0"),
    (-2.5, "0"),
    (1 / 3, "0.000"),
    (1.005, "0.00"),
    (1234.5678, "#,##0.0"),
    (0.125, "0%"),
    (12345.678912, "General"),
    (44000.75, "m/d/yyyy"),
    (44000.7512345, "h:mm"),
    (1234567.0, "0,"),
    (0.3, "# ?/?"),
    (1.23456, "0.00E+00"),
    (3.14159, "0.00;(0.00)"),
    (-3.14159, "0.00;(0.00)"),
    (1.23456, '"x"0.0'),
    (1.23456, "@"),
    (123.456, "[Red]0.0"),
    (0.0, '0;-0;"zero"'),
    (100.004, "[>100]0.00"),
    (1.23456, "?/100"),
    (1.0123456, "[h]:mm"),
)
"""Column A, row by row: a constant and its number format."""
COLUMNS = "ABCDEF"
BOOKS = ("on", "off")
VARIANTS = ("open", "edit")
EDIT = ("A1", 1.23456)
HEADER = "# columns: book, variant, cell, number format, type, value (Python repr)"


def build(path: Path, precise: bool) -> None:
    """One workbook: ``precise`` False sets ``fullPrecision="0"``."""
    import openpyxl
    from openpyxl.workbook.properties import CalcProperties

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "p"
    for k, (value, fmt) in enumerate(ROWS, 1):
        cells = {
            "A": (value, fmt),
            "B": (f"=A{k}", "General"),
            "C": (f"=A{k}", fmt),
            "D": (f"=A{k}*1000", "General"),
            "E": ("=1/3", fmt),
            "F": (f"=E{k}*3", "General"),
        }
        for col, (v, f) in cells.items():
            ws[f"{col}{k}"] = v
            ws[f"{col}{k}"].number_format = f
    wb.calculation = CalcProperties(fullCalcOnLoad=True, fullPrecision=precise)
    wb.save(path)
    _exact(path)


def _exact(path: Path) -> None:
    """The constants' text as ``repr`` (openpyxl may round them)."""
    import re
    import zipfile

    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == "xl/worksheets/sheet1.xml":
                text = data.decode()
                for k, (value, _) in enumerate(ROWS, 1):
                    text, n = re.subn(
                        rf'(<c r="A{k}"[^>]*><v>)[^<]*(</v>)', rf"\g<1>{value!r}\g<2>", text
                    )
                    assert n == 1, k
                data = text.encode()
            z.writestr(info, data)


def rows(book: str, variant: str, copy: Path) -> list[str]:
    """One line per cell of the copy's sheet ``p``: its format, type and stored value."""
    from capture._file import Book

    with Book(copy) as b:
        found = {(c.row, c.column): c for c in b.cells("p")}
    out = []
    for k, (_, fmt) in enumerate(ROWS, 1):
        for j, col in enumerate(COLUMNS, 1):
            c = found.get((k, j))
            f = fmt if col in "ACE" else "General"
            kind, value = (c.type, c.value) if c is not None else ("none", None)
            out.append("\t".join([book, variant, f"{col}{k}", f, str(kind), repr(value)]))
    return out


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    made: list[Path] = []
    try:
        for book in BOOKS:
            src = CONTAINER / f"xlrecalc_precision_{book}.xlsx"
            made.append(src)
            build(src, precise=book == "off")
            opened = CONTAINER / f"xlrecalc_precision_{book}_open.xlsx"
            edited = CONTAINER / f"xlrecalc_precision_{book}_edit.xlsx"
            made += [opened, edited]
            osascript("save_copy.applescript", str(src), str(opened))
            lines += rows(book, "open", opened)
            osascript("edit_save_copy.applescript", str(src), str(edited), f"p!{EDIT[0]}",
                      repr(EDIT[1]))  # fmt: skip
            lines += rows(book, "edit", edited)
    finally:
        for p in made:
            p.unlink(missing_ok=True)
    header = [
        "# suite: precision",
        f"# excel: {excel_version()} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/precision_probe.py",
        "# method: each workbook opened and a copy saved (open); opened, 1.23456 entered into A1,",
        "#   a copy saved (edit); every cell's stored value read from the copy's XML",
        HEADER,
    ]
    (CAPTURES / "precision.tsv").write_text("\n".join([*header, *lines]) + "\n", encoding="utf-8")


# Excel for Windows ---------------------------------------------------------------------------


def job(job_id: str, out: Path) -> Path:
    """Each workbook opened and saved as ``open``; opened, A1 entered, saved as ``edit``."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, books = {}, []
        for book in BOOKS:
            path = Path(tmp) / f"precision_{book}.xlsx"
            build(path, precise=book == "off")
            files[path.name] = path
            steps = [
                {"op": "open"},
                {"op": "save_as", "name": f"precision_{book}_open.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            books.append({"file": path.name, "steps": steps})
            steps = [
                {"op": "open"},
                {"op": "write", "range": f"p!{EDIT[0]}", "values": [[EDIT[1]]]},
                {"op": "save_as", "name": f"precision_{book}_edit.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            books.append({"file": path.name, "steps": steps})
        manifest = _manifest(job_id, "probe precision: opened and saved, edited and saved", books)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/precision.tsv`` and its manifest."""
    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = []
    for book in BOOKS:
        for variant in VARIANTS:
            lines += rows(book, variant, result / "artifacts" / f"precision_{book}_{variant}.xlsx")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        "# suite: precision",
        "# generator: capture/precision_probe.py",
        "# method: the job beside this file (precision.job.json) opens each workbook and saves a",
        "#   copy, then opens it, enters 1.23456 into A1 and saves a copy; values from each copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / "precision.tsv"
    path.write_text("\n".join([*out, *lines]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / "precision.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.precision_probe", __doc__)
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
