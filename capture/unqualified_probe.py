"""Structured references without a table's name outside every table: capture ``unqualified``.

    uv run python -m capture.unqualified_probe run             # Excel for Mac
    uv run python -m capture.unqualified_probe job JOB OUT     # Windows: the job
    uv run python -m capture.unqualified_probe read JOB RESULT # Windows: the capture

Non-interactive. Excel never writes a structured reference without its table's name; another
program may. Workbooks (:data:`BOOKS`) with one table ``T`` (A1:B4, columns ``Amount`` and
``Name``), with two (``T`` and ``U`` on F1:G4, both with ``Amount``), and with none, each holding
in column D the formulas of :data:`FORMULAS` (file form, without a table's name; row 2 beside the
table's data rows, row 6 below them) and a control naming ``T``. Excel opens each workbook and
saves a copy, or refuses it as needing repair (with alerts off, the Mac's open fails with error
-50; the Windows job's ``open`` with ``repair: refuse`` is refused); each cell's formula and value
are read from the copy. Writes ``tests/captures/unqualified.tsv`` (Mac) and
``tests/captures/windows/unqualified.tsv``.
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

NAME = "unqualified"
BOOKS = ("one", "two", "none")
FORMULAS: dict[str, str] = {
    "D1": "SUM([Amount])",
    "D2": "[[#This Row],[Amount]]",
    "D3": "SUM(T[Amount])",
    "D4": "ROWS([#All])",
    "D5": "SUM([Amount],1)",
    "D6": "[[#This Row],[Amount]]",
    "D7": "COUNTA([Name])",
}
"""Column D of each workbook; D3 names ``T``, a control (``#REF!``-free only where ``T`` exists)."""
HEADER = "# columns: book, cell, status or formula (repr, '-' for none), type, value (Python repr)"


def build(path: Path, book: str) -> None:
    """A workbook: its tables, then column D's formulas."""
    import openpyxl
    from openpyxl.worksheet.table import Table

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "S"
    if book in ("one", "two"):
        ws["A1"], ws["B1"] = "Amount", "Name"
        for r, (a, n) in enumerate(((1.0, "x"), (2.0, "y"), (4.0, "z")), 2):
            ws[f"A{r}"], ws[f"B{r}"] = a, n
        ws.add_table(Table(displayName="T", ref="A1:B4"))
    if book == "two":
        ws["F1"], ws["G1"] = "Amount", "Name"
        for r, (a, n) in enumerate(((10.0, "p"), (20.0, "q"), (40.0, "r")), 2):
            ws[f"F{r}"], ws[f"G{r}"] = a, n
        ws.add_table(Table(displayName="U", ref="F1:G4"))
    for cell, formula in FORMULAS.items():
        ws[cell] = "=" + formula
    wb.save(path)


def rows(book: str, copy: Path | None) -> list[str]:
    """The workbook's status, then each formula cell's formula, type and value in the copy."""
    if copy is None:
        return ["\t".join([book, "-", "'refused'", "none", "None"])]
    from capture._file import Book

    out = ["\t".join([book, "-", "'opened'", "none", "None"])]
    with Book(copy) as b:
        found = {f"D{c.row}": c for c in b.cells("S") if c.column == 4}
    for cell in FORMULAS:
        c = found.get(cell)
        if c is None:
            out.append("\t".join([book, cell, "'-'", "none", "None"]))
            continue
        formula = repr(c.formula.text) if c.formula is not None else "'-'"
        out.append("\t".join([book, cell, formula, str(c.type), repr(c.value)]))
    return out


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import osascript_or_exit, preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    here = Path(__file__).resolve().parent
    lines: list[str] = []
    for book in BOOKS:
        src = CONTAINER / f"xlrecalc_{NAME}_{book}.xlsx"
        opened = CONTAINER / f"xlrecalc_{NAME}_{book}_open.xlsx"
        try:
            build(src, book)
            result = osascript_or_exit(
                str(here / "save_copy.applescript"), str(src), str(opened), seconds=90
            )
            refused = result.returncode != 0 and "-50" in result.stderr
            if result.returncode and not refused:
                sys.exit(f"Excel did not open {book}: {result.stderr.strip()}")
            lines += rows(book, None if refused else opened)
        finally:
            src.unlink(missing_ok=True)
            opened.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {excel_version()} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/unqualified_probe.py",
        "# method: each workbook opened (alerts off: a file needing repair fails with -50) and a",
        "#   copy saved; each formula cell read from the copy",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text("\n".join([*header, *lines]) + "\n", encoding="utf-8")


# Excel for Windows ---------------------------------------------------------------------------


def job(job_id: str, out: Path) -> Path:
    """Each workbook opened (refused if it needs repair) and saved as a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files: dict[str, Path] = {}
        workbooks: list[dict[str, object]] = []
        for book in BOOKS:
            name = f"{NAME}_{book}.xlsx"
            files[name] = Path(tmp) / name
            build(files[name], book)
            steps = [
                {"op": "open", "repair": "refuse"},
                {"op": "save_as", "name": f"{NAME}_{book}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each workbook opened and saved", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/unqualified.tsv`` and its manifest."""
    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines: list[str] = []
    for book, workbook in zip(BOOKS, outcome["workbooks"], strict=True):
        copy = result / "artifacts" / f"{NAME}_{book}.saved.xlsx"
        opened = workbook["steps"][0].get("status") == "ok" and copy.exists()
        lines += rows(book, copy if opened else None)
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        f"# suite: {NAME}",
        "# generator: capture/unqualified_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each workbook (refused if it",
        "#   needs repair) and saves a copy; each formula cell read from the copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*out, *lines]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.unqualified_probe", __doc__)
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
