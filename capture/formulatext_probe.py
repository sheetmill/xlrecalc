"""FORMULATEXT's ``@`` with names, tables, branches and groups: capture ``formulatext_names``.

    uv run python -m capture.formulatext_probe run             # Excel for Mac
    uv run python -m capture.formulatext_probe job JOB OUT     # Windows: the job
    uv run python -m capture.formulatext_probe read JOB RESULT # Windows: the capture

Non-interactive. One workbook, sheet ``s``: defined names (:data:`NAMES`) over HB1:HB3 and
constants, a table ``T`` on HE1:HF4 (columns ``A`` and ``B``), and each legacy formula of
:data:`FORMULAS` in column A, beside ``FORMULATEXT`` of it in column B. The first three sit in rows
2 to 4, beside the table's rows; the rest from row 10, beside none. The suite ``formulatext_at``
settles the forms a capture of plain references decides; these are the ones it leaves: a name, a
structured reference, an ``IF`` branch, a parenthesized range, a union, ``CELL`` of one cell, an
array of ``XLOOKUP`` lookup values, ``TRIMRANGE``, ``REGEXEXTRACT`` and a ``LAMBDA`` called in
place.
openpyxl writes the formulas without cached values or dynamic-array marks, so Excel computes them
on opening as legacy formulas; Excel opens the workbook and saves a copy, and each ``FORMULATEXT``
value is read from the copy's XML. Writes ``tests/captures/formulatext_names.tsv`` (Mac) and
``tests/captures/windows/formulatext_names.tsv``.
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

NAME = "formulatext_names"
FILE = f"{NAME}.xlsx"
SAVED = f"{NAME}.saved.xlsx"
NAMES = {
    "One": "s!$HB$1",
    "Many": "s!$HB$1:$HB$3",
    "Const": "{1,2,3}",
    "Num": "5",
    "Twice": "s!$HB$1:$HB$3*2",
    "Dyn": "OFFSET(s!$HB$1,0,0,3)",
}
"""Defined names: one cell, three cells, an array constant, a number, a formula, a moving range."""
BESIDE_TABLE = ("T[A]", "T[A]+1", "LEN(T[B])")
"""Formulas in rows 2 to 4, beside the table's rows."""
FORMULAS: list[str] = [
    *BESIDE_TABLE,
    "One", "Many", "Many+1", "SUM(Many)", "LEN(Many)", "Const", "Const+1", "Num", "Twice",
    "SUM(Twice)", "Dyn", "SUM(Dyn)", "INDEX(Many,2)", "ROWS(Many)", "Many=1",
    "T[A]", "T[A]+1", "SUM(T[A])", "LEN(T[A])", "T[[#Headers],[A]]", "T[#Headers]", "T[]",
    "T[[A]:[B]]", "INDEX(T[A],1)", "T[[#This Row],[A]]",
    "IF(HB1>0,HB1:HB3,0)", "IF(HB1>0,HB1:HB3)", "IF(HB1>0,HB1,HC1:HC3)",
    "SUM(IF(HB1>0,HB1:HB3,0))", "IF(HB1:HB3>1,1,0)", "IFNA(HB1:HB3,0)",
    "IF(HB1>0,SUM(HB1:HB3),0)", "IF(HB1>0,INDEX(HB1:HB3,0),0)",
    "(HB1:HB3)", "(HB1:HB3)+1", "SUM((HB1:HB3))", "(HB1)",
    "(HB1,HC1)", "(HB1:HB2,HC1)+1",
    'CELL("row",HB1)', 'CELL("row")', 'CELL("contents",HB1)',
    "_xlfn.XLOOKUP(HB1:HB2,HB1:HB3,HC1:HC3)",
    "_xlfn.TRIMRANGE(HB1:HB3)",
    '_xlfn.REGEXEXTRACT("a1b2","\\d")', '_xlfn.REGEXEXTRACT("a1b2","\\d",1)',
    '_xlfn.REGEXEXTRACT(HD1:HD2,"\\d")',
    "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(HB1)", "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(HB1:HB3)",
]  # fmt: skip
"""The legacy formulas, in the file's form."""
FIRST = 10
"""The row of the first formula not beside the table."""
HEADER = "# columns: number, formula (file form, repr), type, FORMULATEXT's value (Python repr)"


def row_of(k: int) -> int:
    """The sheet row of formula ``k`` (from 1)."""
    return k + 1 if k <= len(BESIDE_TABLE) else FIRST + k - len(BESIDE_TABLE) - 1


def build(path: Path) -> None:
    """The workbook: data, names, the table, each formula and FORMULATEXT of it."""
    import openpyxl
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.table import Table

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "s"
    for r, (b, c) in enumerate(((1.0, 10.0), (2.0, 20.0), (3.0, 30.0)), 1):
        ws[f"HB{r}"], ws[f"HC{r}"] = b, c
    ws["HD1"], ws["HD2"] = "a1", "b2"
    ws["HE1"], ws["HF1"] = "A", "B"
    for r, (a, b) in enumerate(((1.0, "x"), (2.0, "yy"), (3.0, "zzz")), 2):
        ws[f"HE{r}"], ws[f"HF{r}"] = a, b
    ws.add_table(Table(displayName="T", ref="HE1:HF4"))
    for name, text in NAMES.items():
        wb.defined_names[name] = DefinedName(name, attr_text=text)
    for k, formula in enumerate(FORMULAS, 1):
        r = row_of(k)
        ws[f"A{r}"] = "=" + formula
        ws[f"B{r}"] = f"=_xlfn.FORMULATEXT(A{r})"
    wb.save(path)


def rows(copy: Path) -> list[str]:
    """One line per formula: its number, formula, and FORMULATEXT's type and value in the copy."""
    from capture._file import Book

    with Book(copy) as book:
        cells = {c.row: c for c in book.cells("s") if c.column == 2}
    lines = []
    for k, formula in enumerate(FORMULAS, 1):
        c = cells.get(row_of(k))
        value = c.value if c else None
        lines.append("\t".join([str(k), repr(formula), c.type if c else "none", repr(value)]))
    return lines


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / f"xlrecalc_{NAME}.xlsx"
    opened = CONTAINER / f"xlrecalc_{NAME}_open.xlsx"
    try:
        build(src)
        osascript("save_copy.applescript", str(src), str(opened))
        lines = rows(opened)
    finally:
        src.unlink(missing_ok=True)
        opened.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {excel_version()} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/formulatext_probe.py",
        "# method: the workbook opened and a copy saved; every FORMULATEXT value read from the",
        "#   copy",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text("\n".join([*header, *lines]) + "\n", encoding="utf-8")


# Excel for Windows ---------------------------------------------------------------------------


def job(job_id: str, out: Path) -> Path:
    """The workbook opened and saved as a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / FILE
        build(path)
        steps = [
            {"op": "open"},
            {"op": "save_as", "name": SAVED, "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks: list[dict[str, object]] = [{"file": FILE, "steps": steps}]
        manifest = _manifest(job_id, f"probe {NAME}: opened and saved", workbooks)
        return _write_job(out / job_id, manifest, {FILE: path})


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/formulatext_names.tsv`` and its manifest."""
    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = rows(result / "artifacts" / SAVED)
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        f"# suite: {NAME}",
        "# generator: capture/formulatext_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens the workbook and saves a",
        "#   copy; every FORMULATEXT value read from the copy",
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
    parser, actions = _cli.command("capture.formulatext_probe", __doc__)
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
