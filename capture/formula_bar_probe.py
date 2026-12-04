"""The formula bar's captures on Excel for Windows: the same formulas, set through ``Formula2``.

    uv run python -m capture.formula_bar_probe cases SUITE    # count the formulas
    uv run python -m capture.formula_bar_probe job SUITE DIR  # write a job folder under DIR
    uv run python -m capture.formula_bar_probe read SUITE JOB RESULT
    uv run python -m capture.formula_bar_probe mac-counts   # drive Excel for Mac: the counts files
    uv run python -m capture.formula_bar_probe read-counts JOB RESULT

``SUITE`` is ``formula_bar`` or ``formula_bar_ranges``, or ``counts`` for ``job`` alone. The
formulas are the ``typed`` column of the Mac's capture of the same name, in its order, so both
platforms see the same accepted and refused sets. The job opens the workbook
``capture/formula_forms.py`` builds (its sheets, names and table, every formula cell holding a
placeholder), sets each formula on its cell with the job format's ``set_text`` (the object
model's ``Range.Formula2``, as Excel 365 takes a typed formula: not typing, no clipboard), and
saves a copy. ``read`` writes ``tests/captures/windows/SUITE.tsv`` and its manifest: per formula
the ``<f>`` text of the copy, or ``REJECTED`` when Excel refused the text (the step's cell
``refused``), and the cell's dynamic-array mark (``cm``), since ``Formula2`` stores a formula
that may give an array in the dynamic form. AppleScript sets at most 255 characters of a
formula, so the Mac's longer rows are no evidence; here every row is set whole. A text the job
format refuses (one holding a URL or a path, ``NOT_SENT``) is not sent and reads ``NOT_SENT``.

``counts`` writes a job that opens files holding calls the formula bar refuses for their
argument count but which another program may write (``IF(1)``, ``ACCRINTM`` with three
arguments) or which the formula bar takes with fewer arguments than the function's evaluation
registry (``BYCOL``, ``BYROW`` with one), each in a file of its own between two control files,
and saves a copy of each that opens: whether Excel opens, refuses or computes each, and to what.
``mac-counts`` does the same in Excel for Mac (``save_copy.applescript``: a file Excel would
repair fails to open with error -50 while alerts are off) and writes
``tests/captures/argument_counts.tsv``; ``read-counts`` writes its Windows twin from the job's
result.
"""

from __future__ import annotations

import ast
import datetime as dt
import hashlib
import json
import shutil
import sys
import tempfile
from pathlib import Path

from capture.formula_bar import PLACEHOLDER

HERE = Path(__file__).resolve().parent
CAPTURES = HERE.parent / "tests" / "captures"
SUITES = ("formula_bar", "formula_bar_ranges")
# Not sent: the job format refuses a text holding a URL or a path. Its row reads NOT_SENT.
NOT_SENT = frozenset({'=HYPERLINK("https://example.com","x")'})
# The files of the counts job: a formula in E1 over A1 = 1, A2 = 0 and B1:C2 = 1, 2; 3, 4, as
# another program writes it (no cached value, no dynamic-array mark). ``control`` files open.
COUNT_FILES = {
    "control_first": "1+1",
    "if_true": "IF(A1)",
    "if_false": "IF(A2)",
    "if_two": "IF(A1,5)",
    "accrintm_three": "ACCRINTM(DATE(2020,1,1),DATE(2020,7,1),0.05)",
    "accrintm_four": "ACCRINTM(DATE(2020,1,1),DATE(2020,7,1),0.05,1000)",
    "bycol_one": "_xlfn.BYCOL(B1:C2)",
    "byrow_one": "_xlfn.BYROW(B1:C2)",
    "bycol_two": "_xlfn.BYCOL(B1:C2,_xlfn.LAMBDA(_xlpm.c,SUM(_xlpm.c)))",
    "control_last": "2+2",
}


def cases(suite: str) -> list[tuple[str, str]]:
    """The Mac capture's (tag, typed) rows, in its order."""
    out = []
    for line in (CAPTURES / f"{suite}.tsv").read_text(encoding="utf-8").splitlines():
        if line and not line.startswith("#"):
            tag, typed, _file = line.split("\t")
            out.append((tag, ast.literal_eval(typed)))
    return out


def _cell(k: int) -> str:
    from capture.formula_forms import COLUMN

    return f"Sheet1!{chr(ord('A') + COLUMN - 1)}{2 * k + 1}"


def job(suite: str, out: Path) -> Path:
    """The job folder ``out/<job_id>``."""
    from capture.errors_trusted_probe import _manifest, _write_job

    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    job_id = f"xlrecalc-{stamp}-{suite.replace('_', '-')}"
    with tempfile.TemporaryDirectory() as tmp:
        if suite == "counts":
            return _counts_job(job_id, out, Path(tmp))
        from capture.formula_forms import build

        rows = cases(suite)
        name = f"{suite}.xlsx"
        build(Path(tmp) / name, [PLACEHOLDER] * len(rows))
        steps: list[dict[str, object]] = [{"op": "open"}]
        steps += [
            {"op": "set_text", "id": f"r{k}", "range": _cell(k), "text": [[typed]]}
            for k, (_tag, typed) in enumerate(rows)
            if typed not in NOT_SENT
        ]
        steps += [
            {"op": "save_as", "name": f"{suite}.saved.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        purpose = f"probe {suite}: each formula of the Mac capture set through Formula2, saved"
        manifest = _manifest(job_id, purpose, [{"file": name, "steps": steps}])
        return _write_job(out / job_id, manifest, {name: Path(tmp) / name})


def _count_book(path: Path, formula: str) -> None:
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws["A1"], ws["A2"] = 1, 0
    ws["B1"], ws["C1"], ws["B2"], ws["C2"] = 1, 2, 3, 4
    ws["E1"] = "=" + formula
    wb.save(path)


COUNTS_COLUMNS = (
    "# columns: key, formula (the file's text), opened (False when Excel refused the file), "
    "E1's value, its type (Python repr)"
)


def _count_row(key: str, copy: Path | None) -> str:
    from capture._file import Book

    if copy is None:
        return "\t".join([key, repr(COUNT_FILES[key]), repr(False), repr(None), repr(None)])
    with Book(copy) as book:
        cell = next(c for c in book.cells(0) if (c.row, c.column) == (1, 5))
    return "\t".join([key, repr(COUNT_FILES[key]), repr(True), repr(cell.value), repr(cell.type)])


def mac_counts() -> Path:
    """Excel for Mac opens each counts file and saves a copy: ``argument_counts.tsv``."""
    import subprocess

    from capture.edition import edition_line
    from capture.formula_forms import CONTAINER, excel_version

    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    version = excel_version()
    for key, formula in COUNT_FILES.items():
        src = CONTAINER / f"xlrecalc_counts_{key}.xlsx"
        copy = CONTAINER / f"xlrecalc_counts_{key}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        _count_book(src, formula)
        result = subprocess.run(
            ["osascript", str(HERE / "save_copy.applescript"), str(src), str(copy)],
            capture_output=True,
            text=True,
        )
        if result.returncode and "(-50)" not in result.stderr:
            sys.exit(f"{key}: {result.stderr.strip()}")
        lines.append(_count_row(key, None if result.returncode else copy))
        for p in (src, copy):
            p.unlink(missing_ok=True)
    out = [
        "# suite: argument_counts",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/formula_bar_probe.py (COUNT_FILES, one file each, openpyxl's)",
        "# method: Excel opens each file and saves a copy (save_copy.applescript); a file Excel",
        "#   would repair fails to open with error -50 while alerts are off; E1 read from the copy",
        COUNTS_COLUMNS,
    ]
    path = CAPTURES / "argument_counts.tsv"
    path.write_text("\n".join([*out, *lines]) + "\n", encoding="utf-8")
    return path


def read_counts(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/argument_counts.tsv`` and its manifest, from the counts job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = []
    for key, book in zip(COUNT_FILES, outcome["workbooks"], strict=True):
        if book["status"] not in ("ok", "refused"):
            sys.exit(f"{key}: the workbook ended {book['status']!r}")
        opened = book["status"] == "ok"
        lines.append(
            _count_row(key, result / "artifacts" / f"counts_{key}.saved.xlsx" if opened else None)
        )
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        "# suite: argument_counts",
        "# generator: capture/formula_bar_probe.py (COUNT_FILES, one file each, openpyxl's)",
        "# method: the job beside this file (argument_counts.job.json) opens each file and saves",
        "#   a copy; a file Excel would repair is refused at open (its workbook's status); E1",
        "#   read from the copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        COUNTS_COLUMNS,
    ]
    path = CAPTURES / "windows" / "argument_counts.tsv"
    path.write_text("\n".join([*out, *lines]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / "argument_counts.job.json")
    return path


def _counts_job(job_id: str, out: Path, tmp: Path) -> Path:
    from capture.errors_trusted_probe import _manifest, _write_job

    files, workbooks = {}, []
    for key, formula in COUNT_FILES.items():
        path = tmp / f"counts_{key}.xlsx"
        _count_book(path, formula)
        files[path.name] = path
        steps = [
            {"op": "open"},
            {"op": "save_as", "name": f"counts_{key}.saved.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        workbooks.append({"file": path.name, "steps": steps})
    purpose = "probe counts: files holding calls with argument counts the formula bar refuses"
    return _write_job(out / job_id, _manifest(job_id, purpose, workbooks), files)


def read(suite: str, job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/SUITE.tsv`` and its manifest."""
    from capture._file import Book

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    steps = {s.get("id"): s for s in outcome["workbooks"][0]["steps"]}
    with Book(result / "artifacts" / f"{suite}.saved.xlsx") as book:
        cells = {(c.row, c.column): c for c in book.cells("Sheet1") if c.formula is not None}
    from capture.formula_forms import COLUMN

    lines = []
    for k, (tag, typed) in enumerate(cases(suite)):
        if typed in NOT_SENT:
            lines.append("\t".join([tag, repr(typed), repr("NOT_SENT"), repr(None)]))
            continue
        step = steps[f"r{k}"]
        if step.get("status") != "ok":
            sys.exit(f"row {k}: the step ended {step.get('status')!r}")
        cell = cells.get((2 * k + 1, COLUMN))
        refused = step["result"]["cells"][0][0]["status"] == "refused"
        text = None if cell is None or cell.formula is None else cell.formula.text
        if refused or text == PLACEHOLDER:
            stored, cm = "REJECTED", None
        else:
            stored, cm = text, None if cell is None else cell.cm
        lines.append("\t".join([tag, repr(typed), repr(stored), repr(cm)]))
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        f"# suite: {suite}",
        "# generator: capture/formula_bar_probe.py (the typed column of the Mac's capture)",
        f"# method: the job beside this file ({suite}.job.json) sets each formula on its cell",
        "#   through Range.Formula2 and saves a copy; file is the <f> text of the copy, REJECTED",
        "#   when Excel refused the text, NOT_SENT for a text the job format refuses (a URL);",
        "#   cm is the cell's dynamic-array mark",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "# columns: tag, typed, file, cm (Python repr)",
    ]
    path = CAPTURES / "windows" / f"{suite}.tsv"
    path.write_text("\n".join([*out, *lines]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{suite}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    from capture import _cli

    parser, actions = _cli.command("capture.formula_bar_probe", __doc__)
    p = _cli.action(actions, "cases", "count the formulas, touching nothing")
    p.add_argument("suite", choices=SUITES)
    p = _cli.action(actions, "job", "write a job folder under OUT")
    p.add_argument("suite", choices=(*SUITES, "counts"))
    p.add_argument("out", type=Path)
    p = _cli.action(actions, "read", "write the twin and its manifest from a job's result")
    p.add_argument("suite", choices=SUITES)
    p.add_argument("job", type=Path)
    p.add_argument("result", type=Path)
    _cli.action(actions, "mac-counts", "drive Excel for Mac: open each counts file, save a copy")
    p = _cli.action(actions, "read-counts", "write the counts twin from the job's result")
    p.add_argument("job", type=Path)
    p.add_argument("result", type=Path)
    args = parser.parse_args(argv)
    if args.action == "mac-counts":
        print(mac_counts())
    elif args.action == "read-counts":
        print(read_counts(args.job, args.result))
    elif args.action == "cases":
        print(f"{len(cases(args.suite))} formulas")
    elif args.action == "job":
        print(job(args.suite, args.out))
    else:
        print(read(args.suite, args.job, args.result))


if __name__ == "__main__":
    main()
