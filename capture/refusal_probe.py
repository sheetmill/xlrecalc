"""Which formulas make Excel refuse a file, each alone in its own workbook.

    uv run python -m capture.refusal_probe opens FORMULA [FORMULA ...]
    uv run python -m capture.refusal_probe suite NAME
    uv run python -m capture.refusal_probe reference_args
    uv run python -m capture.refusal_probe windows-jobs OUT       # reference_args, for Windows
    uv run python -m capture.refusal_probe windows-read JOBS RESULTS

Non-interactive. Each formula (file form, no ``=``) is written as a dynamic-array formula at B1
of a workbook holding the data of ``capture/dynamic_suites.py``; Excel opens it and saves a copy
(``save_copy.applescript``). With alerts off, a file Excel would offer to repair fails to open
with error -50, so a formula that does is one Excel refuses. ``suite`` tries every case of a
suite one by one, to find the case that makes a suite's workbook fail. ``opens`` and ``suite`` print
one line per formula, ``opens`` or ``refused``, and write nothing else; both files are removed
after each.

``reference_args`` opens each of ``REFERENCE_FORMS`` at each argument of ``REFERENCE_ARGS`` that
takes a reference (a criteria function's ranges, ``COUNTBLANK``'s, ``SUBTOTAL``'s), and writes
``tests/captures/reference_args.tsv``: each formula with ``opens`` or ``refused``. Its Windows
twin: ``windows-jobs`` writes ``JOB_GROUPS`` jobs, each opening a workbook per formula built as
here and closing it unsaved (a file Excel would repair is refused at open, its workbook's
status); ``windows-read`` writes ``tests/captures/windows/reference_args.tsv`` from their results,
under the first job's header, with that job's manifest as ``reference_args.job.json`` and the
others' in ``reference_args.jobs.json``.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import sys
import tempfile
from pathlib import Path

import openpyxl

from capture import _cli
from capture.array_probe import add_dynamic
from capture.dynamic_probe import eval_constant
from capture.dynamic_suites import DATA, SUITES
from capture.edition import edition_line
from capture.excel_watch import osascript_or_exit
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from xlrecalc._values import ErrorValue

HERE = Path(__file__).resolve().parent
REFERENCE_FORMS = (
    "1", '"a"', "TRUE", "{1}", "#N/A", "#DIV/0!", "#NULL!", "1/0", "NA()", "AA1+0", "(AA1)",
    "INDEX(AA1:AA3,1)", "IF(1,AA1)", "#REF!", "-AA1", 'AA1&""', "AA1%", "SUM(AA1)", "ABS(AA1)",
    "N(AA1)", "T(AA1)", "CHOOSE(1,AA1)", "OFFSET(AA1,0,0)", 'INDIRECT("AA1")', "IFERROR(AA1,AA1)",
    "_xlfn.IFS(TRUE,AA1)", "_xlfn.SWITCH(1,1,AA1)", "_xlfn.XLOOKUP(1,AA1:AA3,AA1:AA3)",
    "_xlfn.LET(_xlpm.x,AA1,_xlpm.x)", "_xlfn.SINGLE(AA1)", "_xlfn.ANCHORARRAY(AA1)", "AA1:AA2",
    "(AA1,AA2)", "AA1:AA3 AA2:AA3", "AA1:INDEX(AA1:AA3,2)",
)  # fmt: skip
"""What goes where a reference is taken: constants, error constants, expressions, calls."""
REFERENCE_ARGS = (
    "SUMIF({},1)", "SUMIF(AA1:AA3,1,{})", "SUMIFS({},AA1:AA3,1)", "SUMIFS(AA1:AA3,{},1)",
    "COUNTIF({},1)", "_xlfn.COUNTIFS({},1)", "_xlfn.COUNTIFS(AA1:AA3,1,{},1)", "AVERAGEIF({},1)",
    "AVERAGEIF(AA1:AA3,1,{})", "AVERAGEIFS({},AA1:AA3,1)", "AVERAGEIFS(AA1:AA3,{},1)",
    "_xlfn.MAXIFS({},AA1:AA3,1)", "_xlfn.MAXIFS(AA1:AA3,{},1)", "_xlfn.MINIFS(AA1:AA3,{},1)",
    "COUNTBLANK({})", "SUBTOTAL(9,{})", "SUBTOTAL(9,AA1,{})",
)  # fmt: skip
"""Each function at an argument that takes a reference, ``{}`` standing for it."""


def build(path: Path, formula: str) -> None:
    """A workbook with the suites' data and one dynamic-array formula at B1."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "probe"
    for letters, values in DATA.items():
        for r, v in enumerate(values, 1):
            if v is None:
                continue
            cell = ws[f"{letters}{r}"]
            if isinstance(v, str) and v.startswith("="):
                cell.value = v
                continue
            value = eval_constant(repr(v))
            cell.value = str(value) if isinstance(value, ErrorValue) else value
            if isinstance(value, ErrorValue):
                cell.data_type = "e"
    ws["B1"] = "=0"
    wb.save(path)
    add_dynamic(path, [("dynamic", "B1", formula)])


def opens(formula: str) -> bool:
    """Whether Excel opens a workbook holding the formula."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / "xlrecalc_refusal.xlsx"
    copy = CONTAINER / "xlrecalc_refusal_saved.xlsx"
    for p in (src, copy):
        p.unlink(missing_ok=True)
    build(src, formula)
    result = osascript_or_exit(
        str(HERE / "save_copy.applescript"), str(src), str(copy), seconds=120.0
    )
    for p in (src, copy):
        p.unlink(missing_ok=True)
    if result.returncode and "-50" not in result.stderr:
        sys.exit(f"Excel failed otherwise on {formula}: {result.stderr.strip()}")
    return result.returncode == 0


JOB_GROUPS = (5, 4, 4, 4)
"""How many of ``REFERENCE_ARGS`` each Windows job opens, in order: a job's time in bounds."""


def _formulas_of(group: int) -> list[str]:
    start = sum(JOB_GROUPS[:group])
    templates = REFERENCE_ARGS[start : start + JOB_GROUPS[group]]
    return [t.replace("{}", form) for t in templates for form in REFERENCE_FORMS]


def windows_jobs(out: Path) -> list[Path]:
    """A job folder under ``out`` for each group of ``JOB_GROUPS``."""
    from capture.errors_trusted_probe import _manifest, _write_job

    folders = []
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    for group in range(len(JOB_GROUPS)):
        job_id = f"xlrecalc-{stamp}-reference-args-{group + 1}"
        with tempfile.TemporaryDirectory() as tmp:
            files, workbooks = {}, []
            for k, formula in enumerate(_formulas_of(group)):
                path = Path(tmp) / f"ra{group + 1}_{k:03d}.xlsx"
                build(path, formula)
                files[path.name] = path
                steps = [{"op": "open"}, {"op": "close", "save": False}]
                workbooks.append({"file": path.name, "steps": steps})
            purpose = f"probe reference_args, part {group + 1}: does each file open"
            folders.append(_write_job(out / job_id, _manifest(job_id, purpose, workbooks), files))
    return folders


def windows_read(jobs: Path, results: Path) -> Path:
    """``tests/captures/windows/reference_args.tsv`` and the jobs' manifests."""
    rows, manifests, header = [], {}, None
    for group in range(len(JOB_GROUPS)):
        found = sorted(results.glob(f"*-reference-args-{group + 1}"))
        if not found:
            sys.exit(f"no result for part {group + 1}")
        result = json.loads((found[-1] / "result.json").read_text(encoding="utf-8"))
        sent = (jobs / found[-1].name / "job.json").read_text(encoding="utf-8")
        digest = hashlib.sha256(sent.encode("utf-8")).hexdigest()
        if result.get("status") != "ok" or result["header"]["manifest_sha256"] != digest:
            sys.exit(f"{found[-1].name}: not ok, or the result is not this manifest's")
        manifests[result["job_id"]] = sent
        header = header or result["header"]
        books = result["workbooks"]
        formulas = _formulas_of(group)
        if len(books) != len(formulas):
            sys.exit(f"{found[-1].name}: {len(books)} workbooks for {len(formulas)} formulas")
        for formula, book in zip(formulas, books, strict=True):
            if book["status"] not in ("ok", "refused"):
                sys.exit(f"{formula}: the workbook ended {book['status']!r}")
            outcome = "opens" if book["status"] == "ok" else "refused"
            rows.append("\t".join([formula, outcome, result["job_id"]]))
    assert header is not None
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        "# suite: reference_args",
        "# generator: capture/refusal_probe.py (REFERENCE_ARGS, REFERENCE_FORMS, JOB_GROUPS)",
        "# method: each formula alone in a workbook, opened and closed unsaved; a file Excel would",
        "#   repair is refused at open (its workbook's status); in jobs of JOB_GROUPS' sizes, the",
        "#   first's header and manifest these, the others' manifests in reference_args.jobs.json",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "# columns: formula, opens or refused, job_id",
    ]
    windows = CAPTURES / "windows"
    path = windows / "reference_args.tsv"
    path.write_text("\n".join([*out, *rows]) + "\n", encoding="utf-8")
    first = manifests.pop(str(header["job_id"]))
    (windows / "reference_args.job.json").write_text(first, encoding="utf-8")
    (windows / "reference_args.jobs.json").write_text(
        json.dumps(manifests, indent=1, sort_keys=True) + "\n", encoding="utf-8"
    )
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.refusal_probe", __doc__)
    opening = _cli.action(actions, "opens", "open each formula alone in a workbook")
    opening.add_argument("formulas", nargs="+", metavar="FORMULA")
    one = _cli.action(actions, "suite", "open each case of a suite alone")
    one.add_argument("name", choices=sorted(SUITES), metavar="NAME")
    _cli.action(actions, "reference_args", "write tests/captures/reference_args.tsv")
    jobs = _cli.action(actions, "windows-jobs", "write reference_args' Windows jobs under OUT")
    jobs.add_argument("out", type=Path)
    reading = _cli.action(actions, "windows-read", "write reference_args' Windows capture")
    reading.add_argument("jobs", type=Path)
    reading.add_argument("results", type=Path)
    args = parser.parse_args(argv)
    if args.action == "windows-jobs":
        for folder in windows_jobs(args.out):
            print(folder)
        return
    if args.action == "windows-read":
        print(windows_read(args.jobs, args.results))
        return
    if args.action == "reference_args":
        version = excel_version()
        rows = []
        for template in REFERENCE_ARGS:
            for form in REFERENCE_FORMS:
                formula = template.replace("{}", form)
                rows.append(f"{formula}\t{'opens' if opens(formula) else 'refused'}")
                print(rows[-1], flush=True)
        header = [
            "# suite: reference_args",
            f"# excel: {version} for Mac, locale en_US",
            edition_line(),
            f"# captured: {dt.date.today().isoformat()}",
            "# generator: capture/refusal_probe.py (REFERENCE_ARGS, REFERENCE_FORMS)",
            "# method: each formula alone in a workbook, at B1 as a dynamic-array formula; Excel",
            "#   opens it and saves a copy (save_copy.applescript), alerts off: a file Excel would",
            "#   repair fails to open, and is refused",
            "# columns: formula, opens or refused",
        ]
        (CAPTURES / "reference_args.tsv").write_text("\n".join([*header, *rows]) + "\n")
        return
    if args.action == "suite":
        formulas = [case.formula for case in SUITES[args.name]]
    else:
        formulas = args.formulas
    for formula in formulas:
        print(f"{'opens' if opens(formula) else 'refused'}\t{formula}", flush=True)


if __name__ == "__main__":
    main()
