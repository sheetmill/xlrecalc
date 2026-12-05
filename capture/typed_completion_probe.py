"""Formulas typed with a slip into Excel for Windows' formula bar: stored, or a box.

    uv run python -m capture.typed_completion_probe cases           # list the inputs
    uv run python -m capture.typed_completion_probe job OUT [--only K]  # write a job folder
    uv run python -m capture.typed_completion_probe read JOBS RESULTS   # write the capture

The evidence for the departure ARCHITECTURE.md §5.2 and QUIRKS.md state: Excel's formula bar
adds the closing parenthesis without asking to some formulas left open (``=SUM(A1:A3`` is stored
as ``=SUM(A1:A3)``), by the rule ``tests/test_file_formula.py`` states and checks against every
row, and answers every other slip typed with a box; ``Workbook.set_formula`` and
``file_formula`` make no correction and refuse them all. Nothing in the package reproduces a
correction.

A job makes a new workbook (A1:A3 holding 1, 2, 3 and B1 4) and types an input into its own cell
of column D (every third row) with the job format's ``type_keys``, alerts on for the step, then
Enter. With ``--only K`` the job types input K alone; without it, every input in turn, stopping at
the first box that does not close. ``read`` takes each input from its own job (input 0 from the
job of every input), and writes ``tests/captures/windows/typed_completion.tsv`` under that job's
header, its manifest beside it (``typed_completion.job.json``) and the other jobs' manifests, each
as sent, in ``typed_completion.jobs.json``. ``=SUM(`` (input 33) is not in the capture: the job
of every input types nothing after the first box that does not close (input 1's), and input 33
has no job of its own.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
from pathlib import Path

HERE = Path(__file__).resolve().parent
WINDOWS = HERE.parent / "tests" / "captures" / "windows"
INPUTS = [
    "=SUM(A1:A3",
    "=SUM(A1,MAX(B1",
    "=(1+2",
    "=SUM(A1:A3)*(2",
    "=((1",
    '=IF(A1>0,"a"',
    "=ROUND(PI(),2",
    "=SUM(A1:A3 ",
    "=SUM(A1+",
    "=SUM(1,",
    "=IF(A1,",
    '="abc',
    '=LEN("abc',
    '="abc"&"d',
    '=CONCAT("a',
    "={1,2,3",
    "=SUM({1,2",
    "={1,2;3,4",
    "=SUM({1,2}",
    "=1+",
    "=1*",
    "=A1&",
    "=-",
    "=1+(",
    "=1+2-",
    "=SUM(A1:A3))",
    "=1)",
    "=1+*2",
    "==1",
    "=2(3)",
    "=SUM(A1 A3",
    "=1+1",
    "=SUM(A1:A3)",
    "=SUM(",
    "=SUM(1",
    "=SUM(A1,2",
    "=ABS(A1",
    "=SUM(A1:A3,B1",
    '=LEN(A1&"x"',
    "=SUM(TRUE",
    "=(A1",
    "=SUM(A1,MAX(B1)",
    "=ROUND(A1,2",
    "=ROUND(PI()",
    "=SUM(A1:A3)+SUM(B1",
    "=SUM(-A1",
    "=SUM(A1%",
    "=SUM(Sheet1!A1",
    "=SUM(1.5",
    "=IF(A1>0,1",
    "=SUM(A1:A3)*(A1",
    '=SUM(A1,"x"',
    "=SUM(A1",
    "=MAX(B1,",
    "=SUM(#N/A",
    '=LEN(""',
    "=1+SUM(A1",
    "=-SUM(A1",
    "=A1&LEN(B1",
    '=LEN("()"&A1',
    '=LEN(")"',
    "=SUM(A1,{1,2}",
    "=Sheet1!A1+SUM(B1",
]


def cases() -> list[tuple[str, str, str]]:
    """(key, cell, typed) for each input."""
    return [(f"t{k}", f"D{3 * k + 1}", text) for k, text in enumerate(INPUTS)]


FIRST = 34
"""How many inputs the job of every input types: the first 34; the others are typed only in jobs
of their own."""


def steps(only: int | None = None, first: int = FIRST) -> list[dict[str, object]]:
    """The workbook's steps: the first ``first`` inputs', or input ``only``'s."""
    out: list[dict[str, object]] = [
        {"op": "new_workbook"},
        {"op": "set_text", "range": "A1", "text": [["1", "4"], ["2", ""], ["3", ""]]},
    ]
    for k, text in enumerate(INPUTS):
        if (only is None and k < first) or k == only:
            out.append({"op": "type_keys", "id": f"t{k}", "range": f"D{3 * k + 1}", "alerts": True,
                        "text": [text, {"key": "enter"}]})  # fmt: skip
    out.append({"op": "save_as", "name": "typed_completion.xlsx", "format": "xlsx"})
    return out


def job(out: Path, only: int | None = None) -> Path:
    """The job folder ``out/<job_id>``."""
    stamp = dt.datetime.now().strftime("%Y%m%d-%H%M%S")
    job_id = f"xlrecalc-{stamp}-typed-completion" + ("" if only is None else f"-t{only}")
    manifest = {
        "schema": 1, "job_id": job_id, "package": "xlrecalc",
        "purpose": "probe typed_completion: formulas typed with a slip, alerts on, Enter",
        "requires": {"excel_build_min": {"windows": "16.0.20527.0"}, "edition": "Microsoft 365"},
        "limits": {"job_seconds": 3600, "step_seconds": 120}, "audit": False,
        "workbooks": [{"steps": steps(only)}],
    }  # fmt: skip
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest, indent=1) + "\n", encoding="utf-8")
    return folder


def _outcome(
    result: dict[str, object], step: dict[str, object] | None, index: int
) -> tuple[str, str | None]:
    if step is None:  # the job stopped inside the step: a box Escape did not close
        stopped = result.get("stopped") or {}
        assert isinstance(stopped, dict)
        if (
            result.get("status") == "dialog"
            and result.get("typing_unclosed_boxes")
            and stopped.get("step") == f"workbooks[0].steps[{index}] type_keys"
        ):
            return "box_open", None
        raise SystemExit(f"step {index}: no record, and not stopped by a box: {stopped}")
    res = step.get("result") or {}
    assert isinstance(res, dict)
    if res.get("accepted"):
        return "stored", res["cells"][0][0]["formula2"]
    if res.get("dialogs"):
        return "box_closed", None
    if result.get("status") == "dialog" and result.get("typing_unclosed_boxes"):
        return "box_open", None
    raise SystemExit(f"{step.get('id')}: neither stored nor a box: {res}")


def read(jobs: Path, results: Path) -> Path:
    """``tests/captures/windows/typed_completion.tsv`` and the jobs' manifests."""
    rows, manifests, header = [], {}, None
    for key, _cell, text in cases():
        k = int(key[1:])
        found = sorted(results.glob(f"*typed-completion-t{k}"))
        if k == 0:
            found = sorted(results.glob("*typed-completion"))
        if not found:
            continue  # no job typed it
        result = json.loads((found[-1] / "result.json").read_text(encoding="utf-8"))
        sent = (jobs / found[-1].name / "job.json").read_text(encoding="utf-8")
        digest = hashlib.sha256(sent.encode("utf-8")).hexdigest()
        if result["header"]["manifest_sha256"] != digest:
            raise SystemExit(f"{found[-1].name}: the result is not this manifest's")
        manifests[result["job_id"]] = sent
        header = header or result["header"]
        sent_steps = json.loads(sent)["workbooks"][0]["steps"]
        index = next(i for i, s in enumerate(sent_steps) if s.get("id") == key)
        step = next((s for s in result["workbooks"][0]["steps"] if s.get("id") == key), None)
        outcome, stored = _outcome(result, step, index)
        rows.append("\t".join([key, repr(text), outcome, repr(stored), result["job_id"], digest]))
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        "# suite: typed_completion",
        "# generator: capture/typed_completion_probe.py (INPUTS)",
        "# method: each input typed with the job format's type_keys, alerts on, then Enter, in a",
        "#   job of its own (input 0 in the job of every input, whose header and manifest these",
        "#   are); the other jobs' manifests, as sent, are in typed_completion.jobs.json;",
        "#   stored: no box, the formula Excel stored (Formula2);",
        "#   box_closed: a box Escape closed, nothing stored; box_open: a box Escape did not close",
        "#   (the job stopped; nothing stored)",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "# columns: key, typed, outcome, stored (Python repr), job_id, manifest_sha256",
    ]
    path = WINDOWS / "typed_completion.tsv"
    path.write_text("\n".join([*out, *rows]) + "\n", encoding="utf-8")
    assert header is not None
    first = manifests.pop(str(header["job_id"]))
    (WINDOWS / "typed_completion.job.json").write_text(first, encoding="utf-8")
    (WINDOWS / "typed_completion.jobs.json").write_text(
        json.dumps(manifests, indent=1, sort_keys=True) + "\n", encoding="utf-8"
    )
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    from capture import _cli

    parser, actions = _cli.command("capture.typed_completion_probe", __doc__)
    _cli.action(actions, "cases", "list the inputs, touching nothing")
    p = _cli.action(actions, "job", "write a job folder under OUT")
    p.add_argument("out", type=Path)
    p.add_argument("--only", type=int, help="the input to type alone")
    p = _cli.action(actions, "read", "write the capture from the jobs and their results")
    p.add_argument("jobs", type=Path)
    p.add_argument("results", type=Path)
    args = parser.parse_args(argv)
    if args.action == "cases":
        for key, cell, text in cases():
            print(key, cell, json.dumps(text), sep="\t")
    elif args.action == "job":
        print(job(args.out, args.only))
    else:
        print(read(args.jobs, args.results))


if __name__ == "__main__":
    main()
