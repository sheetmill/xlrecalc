"""Which cells an AutoFilter's criterion keeps, over codes such as ``5 A`` that read as times.

    uv run python -m capture.filter_codes_probe job JOB_ID OUT_DIR
    uv run python -m capture.filter_codes_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.filter_codes_probe mac                     # drives Excel for Mac

A sheet for each of ``CRITERIA``, column A the cells of ``capture/suites.py``'s ``code_criteria``
under a header; Excel filters it by the one criterion and saves a copy. A row of the capture: the
criterion, then the cells whose rows the copy does not hide.
"""

from __future__ import annotations

import datetime as dt
import shutil
import tempfile
from pathlib import Path

import xlio

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.suites import _CODES

NAME = "filter_codes"
HEADER = "# columns: criterion, cells shown (Python repr of the texts and numbers)"
CRITERIA = tuple(
    op + code
    for code in ("5 A", "5 AM", "12 P", "5 B", "5:00", "5/Mar/2026", "Mar/2026")
    for op in ("=", "<>", ">", "<=")
)


def build(path: Path) -> None:
    """The workbook, a sheet a criterion (``S1`` on)."""
    import openpyxl

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for k in range(1, len(CRITERIA) + 1):
        ws = wb.create_sheet(f"S{k}")
        for value in ("Code", *_CODES):
            ws.append([value])
    wb.save(path)


def rows(copy: Path) -> list[str]:
    """Each criterion and what its sheet still shows."""
    out = []
    with xlio.open(copy) as book:
        for k, criterion in enumerate(CRITERIA, 1):
            sheet = book[f"S{k}"]
            hidden = {n for n, row in sheet.rows.items() if row.hidden}
            shown = [_CODES[n - 2] for n in range(2, len(_CODES) + 2) if n not in hidden]
            out.append(f"{criterion}\t{shown!r}")
    return out


def job(job_id: str, out: Path) -> Path:
    """Open, filter every sheet, save a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    area = f"A1:A{len(_CODES) + 1}"
    steps: list[dict[str, object]] = [{"op": "open"}]
    steps += [
        {"op": "autofilter", "range": f"S{k}!{area}", "field": 1, "criteria1": criterion}
        for k, criterion in enumerate(CRITERIA, 1)
    ]
    steps += [{"op": "save_as", "name": f"{NAME}.saved.xlsx", "format": "xlsx"}]
    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / f"{NAME}.xlsx"
        build(path)
        workbooks: list[dict[str, object]] = [{"file": path.name, "steps": steps}]
        manifest = _manifest(job_id, f"probe {NAME}: AutoFilter by codes", workbooks)
        return _write_job(out / job_id, manifest, {path.name: path})


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/filter_codes.tsv`` and its manifest."""
    import json

    header = json.loads((result / "result.json").read_text(encoding="utf-8"))["header"]
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/filter_codes_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) filters each sheet, saves a copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    body = rows(result / "artifacts" / f"{NAME}.saved.xlsx")
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def _mac() -> None:
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src, copy = CONTAINER / f"{NAME}.xlsx", CONTAINER / f"{NAME}_saved.xlsx"
    for p in (src, copy):
        p.unlink(missing_ok=True)
    build(src)
    script = Path(__file__).resolve().parent / "filter_codes.applescript"
    got = osascript(str(script), str(src), str(copy), f"A1:A{len(_CODES) + 1}", *CRITERIA)
    if not got.startswith("ok"):
        raise SystemExit(f"Excel for Mac: {got}")
    lines = [
        f"# suite: {NAME}",
        f"# excel: {excel_version()} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/filter_codes_probe.py (mac), capture/filter_codes.applescript",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text("\n".join([*lines, *rows(copy)]) + "\n", "utf-8")
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.filter_codes_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's capture")
    jobs = _cli.action(actions, "job", "write the Windows job")
    jobs.add_argument("job", metavar="JOB")
    jobs.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "the job's result as its capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac()
    elif args.action == "job":
        print(job(args.job, args.out))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
