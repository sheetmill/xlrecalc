"""Pivot tables and ``CELL("format")`` in a German Excel: what follows the regional settings.

    uv run python -m capture.german_probe bases JOB_ID OUT_DIR     # Windows, en-US: the name tables
    uv run python -m capture.german_probe templates RESULT_DIR     # its copies, stripped
    uv run python -m capture.german_probe pivots JOB_ID OUT_DIR    # Windows, German: refreshed
    uv run python -m capture.german_probe cells JOB_ID OUT_DIR     # Windows, German: CELL
    uv run python -m capture.german_probe read JOB_DIR RESULT_DIR  # either German job's capture
    uv run python -m capture.german_probe mac                      # drives Excel for Mac, German

``german_pivot``: the workbooks of ``capture/pivot_groups_probe.py`` (dates and numbers grouped,
their labels made in English) refreshed in a German Excel, and a table for each list of ``NAMES``
(names of months and days, English and German, among other texts), its field sorted ascending as a
file states it, refreshed too: the labels Excel makes and the order it gives the names.
``german_cells``: ``capture/cell_format_probe.py``'s formulas over cells of ``FORMATS``.
"""

from __future__ import annotations

import datetime as dt
import json
import shutil
import sys
import tempfile
from pathlib import Path

from capture import _cli
from capture import cell_format_probe as cells
from capture import pivot_groups_probe as groups
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, check_region, excel_version

REGION = "de-DE"
PIVOT = "german_pivot"
CELLS = "german_cells"
TEMPLATES = CAPTURES / f"{PIVOT}_templates"
GENERATOR = "capture/german_probe.py"
NAMES = {
    "months": "May zebra January March apple December",
    "monate": "Mai Zebra Januar März Apfel Dezember",
    "mon_en": "Oct zebra Jan Mar Dec May",
    "mon_de": "Okt Zebra Jan Mrz Dez Mai",
    "mon_maer": "Okt Zebra Jan Mär Dez Mai",
    "days": "Sunday zebra Wednesday Monday apple Saturday",
    "tage": "Sonntag Zebra Mittwoch Montag Apfel Samstag",
    "day_en": "Sun zebra Wed Mon Sat Fri",
    "tag_de": "So Zebra Mi Mo Sa Fr",
    "sonnabend": "Sonntag Sonnabend Montag",
    "shared": "September August April zebra",
    "shared_short": "Sep Aug Apr Jun zebra",
    "case": "MAI januar DEZEMBER zebra",
}
FORMATS = (
    "mm-dd-yy", "m/d/yy h:mm", "d-mmm-yy", "d-mmm", "mmm-yy", "h:mm", "h:mm:ss", "h:mm AM/PM",
    "dd.mm.yyyy", "m/d/yyyy", "yyyy-mm-dd", "[$-F800]dddd, mmmm d, yyyy", "#,##0", "#,##0.00",
    "0.00",
    "0%", "0.00E+00", "General", "#,##0_);(#,##0)", "$#,##0_);($#,##0)", "$#,##0.00_);($#,##0.00)",
    '"$"#,##0.00_);("$"#,##0.00)', "#,##0.00 €", '#,##0.00 "€"',
)  # fmt: skip
ROWS: tuple[cells.Row, ...] = tuple((46086.0, f, None, True) for f in FORMATS)


def _source(name: str, path: Path) -> int:
    """The workbook ``Name``, ``Amount`` on ``Data`` and an empty ``Pivot``; its records."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(["Name", "Amount"])
    texts = NAMES[name].split()
    for k, text in enumerate(texts):
        data.append([text, 2**k])
    wb.create_sheet("Pivot")
    wb.save(path)
    return len(texts)


def bases(job_id: str, out: Path) -> Path:
    """The job that builds a table of each list, in en-US."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for name in NAMES:
            file = f"{name}.xlsx"
            files[file] = Path(tmp) / file
            n = _source(name, files[file])
            steps: list[dict[str, object]] = [
                {"op": "open"},
                {
                    "op": "pivot_table",
                    "source": f"Data!A1:B{n + 1}",
                    "destination": "Pivot!A3",
                    "name": "PT",
                    "rows": ["Name"],
                    "values": [{"field": "Amount", "function": "sum"}],
                },
                {"op": "save_as", "name": f"{name}.built.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {PIVOT}: a pivot table of each list", workbooks)
        return _write_job(out / job_id, manifest, files)


def templates(result: Path) -> None:
    """The bases job's copies, stripped, each table's field sorted ascending as a file states it."""
    from capture.pivot_keys_probe import _key_field
    from capture.pivot_slicer_probe import _Book
    from capture.strip import strip

    TEMPLATES.mkdir(parents=True, exist_ok=True)
    for name in NAMES:
        path = TEMPLATES / f"{name}.xlsx"
        strip(result / "artifacts" / f"{name}.built.xlsx", path)
        book = _Book(path)
        _key_field(
            book, lambda e: e.replace("<pivotField ", '<pivotField sortType="ascending" ', 1)
        )
        book.save(path)


def _cases() -> list[str]:
    return [*groups.CASES, *NAMES]


def _file(case: str, path: Path) -> None:
    if case in NAMES:
        shutil.copyfile(TEMPLATES / f"{case}.xlsx", path)
    else:
        groups.build(case, path)


def pivots(job_id: str, out: Path) -> Path:
    """The German job: each workbook opened, its table refreshed, a copy saved."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for case in _cases():
            file = f"{case}.xlsx"
            files[file] = Path(tmp) / file
            _file(case, files[file])
            steps: list[dict[str, object]] = [
                {"op": "open"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": file, "steps": steps})
        purpose = f"probe {PIVOT}: pivot tables refreshed under German settings"
        return _write_job(out / job_id, _manifest(job_id, purpose, workbooks, REGION), files)


def read(job_dir: Path, result: Path) -> Path:
    """The capture of a German job, named by its manifest's purpose."""
    import hashlib

    raw = (job_dir / "job.json").read_bytes()
    if CELLS in json.loads(raw)["purpose"]:
        return cells.read(job_dir, result, CELLS, ROWS, (), GENERATOR)
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    if (
        outcome.get("status") != "ok"
        or header["manifest_sha256"] != hashlib.sha256(raw).hexdigest()
    ):
        sys.exit("the job did not end ok, or the result is not this job's")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    body = [r for c in _cases() for r in groups.rows(c, result / "artifacts" / f"{c}.saved.xlsx")]
    lines = [
        f"# suite: {PIVOT}",
        f"# generator: {GENERATOR}",
        f"# method: the job beside this file ({PIVOT}.job.json) opens each workbook in a German",
        "#   Excel, refreshes its pivot table and saves a copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        groups.HEADER,
    ]
    path = CAPTURES / "windows" / f"{PIVOT}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{PIVOT}.job.json")
    return path


def _mac() -> None:
    locale = check_region(PIVOT, REGION)
    cells._run(CELLS, ROWS, (), GENERATOR, REGION)
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in _cases():
        src = CONTAINER / f"xlrecalc_de_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_de_{case}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        _file(case, src)
        got = osascript(str(script), str(src), str(copy))
        if not got.startswith("ok"):
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += groups.rows(case, copy)
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {PIVOT}",
        f"# excel: {excel_version()} for Mac, locale {locale}",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        f"# generator: {GENERATOR} (mac), capture/pivot_refresh_only.applescript",
        "# method: each workbook opened in a German Excel, its pivot table refreshed, a copy saved",
        groups.HEADER,
    ]
    (CAPTURES / f"{PIVOT}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.german_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's captures, in a German Excel")
    for name, what in (
        ("bases", "write the en-US job that builds the name tables"),
        ("pivots", "write the German job that refreshes the tables"),
        ("cells", "write the German job of CELL"),
    ):
        jobs = _cli.action(actions, name, what)
        jobs.add_argument("job", metavar="JOB")
        jobs.add_argument("out", type=Path, metavar="OUT")
    making = _cli.action(actions, "templates", "the bases job's copies as the templates")
    making.add_argument("result", type=Path, metavar="RESULT")
    reading = _cli.action(actions, "read", "a German job's result as its capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac()
    elif args.action == "templates":
        templates(args.result)
    elif args.action == "read":
        print(read(args.job, args.result))
    elif args.action == "cells":
        print(cells.job(args.job, args.out, CELLS, ROWS, (), REGION))
    else:
        print((bases if args.action == "bases" else pivots)(args.job, args.out))


if __name__ == "__main__":
    main()
