"""Filters on grouped fields: the fields grouping adds, the field they group, and what Excel takes.

    uv run python -m capture.pivot_group_filters_probe made JOB_ID OUT_DIR [TRY...]  # Windows
    uv run python -m capture.pivot_group_filters_probe templates RESULT_DIR   # its copies, stripped
    uv run python -m capture.pivot_group_filters_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_group_filters_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_group_filters_probe mac                    # drives Excel for Mac

The tables: ``auto``, dates Excel for Windows grouped by itself (Years, Quarters, Months and the
dates on the rows; xlio's ``tests/files/pivot_group/auto.grouped.xlsx``, in
``tests/captures/pivot_group_filters_templates/``); ``pivot_groups``' templates ``g_my_range``
(years and months, the dates on no axis), ``g_q`` (quarters alone), ``g_d7`` (days by 7) and
``n10`` (numbers by 10); and ``pivot_discrete``'s ``g_t_mid`` (texts grouped by hand). The date and
number tables get records each of an Amount of its own, a power of two
(``pivot_groups``' ``RECORDS``, ``AUTO``), so that a sum tells which it holds.

``TRIES``: each refreshed, then a filter set on one of its fields by Excel for Windows'
``PivotFilters.Add2`` (the ``made`` job, ``pivot_filter``): a label, a value, a Top 10, a date
filter. Those it refuses are ``REFUSED``; the copies of the others, stripped, are in
``tests/captures/pivot_group_filters_made/`` and are the first ``CASES``. ``WRITTEN``: filters in
file form, as Excel writes those it makes. Excel opens each case, refreshes it twice and saves a
copy after each (``refresh_pivot``; Mac: ``capture/pivot_refresh_only.applescript`` over the file,
then over its copy). ``rows`` reads what ``pivot_filter``'s does, the group fields named by their
groups; a row ``again`` says the second copy gives the same. ``pivot_filter`` and
``refresh_pivot`` are steps of the job format's version after the one ``capture/job.py`` cites.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import itertools
import json
import re
import shutil
import sys
import tempfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_filter_probe import _TABLE, HEADER, F, _add_filters, _records, filter_xml
from capture.pivot_filter_probe import rows as filter_rows
from capture.pivot_groups_probe import build as build_group
from capture.pivot_slicer_probe import _Book

NAME = "pivot_group_filters"
TEMPLATES = CAPTURES / "pivot_group_filters_templates"
MADE_DIR = CAPTURES / "pivot_group_filters_made"
DISCRETE = CAPTURES / "pivot_discrete_templates"
D = dt.datetime
AUTO = [
    (d, n, float(2**k))
    for k, (d, n) in enumerate([
        (D(2023, 11, 20), 2.5), (D(2024, 1, 5), 7.0), (D(2024, 2, 29), 13.25),
        (D(2024, 5, 1), 40.0), (D(2024, 8, 20), 58.75), (D(2024, 3, 31), 12.5),
        (D(2024, 12, 31), 22.5), (D(2025, 2, 14), 30.0), (D(2024, 6, 15), 52.5),
        (D(2024, 7, 4), 3.0),
    ])
]  # fmt: skip
"""Date, Num, Amount: ``auto``'s ten records, as ``Data!A2:C11``."""
SUM = "Sum of Amount"
YEARS, QUARTERS, MONTHS = "Years (Date)", "Quarters (Date)", "Months (Date)"


def _kinds(label: str, over: float) -> dict[str, dict[str, object]]:
    """The filters tried on a field: a label's text and a total to pass, chosen for it."""
    return {
        "label": {"type": "caption_contains", "value1": label},
        "over": {"type": "value_is_greater_than", "value1": over, "data_field": SUM},
        "top": {"type": "top_count", "value1": 1, "data_field": SUM},
        "after": {"type": "after", "value1": "2024-06-01"},
        "december": {"type": "all_dates_in_period_december"},
    }


# table: {a field's short name: (the field, a label to look for, a total to pass)}
TABLES: dict[str, dict[str, tuple[str, str, float]]] = {
    "auto": {
        "years": (YEARS, "24", 200), "quarters": (QUARTERS, "1", 40), "months": (MONTHS, "J", 100),
        "date": ("Date", "2024", 100),
    },
    "g_my_range": {
        "years": (YEARS, "24", 100000), "months": (MONTHS, "J", 5000),
        "date": ("Date", "2024", 5000),
    },
    "g_q": {"quarters": (QUARTERS, "1", 100000), "date": ("Date", "2024", 5000)},
    "g_d7": {"days": ("Days (Date)", "2024", 5000), "date": ("Date", "2024", 5000)},
    "n10": {"num": ("Num", "1", 5000)},
    "g_t_mid": {"group": ("Item2", "a", 10), "item": ("Item", "a", 10)},
}  # fmt: skip
TRIES: dict[str, tuple[str, str, dict[str, object]]] = {
    f"{table}_{short}_{kind}": (table, field, step)
    for table, fields in TABLES.items()
    for short, (field, label, over) in fields.items()
    for kind, step in _kinds(label, over).items()
}
REFUSED = frozenset(
    [f"{table}_{short}_label" for table, fields in TABLES.items() for short in fields
     if table != "g_t_mid"]
    + [f"{field}_{kind}" for field in ("n10_num", "g_t_mid_group", "g_t_mid_item")
       for kind in ("after", "december")]
)  # fmt: skip
"""What Excel's object model refuses: a label filter on a field grouped by periods or ranges or on
the dates it groups, a date filter where there are no dates."""


def _written(field: int, kind: str, value: Any, **options: Any) -> str:
    """A filter in file form, ``field`` its cache field's index."""
    text = filter_xml("name", F("Name", kind, value, None, **options), 1)
    return text.replace('fld="1"', f'fld="{field}"', 1)


def _most(field: int) -> str:
    return _written(field, "count", 1, measure=0, top=True)


# case: (the table, its filters in file form), in shapes Excel makes none of, or several
WRITTEN: dict[str, tuple[str, list[str]]] = {
    "w_months_label": ("auto", [_written(3, "captionContains", "J")]),
    "w_quarters_label": ("g_q", [_written(4, "captionContains", "1")]),
    "w_days_label": ("g_d7", [_written(4, "captionContains", "2024")]),
    "w_num_label": ("n10", [_written(2, "captionBeginsWith", "1")]),
    "w_date_label": ("auto", [_written(0, "captionContains", "2024")]),
    "w_date_label_off": ("g_q", [_written(0, "captionContains", "2024")]),
    "w_years_after": ("auto", [_written(5, "dateNewerThan", "2024-06-01")]),
    "w_quarters_after": ("g_q", [_written(4, "dateNewerThan", "2024-06-01")]),
    "w_years_months": ("g_my_range", [_most(5), _most(4)]),
    "w_months_years": ("g_my_range", [_most(4), _most(5)]),
    "w_after_months": ("g_my_range", [_written(0, "M3", None), _most(4)]),
    "w_months_years_auto": ("auto", [_most(3), _most(5)]),
}
CASES: tuple[str, ...] = (*(t for t in TRIES if t not in REFUSED), *WRITTEN)


def table_file(table: str, path: Path) -> None:
    """A table over its records, not yet refreshed."""
    if table == "auto":
        book = _Book(TEMPLATES / "auto.xlsx")
        _records(book, {f"C{r}": amount for r, (_, _, amount) in enumerate(AUTO, 2)})
        book.save(path)
    elif table == "g_t_mid":
        shutil.copyfile(DISCRETE / "g_t_mid.xlsx", path)
    else:
        build_group(table, path)


def case_file(case: str, path: Path) -> None:
    """A case's workbook before the refresh."""
    if case in WRITTEN:
        table, xml = WRITTEN[case]
        table_file(table, path)
        book = _Book(path)
        xml = [re.sub(r'\bid="\d+"', f'id="{k}"', x, count=1) for k, x in enumerate(xml, 1)]
        _add_filters(book, _TABLE, xml, None)
        book.save(path)
        return
    shutil.copyfile(MADE_DIR / f"{case}.xlsx", path)


def rows(case: str, copy: Path, again: Path) -> list[str]:
    """``pivot_filter``'s rows of a refresh's copy; whether the second refresh's are the same."""
    out = filter_rows(case, copy, groups_first=True)
    second = filter_rows(case, again, groups_first=True)
    out.append(f"{case}\tagain\t\t\t{'same' if second == out else second!r}")
    return out


# Excel for Windows --------------------------------------------------------------------------


def made_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows refreshes each table, tries its filter and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for name in only or TRIES:
            table, field, step = TRIES[name]
            file = f"{name}.xlsx"
            files[file] = Path(tmp) / file
            table_file(table, files[file])
            steps: list[dict[str, object]] = [
                {"op": "open"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "pivot_filter", "id": "try", "pivot": "PT", "field": field, **step},
                {"op": "save_as", "name": f"{name}.made.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: filters tried on grouped fields", workbooks)
        return _write_job(out / job_id, manifest, files)


def templates(result: Path) -> None:
    """The made job's copies with a filter, stripped, into ``MADE_DIR``; the refused listed."""
    from capture.strip import strip

    MADE_DIR.mkdir(parents=True, exist_ok=True)
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    for workbook in outcome["workbooks"]:
        name = workbook["file"].removesuffix(".xlsx")
        status = next(s["status"] for s in workbook["steps"] if s.get("id") == "try")
        print(f"{name}\t{status}")
        if status == "ok":
            strip(result / "artifacts" / f"{name}.made.xlsx", MADE_DIR / f"{name}.xlsx")


def job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Each case's workbook opened and refreshed twice, a copy saved after each refresh."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for case in only or CASES:
            file = f"{case}.xlsx"
            files[file] = Path(tmp) / file
            case_file(case, files[file])
            steps: list[dict[str, object]] = [{"op": "open"}]
            for copy in ("saved", "again"):
                steps += [
                    {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                    {"op": "save_as", "name": f"{case}.{copy}.xlsx", "format": "xlsx"},
                ]
            workbooks.append({"file": file, "steps": [*steps, {"op": "close", "save": False}]})
        manifest = _manifest(job_id, f"probe {NAME}: each case refreshed twice", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_group_filters.tsv`` and its manifest."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    body = []
    for case in CASES:
        copies = [result / "artifacts" / f"{case}.{copy}.xlsx" for copy in ("saved", "again")]
        body += rows(case, *copies)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_group_filters_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy, then refreshes it again and saves another",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


# Excel for Mac ------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's refreshes of each case: ``pivot_group_filters_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        paths = [CONTAINER / f"xlrecalc_pv_{case}{end}.xlsx" for end in ("", "_saved", "_again")]
        for p in paths:
            p.unlink(missing_ok=True)
        case_file(case, paths[0])
        for source, copy in itertools.pairwise(paths):
            got = osascript(str(script), str(source), str(copy))
            if not got.startswith("ok"):
                raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += rows(case, paths[1], paths[2])
        for p in paths:
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_group_filters_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   opened and refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_group_filters_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refreshes of each case")
    making = _cli.action(actions, "made", "write the Windows job that tries each filter")
    jobbing = _cli.action(actions, "job", "write the Windows job that refreshes each case")
    for action, what in ((making, "TRY"), (jobbing, "CASE")):
        action.add_argument("job", metavar="JOB")
        action.add_argument("out", type=Path, metavar="OUT")
        action.add_argument("only", nargs="*", metavar=what)
    templating = _cli.action(actions, "templates", "the made job's copies, stripped")
    templating.add_argument("result", type=Path, metavar="RESULT")
    reading = _cli.action(actions, "read", "read the Windows job's result into the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac()
    elif args.action == "made":
        print(made_job(args.job, args.out, args.only))
    elif args.action == "templates":
        templates(args.result)
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
