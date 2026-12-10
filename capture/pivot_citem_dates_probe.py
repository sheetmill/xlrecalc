"""Date filters beside calculated items: on the items' own field of dates and on another.

    uv run python -m capture.pivot_citem_dates_probe bases JOB_ID OUT_DIR [BASE...]  # Windows
    uv run python -m capture.pivot_citem_dates_probe templates RESULT_DIR   # its copies, stripped
    uv run python -m capture.pivot_citem_dates_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_citem_dates_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_citem_dates_probe mac                    # drives Excel for Mac

The source (``RECORDS``) holds Region, When (dates of three years, two of them on one day with
times) and Qty, each a power of two, so that a sum tells its records. Excel for Windows builds each
table of ``BASES`` (Sum of Qty, ``pivot_table``) and adds its calculated items through the Insert
Calculated Item dialog (``press_keys``), an item of When naming its dates by position. The copies,
stripped, are in ``tests/captures/pivot_citem_dates_templates/``. Each case of ``CASES`` writes a
filter on one in file form (``capture/pivot_whole_day_probe.py``'s, as Excel writes the ones it
makes, or ``capture/pivot_filter_probe.py``'s for a value or label filter); Excel refreshes the
table (``refresh_pivot``; Mac: ``capture/pivot_refresh_only.applescript``) and saves a copy, from
which ``rows`` reads what ``pivot_citem``'s does, and the filters left. ``press_keys`` and
``refresh_pivot`` are steps of the job format's version after the one ``capture/job.py`` cites.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import shutil
import sys
import tempfile
import zipfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_citem_probe import HEADER, _insert
from capture.pivot_citem_probe import rows as citem_rows
from capture.pivot_filter_probe import _TABLE, F, _add_filters, _top
from capture.pivot_filter_probe import filter_xml as plain_filter
from capture.pivot_slicer_probe import _Book
from capture.pivot_whole_day_probe import COMPARISONS, RELATIVE, _whole_day, serial

NAME = "pivot_citem_dates"
TEMPLATES = CAPTURES / "pivot_citem_dates_templates"
D = dt.datetime
FIELDS = ("Region", "When", "Qty")
_DATES = [D(2025, 12, 15), D(2026, 11, 20), D(2026, 12, 8), D(2026, 12, 9, 10), D(2026, 12, 9, 15)]
RECORDS: list[tuple[object, ...]] = [
    (region, when, 2 ** (5 * r + d))
    for r, region in enumerate(("East", "North", "West"))
    for d, when in enumerate(_DATES)
    if (region, d) != ("North", 2)
]
_EW = ("Region", "EW", "=East+West")
_T = ("When", "T", "=When[1]+When[4]")
# base: (its fields, the items added: a cell of the field, the item)
BASES: dict[str, tuple[dict[str, object], list[tuple[str, tuple[str, str, str]]]]] = {
    "rc": ({"rows": ["Region"], "columns": ["When"]}, [("A5", _EW)]),
    "ri": ({"rows": ["Region", "When"]}, [("A4", _EW)]),
    "d": ({"rows": ["When"]}, [("A4", _T)]),
    "dc": ({"rows": ["Region"], "columns": ["When"]}, [("B4", _T)]),
    "di": ({"rows": ["Region", "When"]}, [("A5", _T)]),
    "both": ({"rows": ["Region"], "columns": ["When"]}, [("A5", _EW), ("B4", _T)]),
}
_DAY, _LAST = D(2026, 12, 8), D(2026, 12, 9)
_OWN = {
    "eq_on": ("eq", (_LAST,), True),
    "ne_on": ("ne", (_LAST,), True),
    "before": ("before", (_LAST,), False),
    "between": ("between", (_DAY, _LAST), False),
    "between_on": ("between", (_DAY, _LAST), True),
    "notbetween_on": ("notbetween", (_DAY, _LAST), True),
    "month": ("month", (), False),
    "december": ("december", (), False),
}
# case: (base, its date filter: the kind, its dates, whole days) or (base, a filter of
# pivot_filter's, None, None)
CASES: dict[str, tuple[str, Any, Any, Any]] = {
    **{f"{base}_{name}": (base, *spec) for base in BASES for name, spec in _OWN.items()
       if base in ("rc", "d", "dc") or name in ("ne_on", "between_on", "month", "december")},
    "ri_top": ("ri", _top("When", "count", 1), None, None),
    "d_top": ("d", _top("When", "count", 2), None, None),
    "d_gt": ("d", F("When", "valueGreaterThan", 9000, measure=0), None, None),
    "d_label": ("d", F("When", "captionBeginsWith", "T"), None, None),
    "d_label_12": ("d", F("When", "captionBeginsWith", "12"), None, None),
    "d_label_2026": ("d", F("When", "captionBeginsWith", "2026"), None, None),
    "d_label_slash": ("d", F("When", "captionContains", "/"), None, None),
    "d_label_colon": ("d", F("When", "captionContains", ":"), None, None),
    "d_label_not": ("d", F("When", "captionNotEqual", "T"), None, None),
    "d_label_less": ("d", F("When", "captionLessThan", "U"), None, None),
    "dc_top": ("dc", _top("When", "count", 1), None, None),
}  # fmt: skip


def build(path: Path) -> None:
    """The source workbook: ``RECORDS`` on ``Data`` and an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(FIELDS))
    for r, record in enumerate(RECORDS, 2):
        data.append(list(record))
        data.cell(r, 2).number_format = "yyyy-mm-dd hh:mm"
    wb.create_sheet("Pivot")
    wb.save(path)


def filter_of(case: str) -> str:
    """The case's ``filter`` element."""
    _, kind, dates, whole = CASES[case]
    if dates is None:  # pivot_filter's form: When's index here is Name's there
        return plain_filter("name", ("Name", *kind[1:]), 1)
    if kind in RELATIVE:
        type_ = RELATIVE[kind][0]
        inner = f'<dynamicFilter type="{type_}"/>'
    else:
        type_, _, operators = COMPARISONS[kind]
        conditions = "".join(
            "<customFilter" + (f' operator="{op}"' if op else "") + f' val="{serial(when)!r}"/>'
            for op, when in zip(operators, dates, strict=True)
        )
        both = ' and="1"' if kind == "between" else ""
        inner = f"<customFilters{both}>{conditions}</customFilters>"
    return (
        f'<filter fld="1" type="{type_}" evalOrder="-1" id="1"><autoFilter ref="A1">'
        f'<filterColumn colId="0">{inner}</filterColumn></autoFilter>{_whole_day(whole)}</filter>'
    )


def case_file(case: str, path: Path) -> None:
    """The case's base with its filter."""
    book = _Book(TEMPLATES / f"{CASES[case][0]}.xlsx")
    _add_filters(book, _TABLE, [filter_of(case)], None)
    book.save(path)


def rows(case: str, copy: Path) -> list[str]:
    """``pivot_citem``'s rows of a copy, and its ``filters`` part as Excel rewrote it."""
    out = citem_rows(case, copy)
    with zipfile.ZipFile(copy) as z:
        table = z.read(_TABLE).decode("utf-8")
    m = re.search(r"<filters\b.*?</filters>", table, re.S)
    return [*out, f"{case}\tfilters\t\t\t{(m[0] if m else '')!r}"]


# Excel for Windows --------------------------------------------------------------------------


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each base's table, adds its items and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for base in only or BASES:
            spec, added = BASES[base]
            file = f"{base}.xlsx"
            files[file] = Path(tmp) / file
            build(files[file])
            steps: list[dict[str, object]] = [
                {"op": "open"},
                {"op": "pivot_table", "source": f"Data!A1:C{len(RECORDS) + 1}",
                 "destination": "Pivot!A3", "name": "PT", **spec,
                 "values": [{"field": "Qty", "function": "sum"}]},
                *(
                    {**_insert(cell, name, formula), "id": f"add_{k}"}
                    for k, (cell, (_, name, formula)) in enumerate(added, 1)
                ),
                {"op": "save_as", "name": f"{base}.built.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]  # fmt: skip
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: the bases built", workbooks)
        return _write_job(out / job_id, manifest, files)


def templates(result: Path) -> None:
    """The bases job's copies, stripped, as the templates."""
    from capture.strip import strip

    TEMPLATES.mkdir(parents=True, exist_ok=True)
    for base in BASES:
        copy = result / "artifacts" / f"{base}.built.xlsx"
        if copy.exists():
            strip(copy, TEMPLATES / f"{base}.xlsx")
            print(TEMPLATES / f"{base}.xlsx")


def job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Each case's workbook opened, refreshed, a copy saved."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for case in only or CASES:
            file = f"{case}.xlsx"
            files[file] = Path(tmp) / file
            case_file(case, files[file])
            steps = [
                {"op": "open"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each case refreshed", workbooks)
        return _write_job(out / job_id, manifest, files)


def refresh_day(body: Sequence[str]) -> str:
    """A day of the month the relative filters counted from, as Excel wrote it (``val``)."""
    for row in body:
        m = re.search(r'type=\\?"thisMonth\\?" val=\\?"(\d+)', row)
        if m:
            return (dt.date(1899, 12, 30) + dt.timedelta(days=int(m[1]))).isoformat()
    raise SystemExit("no month of the refresh: no thisMonth filter has a val")


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_citem_dates.tsv`` and its manifest; a case Excel does not
    open or refresh is a row of kind ``error``."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    books = {w["file"].removesuffix(".xlsx"): w["steps"] for w in outcome["workbooks"]}
    body = []
    for case in CASES:
        failed = next((s for s in books[case][:2] if s["status"] != "ok"), None)
        if failed is not None:
            body.append(f"{case}\terror\t{failed['op']}\t\t")
        else:
            body += rows(case, result / "artifacts" / f"{case}.saved.xlsx")
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_citem_dates_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy",
        f"# refreshed in the month of: {refresh_day(body)}",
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
    """Excel for Mac's refresh of each case: ``pivot_citem_dates_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src, copy = (CONTAINER / f"xlrecalc_pq_{case}{end}.xlsx" for end in ("", "_saved"))
        for p in (src, copy):
            p.unlink(missing_ok=True)
        case_file(case, src)
        got = osascript(str(script), str(src), str(copy))
        if got.startswith(("error at open", "error at refresh")):
            op = "open" if got.startswith("error at open") else "refresh_pivot"
            body.append(f"{case}\terror\t{op}\t\t")
        elif not got.startswith("ok"):
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        else:
            body += rows(case, copy)
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        f"# refreshed in the month of: {refresh_day(body)}",
        "# generator: capture/pivot_citem_dates_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_citem_dates_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of each case")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the bases")
    jobbing = _cli.action(actions, "job", "write the Windows job that refreshes each case")
    for action, what in ((basing, "BASE"), (jobbing, "CASE")):
        action.add_argument("job", metavar="JOB")
        action.add_argument("out", type=Path, metavar="OUT")
        action.add_argument("only", nargs="*", metavar=what)
    templating = _cli.action(actions, "templates", "the bases job's copies as the templates")
    templating.add_argument("result", type=Path, metavar="RESULT")
    reading = _cli.action(actions, "read", "read the Windows job's result into the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac()
    elif args.action == "bases":
        print(bases_job(args.job, args.out, args.only))
    elif args.action == "templates":
        templates(args.result)
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
