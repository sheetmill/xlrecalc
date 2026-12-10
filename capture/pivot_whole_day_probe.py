"""Date filters by whole days and by the moment: what Excel's menus write and what a refresh keeps.

    uv run python -m capture.pivot_whole_day_probe made JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_whole_day_probe templates RESULT_DIR   # its copies, stripped
    uv run python -m capture.pivot_whole_day_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_whole_day_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_whole_day_probe mac                    # drives Excel for Mac

A date filter that compares with given days carries Excel's "Whole Days" choice (the object model's
``WholeDayFilter``) as a marker, ``<x15:pivotFilter useWholeDay="1"/>``; without it the dates are
compared with their times. The tables are ``pivot_filter``'s templates ``date`` (Sum of Amount by
Date) and ``dg`` (by Excel's default grouping of a date field, months), their source
(``RECORDS``) rewritten by ``EDITS`` to hold midnights and times from 2026-12-08 to 2026-12-10.

``MADE``: the table refreshed over those records, then a filter set by Excel for Windows itself (the
``made`` job), and a copy saved, which stripped is in ``tests/captures/pivot_whole_day_made/``:

- ``menu_*``: by a person's keys (the job format's ``press_keys``): the Row Labels cell's menu
  (Alt+Down), Date Filters, Custom Filter, a comparison chosen in the dialog's list, the dates
  typed, "Whole Days" left as the dialog opens (unticked, over dates with times and over whole days
  alike) or ticked (``_tick``); or a relative filter (Today ... All Dates in the Period, December);
- ``model_*``: by ``PivotFilters.Add2`` (``pivot_filter``), ``WholeDayFilter`` left out, or given
  (``_on``, ``_off``).

``CASES``: filters written in file form, in the form Excel gives the ones it makes, with the marker
(``_on``), without it (``_off``) or with ``useWholeDay="0"`` (``_zero``), the dates compared with at
midnight or with a time (``_timed``, ``_late``); on ``dg``, ``g_*``. The made copies are cases too
(``made:<name>``). Excel opens each, refreshes its pivot table, saves a copy, refreshes again and
saves another (Windows: ``refresh_pivot``; Mac: ``capture/pivot_refresh_only.applescript`` over the
file, then over its copy). ``rows`` reads what ``pivot_filter``'s does; a row ``again`` says the
second refresh's copy gives the same rows. ``press_keys``, ``pivot_filter`` and ``refresh_pivot``
are steps of the job format's version after the one ``capture/job.py`` cites.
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
from capture.pivot_filter_probe import _TABLE, HEADER, _add_filters, _records
from capture.pivot_filter_probe import RECORDS as FILTER_RECORDS
from capture.pivot_filter_probe import TEMPLATES as FILTER_TEMPLATES
from capture.pivot_filter_probe import rows as filter_rows
from capture.pivot_slicer_probe import _Book

NAME = "pivot_whole_day"
MADE_DIR = CAPTURES / "pivot_whole_day_made"
D = dt.datetime
EDITS: dict[int, dt.datetime] = {  # record: its Date
    4: D(2026, 12, 8, 10),
    6: D(2026, 12, 10, 8),
    7: D(2026, 12, 9, 15, 30, 1),
}
RECORDS = [
    (*r[:3], EDITS[k], *r[4:]) if k in EDITS else r for k, r in enumerate(FILTER_RECORDS)
]  # fmt: skip
_DAY1, _DAY2 = D(2026, 12, 8), D(2026, 12, 9)
_TIME1, _TIME2 = D(2026, 12, 8, 10), D(2026, 12, 9, 15, 30)
_LATE, _NEXT = D(2026, 12, 9, 23, 59), D(2026, 12, 10)


def serial(when: dt.datetime) -> int | float:
    """A moment's serial number (1900 date system), a whole day's an integer."""
    span = when - dt.datetime(1899, 12, 30)
    return span.days if not span.seconds else span.days + span.seconds / 86400


# The comparisons, in the dialog's list: the file's type, the object model's, its operators.
COMPARISONS: dict[str, tuple[str, str, tuple[str, ...]]] = {
    "eq": ("dateEqual", "specific_date", ("",)),
    "ne": ("dateNotEqual", "not_specific_date", ("notEqual",)),
    "before": ("dateOlderThan", "before", ("lessThan",)),
    "before_eq": ("dateOlderThanOrEqual", "before_or_equal_to", ("lessThanOrEqual",)),
    "after": ("dateNewerThan", "after", ("greaterThan",)),
    "after_eq": ("dateNewerThanOrEqual", "after_or_equal_to", ("greaterThanOrEqual",)),
    "between": ("dateBetween", "date_between", ("greaterThanOrEqual", "lessThanOrEqual")),
    "notbetween": ("dateNotBetween", "date_not_between", ("lessThan", "greaterThan")),
}
# The relative filters: the file's type, the menu's keys, the object model's type.
RELATIVE: dict[str, tuple[str, list[str], str]] = {
    "today": ("today", ["O"], "date_today"),
    "yesterday": ("yesterday", ["D"], "date_yesterday"),
    "tomorrow": ("tomorrow", ["T"], "date_tomorrow"),
    "week": ("thisWeek", ["H"], "date_this_week"),
    "month": ("thisMonth", ["S"], "date_this_month"),
    "ytd": ("yearToDate", ["A", "A", "\n"], "year_to_date"),
    "december": ("M12", ["P", "D"], "all_dates_in_period_december"),
}


def _criteria(name: str, timed: bool | str) -> tuple[dt.datetime, ...]:
    """The dates a comparison takes: both ends for a between, else the second.

    At midnight, with a time (``timed``), or ``"late"``: past other times of the same day.
    """
    if timed == "late":
        return (_TIME1, _NEXT) if "between" in name else (_LATE,)
    ends = (_TIME1, _TIME2) if timed else (_DAY1, _DAY2)
    return ends if "between" in name else ends[1:]


# Made by Excel: case -> ("menu", comparison, timed, ticked), ("menu", relative), or
# ("model", comparison or relative, WholeDayFilter or None when left out).
MADE: dict[str, tuple[Any, ...]] = {
    **{f"menu_{c}": ("menu", c, False, False) for c in COMPARISONS},
    **{f"menu_{c}_tick": ("menu", c, False, True) for c in COMPARISONS},
    **{f"menu_{c}_timed": ("menu", c, True, False) for c in ("eq", "before", "between")},
    **{f"menu_{c}_timed_tick": ("menu", c, True, True) for c in ("eq", "before", "between")},
    **{f"menu_{r}": ("menu", r) for r in RELATIVE},
    **{f"model_{k}": ("model", k, None) for k in (*COMPARISONS, *RELATIVE)},
    **{f"model_{k}_on": ("model", k, True) for k in ("eq", "between", "today", "december")},
    **{f"model_{k}_off": ("model", k, False) for k in ("eq", "between", "today", "december")},
}

# A case in file form: (template, comparison or relative, timed, marker: True, False or "0",
# the criterion's text in place of its serial's).
Case = tuple[str, str, bool | str, Any, str | None]
CASES: dict[str, Case | str] = {
    **{
        f"{c}{'_timed' if timed else ''}_{'on' if on else 'off'}": ("date", c, timed, on, None)
        for timed in (False, True)
        for c in COMPARISONS
        for on in (True, False)
    },
    **{
        f"{r}_{'on' if on else 'off'}": ("date", r, False, on, None)
        for r in RELATIVE
        for on in (True, False)
    },
    "eq_zero": ("date", "eq", False, "0", None),
    "between_zero": ("date", "between", False, "0", None),
    # 15:30 written with 15 digits, a little below the record's
    "eq_timed_15": ("date", "eq", True, False, "46365.6458333333"),
    "before_eq_timed_15": ("date", "before_eq", True, False, "46365.6458333333"),
    "after_timed_15": ("date", "after", True, False, "46365.6458333333"),
    **{f"g_{c}_off": ("dg", c, False, False, None) for c in COMPARISONS},
    "g_eq_timed_off": ("dg", "eq", True, False, None),
    "g_between_timed_off": ("dg", "between", True, False, None),
    "g_eq_on": ("dg", "eq", False, True, None),
    "g_between_timed_on": ("dg", "between", True, True, None),
    "g_today_off": ("dg", "today", False, False, None),
    "g_month_off": ("dg", "month", False, False, None),
    **{f"made_{name}": f"made:{name}" for name in MADE},
    **{
        f"{c}_late_{'on' if on else 'off'}": ("date", c, "late", on, None)
        for c in COMPARISONS
        for on in (True, False)
    },
    "g_before_timed_on": ("dg", "before", True, True, None),
    "g_after_eq_timed_on": ("dg", "after_eq", True, True, None),
}


def _whole_day(marker: object) -> str:
    if marker is False:
        return ""
    return (
        '<extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}" '
        'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
        f'<x15:pivotFilter useWholeDay="{marker if isinstance(marker, str) else 1}"/>'
        "</ext></extLst>"
    )


def filter_xml(case: Case) -> str:
    """A case's ``filter`` element, as Excel writes the ones it makes."""
    _, kind, timed, marker, text = case
    if kind in RELATIVE:
        type_, inner = RELATIVE[kind][0], f'<dynamicFilter type="{RELATIVE[kind][0]}"/>'
    else:
        type_, _, operators = COMPARISONS[kind]
        conditions = "".join(
            f"<customFilter{f' operator={chr(34)}{op}{chr(34)}' if op else ''} "
            f'val="{text or repr(serial(when))}"/>'
            for op, when in zip(operators, _criteria(kind, timed), strict=True)
        )
        both = ' and="1"' if kind == "between" else ""
        inner = f"<customFilters{both}>{conditions}</customFilters>"
    return (
        f'<filter fld="3" type="{type_}" evalOrder="-1" id="1"><autoFilter ref="A1">'
        f'<filterColumn colId="0">{inner}</filterColumn></autoFilter>'
        f"{_whole_day(marker)}</filter>"
    )


def _edited(template: str) -> _Book:
    book = _Book(FILTER_TEMPLATES / f"{template}.xlsx")
    _records(book, {f"D{k + 2}": serial(when) for k, when in EDITS.items()})
    return book


def case_file(case: str, path: Path) -> None:
    """A case's workbook before the refresh: its template edited and filtered, or Excel's own."""
    spec = CASES[case]
    if isinstance(spec, str):
        shutil.copyfile(MADE_DIR / f"{spec.removeprefix('made:')}.xlsx", path)
        return
    book = _edited(spec[0])
    _add_filters(book, _TABLE, [filter_xml(spec)], None)
    book.save(path)


def rows(case: str, copy: Path, again: Path) -> list[str]:
    """``pivot_filter``'s rows of a refresh's copy; whether the second refresh's are the same."""
    out = filter_rows(case, copy)
    second = filter_rows(case, again)
    out.append(f"{case}\tagain\t\t\t{'same' if second == out else second!r}")
    return out


# Excel for Windows --------------------------------------------------------------------------

_WAIT = {"wait": 1}


def _typed(when: dt.datetime) -> str:
    day = f"{when.month}/{when.day}/{when.year}"
    return day if when.time() == dt.time() else f"{day} {when:%H:%M}"


def _menu_keys(spec: tuple[Any, ...]) -> list[Any]:
    """The Row Labels cell's menu, Date Filters, then a relative filter or the dialog."""
    keys: list[Any] = [{"chord": ["alt", "down"]}, _WAIT, "D", _WAIT]
    if spec[1] in RELATIVE:
        for key in RELATIVE[spec[1]][1]:
            keys += [{"key": "enter"} if key == "\n" else key, _WAIT]
        return keys
    _, kind, timed, ticked = spec
    down = [{"key": "down"}] * (list(COMPARISONS).index(kind) + 1)  # the first goes into the list
    keys += ["F", _WAIT, _WAIT, {"key": "shift_tab"}, *down, _WAIT]
    for k, when in enumerate(_criteria(kind, timed)):  # past the calendar button to the next box
        keys += [*[{"key": "tab"}] * (2 if k else 1), _typed(when)]
    if ticked:  # past the calendar button to Whole Days
        keys += [{"key": "tab"}, {"key": "tab"}, {"key": "space"}]
    return [*keys, _WAIT, {"key": "enter"}, _WAIT]


def _made_step(name: str) -> dict[str, object]:
    spec = MADE[name]
    if spec[0] == "menu":
        return {"op": "press_keys", "id": name, "sheet": "Pivot", "select": "A3",
                "keys": _menu_keys(spec)}  # fmt: skip
    _, kind, whole = spec
    step: dict[str, object] = {"op": "pivot_filter", "id": name, "pivot": "PT", "field": "Date"}
    if kind in RELATIVE:
        step["type"] = RELATIVE[kind][2]
    else:
        step["type"] = COMPARISONS[kind][1]
        for k, when in enumerate(_criteria(kind, False), 1):
            step[f"value{k}"] = when.date().isoformat()
    if whole is not None:
        step["whole_day"] = whole
    return step


def made_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows refreshes the edited table, sets each filter and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for name in only or MADE:
            file = f"{name}.xlsx"
            files[file] = Path(tmp) / file
            _edited("date").save(files[file])
            steps = [
                {"op": "open"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                _made_step(name),
                {"op": "save_as", "name": f"{name}.made.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: date filters made by Excel", workbooks)
        return _write_job(out / job_id, manifest, files)


def templates(result: Path) -> None:
    """The made job's copies, stripped, into ``MADE_DIR``."""
    from capture.strip import strip

    MADE_DIR.mkdir(parents=True, exist_ok=True)
    for name in MADE:
        copy = result / "artifacts" / f"{name}.made.xlsx"
        if copy.exists():
            kind = MADE[name][1]
            expected = (RELATIVE[kind] if kind in RELATIVE else COMPARISONS[kind])[0]
            found = re.findall(r'<filter [^>]*?type="(\w+)"', _Book(copy).get(_TABLE))
            if found != [expected]:
                sys.exit(f"{name}: Excel set {found}, not {expected}")
            strip(copy, MADE_DIR / f"{name}.xlsx")
            print(MADE_DIR / f"{name}.xlsx")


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


def refresh_day(body: Sequence[str]) -> str:
    """The day of the refresh, as Excel wrote it in ``today_on``'s filter (``val``, a serial)."""
    for row in body:
        m = re.search(r'type=\\?"today\\?" val=\\?"(\d+)', row)
        if m and row.startswith("today_on\tfilters"):
            return (dt.date(1899, 12, 30) + dt.timedelta(days=int(m[1]))).isoformat()
    raise SystemExit("no refresh day: today_on's filter has no val")


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_whole_day.tsv`` and its manifest."""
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
        "# generator: capture/pivot_whole_day_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy, then refreshes it again and saves another",
        f"# refreshed on: {refresh_day(body)} (the day the relative date filters count from)",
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
    """Excel for Mac's refreshes of each case: ``pivot_whole_day_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        paths = [CONTAINER / f"xlrecalc_wd_{case}{end}.xlsx" for end in ("", "_saved", "_again")]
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
        f"# refreshed on: {refresh_day(body)} (the day the relative date filters count from)",
        "# generator: capture/pivot_whole_day_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   opened and refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_whole_day_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refreshes of each case")
    making = _cli.action(actions, "made", "write the Windows job in which Excel sets the filters")
    jobbing = _cli.action(actions, "job", "write the Windows job that refreshes each case")
    for action in (making, jobbing):
        action.add_argument("job", metavar="JOB")
        action.add_argument("out", type=Path, metavar="OUT")
        action.add_argument("only", nargs="*", metavar="CASE")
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
