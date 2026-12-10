"""Fields moved on a pivot table that exists: the order of one without items, and values shown
relative to one that is gone.

    uv run python -m capture.pivot_moved_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_moved_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_moved_probe mac [CASE...]                 # drives Excel for Mac

The tables are ``pivot_options``' templates (``tests/captures/pivot_option_templates/``), some with
their definition changed in file form (its ``patch``, a sort, a hidden item or a value filter) and
their source rewritten, its first-seen order unlike the sorted one (``SOURCES``). A case of
``CASES`` then takes steps in Excel: a refresh, which alone reads the rewritten source; a field
taken off the table, or moved to the rows, the columns or the report filters; a value field taken
off or added. A copy is saved, the table refreshed and another copy saved.

- ``n_*``: a field new to the table. ``e_*``: one a refresh emptied while it was off the table
  (Excel drops its items), back again. ``k_*``: one back with no refresh between, its items kept.
- ``s_*``: a value shown relative to a field (each form of Show Values As that takes one) that then
  leaves the rows or the columns, for nowhere or for the report filters, and comes back.
- ``d_*``: a value field taken off, with the sort, the filter or the form it had.
- ``t_*``: totals of amounts whose sum depends on the order they are added in, in its last bits:
  one value field or two, cells of one record or several, items collapsed.

Windows: ``pivot_settings``, ``press_keys`` (a value field is taken off from its label's menu) and
``refresh_pivot``, steps of the job format's version after the one ``capture/job.py`` cites; Mac:
``capture/pivot_moved.applescript``. ``rows`` reads what ``pivot_options``' does and the page
fields (``pages``); a row ``again`` says the second copy gives the same.
"""

from __future__ import annotations

import datetime as dt
import hashlib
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
from capture.pivot_options_probe import HEADER, PREV, RECORDS, TEMPLATES, fields_of, patch
from capture.pivot_options_probe import SOURCES as TEMPLATE_SOURCES
from capture.pivot_options_probe import rows as option_rows
from capture.pivot_slicer_probe import _Book

NAME = "pivot_moved"
_TABLE = "xl/pivotTables/pivotTable1.xml"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_DATA = "xl/worksheets/sheet1.xml"
D = dt.datetime


def _by_product(values: dict[str, Any]) -> list[tuple[Any, ...]]:
    return [(r, values[p], y, a) for r, p, y, a in RECORDS]


_KINDS: list[Any] = [  # Product by record, in mx: C's cells are dates, and stay so
    "b", "b", 10.0, D(2024, 3, 1), True, True, "a", 2.5, "#N/A", D(2023, 5, 5), False, None,
    "#DIV/0!", D(2023, 5, 5), D(2024, 3, 1),
]  # fmt: skip
_DECIMALS = [  # amounts whose sum's last bits depend on the order they are added in
    0.1,
    1234.56,
    0.7,
    98.37,
    -3.3,
    1e-05,
    77.77,
    1000000.1,
    0.3,
    2.2,
    -0.9,
    5.55,
    12345.678,
    0.2,
    31.4159,
]
SOURCES: dict[str, list[tuple[Any, ...]]] = {
    "text": _by_product({"A": "pear", "B": "Fig", "C": "apple", "D": "date"}),
    "months": _by_product({"A": "Mar", "B": "Jan", "C": "apple", "D": "Feb"}),
    "numbers": _by_product({"A": 10.0, "B": -3.0, "C": 2.5, "D": 7.0}),
    "dates": _by_product(
        {"A": D(2024, 12, 31), "B": D(2023, 1, 5), "C": D(2024, 2, 29), "D": D(2023, 6, 1)}
    ),
    "kinds": [(r[0], k, *r[2:]) for r, k in zip(RECORDS, _KINDS, strict=True)],
    "decimals": [(*r[:3], a) for r, a in zip(RECORDS, _DECIMALS, strict=True)],
    "more": [  # B gone, two new ones, E before AA
        (r, {"B": "E" if y == 2023 else "AA"}.get(p, p), y, a) for r, p, y, a in RECORDS
    ],
}
"""The records written over a template's, read by a case's first refresh."""

Step = tuple[str, ...]
R: Step = ("refresh",)


def _hide(field: str) -> Step:
    return ("hide", field)


_PROD = _hide("Product")


def _shown(form: str, field: str, item: int | None = None, d: int = 0) -> tuple[Any, ...]:
    return ("show", d, form, field, item)


_GT = ("value_filter", "Region", "valueGreaterThan", 60, 0)
_SUM_OF, _COUNT_OF = "Sum of Amount", "Count of Amount2"
# a case: (template, its records rewritten or None, changes in file form, steps in Excel)
CASES: dict[str, tuple[str, str | None, list[tuple[Any, ...]], list[Step]]] = {
    "n_rows": ("mn", None, [], [("rows", "Region")]),
    "n_cols": ("mn", None, [], [("columns", "Region")]),
    "n_filters": ("mn", None, [], [("filters", "Region")]),
    "n_rows_refreshed": ("mn", "numbers", [], [R, ("rows", "Region")]),
    "n_two": ("mn", None, [], [_hide("Year"), ("rows", "Region"), ("columns", "Year")]),
    "e_text_rows": ("rc", "text", [], [R, _PROD, R, ("rows", "Product")]),
    "e_text_cols": ("rc", "text", [], [R, _PROD, R, ("columns", "Product")]),
    "e_text_filters": ("rc", "text", [], [R, _PROD, R, ("filters", "Product")]),
    "e_same_source": ("rc", None, [], [_hide("Region"), R, ("rows", "Region")]),
    "e_one_refresh": ("rc", "text", [], [_PROD, R, ("rows", "Product")]),
    "e_months_rows": ("rc", "months", [], [R, _PROD, R, ("rows", "Product")]),
    "e_numbers_rows": ("mn", "numbers", [], [R, _PROD, R, ("rows", "Product")]),
    "e_numbers_cols": ("mn", "numbers", [], [R, _PROD, R, ("columns", "Product")]),
    "e_numbers_filters": ("mn", "numbers", [], [R, _PROD, R, ("filters", "Product")]),
    "e_dates_rows": ("md", "dates", [], [R, _PROD, R, ("rows", "Product")]),
    "e_dates_cols": ("md", "dates", [], [_PROD, R, ("columns", "Product")]),
    "e_kinds_rows": ("mx", "kinds", [], [R, _PROD, R, ("rows", "Product")]),
    "e_kinds_cols": ("mx", "kinds", [], [_PROD, R, ("columns", "Product")]),
    "e_kinds_filters": ("mx", "kinds", [], [R, _PROD, R, ("filters", "Product")]),
    "e_descending": ("rc", "text", [("sorted", "Product", "descending")],
                     [R, _PROD, R, ("rows", "Product")]),
    "e_by_value": ("rc", "text", [("sort", "Product", "descending", 0, None)],
                   [R, _PROD, R, ("rows", "Product")]),
    "e_hidden": ("rc", None, [("hidden", "Product", 1)], [_PROD, R, ("rows", "Product")]),
    "k_text": ("rc", "text", [], [R, _PROD, ("rows", "Product")]),
    "k_numbers_cols": ("mn", "numbers", [], [R, _PROD, ("columns", "Product")]),
    "k_hidden": ("rc", None, [("hidden", "Product", 1)], [_PROD, ("rows", "Product")]),
    "k_then_new": ("rc", "more", [], [_PROD, ("rows", "Product"), R]),
    "s_difference": ("rc", None, [_shown("difference", "Region", 0)], [R, _hide("Region")]),
    "s_percent": ("rc", None, [_shown("percent", "Region", 0)], [R, _hide("Region")]),
    "s_percent_diff": ("rc", None, [_shown("percentDiff", "Region", 0)], [R, _hide("Region")]),
    "s_running": ("rc", None, [_shown("runTotal", "Region")], [R, _hide("Region")]),
    "s_pct_running": ("rc", None, [_shown("percentOfRunningTotal", "Region")],
                      [R, _hide("Region")]),
    "s_rank_up": ("rc", None, [_shown("rankAscending", "Region")], [R, _hide("Region")]),
    "s_rank_down": ("rc", None, [_shown("rankDescending", "Region")], [R, _hide("Region")]),
    "s_parent": ("rc", None, [_shown("percentOfParent", "Region")], [R, _hide("Region")]),
    "s_previous": ("rc", None, [_shown("difference", "Product", PREV)], [R, _PROD]),
    "s_difference_filters": ("rc", None, [_shown("difference", "Region", 0)],
                             [R, ("filters", "Region")]),
    "s_running_filters": ("rc", None, [_shown("runTotal", "Product")],
                          [R, ("filters", "Product")]),
    "s_parent_filters": ("rc", None, [_shown("percentOfParent", "Year")],
                         [R, ("filters", "Year")]),
    "s_rank_year": ("rc", None, [_shown("rankDescending", "Year")], [R, _hide("Year")]),
    "s_count": ("rc", None, [_shown("percent", "Product", 1, 1)], [R, _PROD]),
    "s_errors": ("fe", None, [_shown("difference", "Product", 0),
                              _shown("percentOfRunningTotal", "Product", None, 1)], [R, _PROD]),
    "s_empty_cells": ("e4", None, [_shown("percent", "Product", 0)], [R, _PROD]),
    "s_outer_column": ("e4", None, [_shown("runTotal", "Channel")], [R, _hide("Channel")]),
    "s_by_function": ("rc", None, [("subtotals", "Region", ["sum", "max"]),
                                   ("subtotals", "Year", ["sum"]),
                                   _shown("difference", "Year", 0)], [R, _hide("Year")]),
    "s_function_cross": ("e4", None, [("subtotals", "Region", ["sum", "max"]),
                                      ("subtotals", "Year", ["sum"]),
                                      _shown("runTotal", "Product")], [R, _PROD]),
    "s_sorted": ("rc", None, [_shown("difference", "Product", 0),
                              ("sort", "Region", "descending", 0, None)], [R, _PROD]),
    "s_sorted_previous": ("rc", None, [_shown("difference", "Product", PREV),
                                       ("sort", "Region", "descending", 0, None)], [R, _PROD]),
    "s_filtered": ("rc", None, [_shown("difference", "Product", 0), _GT], [R, _PROD]),
    "s_back": ("rc", None, [_shown("difference", "Region", 1)],
               [R, _hide("Region"), ("rows", "Region")]),
    "s_back_emptied": ("rc", None, [_shown("difference", "Region", 1)],
                       [_hide("Region"), R, ("rows", "Region")]),
    "d_first": ("rc", None, [], [R, ("drop", _SUM_OF)]),
    "d_second": ("rc", None, [_shown("difference", "Region", 0)], [R, ("drop", _COUNT_OF)]),
    "d_shown_again": ("rc", None, [_shown("difference", "Region", 0)],
                      [R, ("drop", _SUM_OF), ("add", "Amount")]),
    "d_sorted": ("rc", None, [("sort", "Region", "descending", 0, None)],
                 [R, ("drop", _SUM_OF)]),
    "d_sorted_other": ("rc", None, [("sort", "Region", "descending", 1, None)],
                       [R, ("drop", _SUM_OF)]),
    "d_filtered": ("rc", None, [_GT], [R, ("drop", _SUM_OF)]),
    "s_errors_all": ("fe", None, [
        _shown("percent", "Product", 0), _shown("rankDescending", "Product", None, 1),
        _shown("percentDiff", "Product", 0, 2), _shown("runTotal", "Product", None, 3),
        _shown("rankAscending", "Product", None, 4), _shown("percentOfParent", "Product", None, 5),
    ], [R, _PROD]),
    "t_one": ("r1", "decimals", [], [R, _PROD]),
    "t_one_nested": ("r1", "decimals", [], [R]),
    "t_one_columns": ("c1", "decimals", [], [R]),
    "t_one_total": ("r1", "decimals", [], [R, _PROD, _hide("Region")]),
    "t_count": ("rc", "decimals", [], [R, _PROD]),
    "t_count_nested": ("rc", "decimals", [], [R]),
    "t_count_columns": ("cc", "decimals", [], [R]),
    "t_count_total": ("rc", "decimals", [], [R, _PROD, _hide("Region")]),
    "t_two_sums": ("rc", "decimals", [("data_function", 1, "sum")], [R, _PROD]),
    "t_max": ("rc", "decimals", [("data_function", 1, "max")], [R, _PROD]),
    "t_average": ("rc", "decimals", [("data_function", 1, "average")], [R, _PROD]),
    "t_count_numbers": ("rc", "decimals", [("data_function", 1, "countNums")], [R, _PROD]),
    "t_two_sums_nested": ("rc", "decimals", [("data_function", 1, "sum")], [R]),
    "t_no_columns": ("rc", "decimals", [], [R, _PROD, _hide("Year")]),
    "t_no_columns_nested": ("rc", "decimals", [], [R, _hide("Year")]),
    "t_collapsed": ("rc", None, [("collapsed", "Region", 0)], [R]),
    "t_collapsed_all": ("rc", "decimals", [("collapsed", "Region", 0), ("collapsed", "Region", 1),
                                           ("collapsed", "Region", 2)], [R]),
    "t_collapsed_one": ("r1", "decimals", [("collapsed", "Region", 0),
                                           ("collapsed", "Region", 2)], [R]),
    "t_one_no_columns_nested": ("r1", "decimals", [], [R, _hide("Year")]),
}  # fmt: skip


def records(case: str) -> list[tuple[Any, ...]]:
    """The records a case's refresh reads (an error as its text)."""
    base, source, _, _ = CASES[case]
    return SOURCES[source] if source else list(TEMPLATE_SOURCES.get(base, RECORDS))


def _rewritten(xml: str, new: Sequence[tuple[Any, ...]]) -> str:
    """The sheet's Product cells (column B) rewritten, or the amounts (D), each in its style."""
    for r, record in enumerate(new, 2):
        value = record[3]
        m = re.search(rf'(<c r="D{r}"[^>]*>)<v>([^<]*)</v>', xml)
        if m is not None and isinstance(value, float) and float(m[2]) != value:
            xml = xml[: m.start()] + f"{m[1]}<v>{value!r}</v>" + xml[m.end() :]
        value = record[1]
        m = re.search(rf'<c r="B{r}"([^>]*?)(?:/>|>.*?</c>)', xml, re.S)
        assert m is not None
        style = re.search(r'\bs="\d+"', m[1])
        s = f" {style[0]}" if style else ""
        if value is None:
            cell = ""
        elif isinstance(value, bool):
            cell = f'<c r="B{r}"{s} t="b"><v>{int(value)}</v></c>'
        elif isinstance(value, dt.datetime):
            cell = f'<c r="B{r}"{s}><v>{(value - D(1899, 12, 30)).days}</v></c>'
        elif isinstance(value, str) and value.startswith("#"):
            cell = f'<c r="B{r}"{s} t="e"><v>{value}</v></c>'
        elif isinstance(value, str):
            cell = f'<c r="B{r}"{s} t="inlineStr"><is><t>{value}</t></is></c>'
        else:
            cell = f'<c r="B{r}"{s}><v>{value!r}</v></c>'
        xml = xml[: m.start()] + cell + xml[m.end() :]
    return xml


def _field(xml: str, names: tuple[str, ...], name: str, edit: Any) -> str:
    found = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", xml, re.S))
    m = found[names.index(name)]
    new = edit(m[0])
    assert new != m[0]
    return xml[: m.start()] + new + xml[m.end() :]


def case_file(case: str, path: Path) -> None:
    """A case's workbook before its steps."""
    base, source, changes, _ = CASES[case]
    names = fields_of(base)
    book = _Book(TEMPLATES / f"{base}.xlsx")
    if source:
        book.put(_DATA, _rewritten(book.get(_DATA), SOURCES[source]))
    own = {"sorted", "hidden", "collapsed", "value_filter"}
    xml = patch(book.get(_TABLE), [c for c in changes if c[0] not in own], names)
    for kind, name, *args in (c for c in changes if c[0] in own):
        if kind == "sorted":
            head = f'<pivotField sortType="{args[0]}" '
            xml = _field(xml, names, name, lambda e, h=head: e.replace("<pivotField ", h, 1))
        elif kind in ("hidden", "collapsed"):
            x = f'<item x="{args[0]}"/>'
            flag = 'h="1"' if kind == "hidden" else 'sd="0"'
            h = f'<item {flag} x="{args[0]}"/>'
            xml = _field(xml, names, name, lambda e, x=x, h=h: e.replace(x, h, 1))
        else:
            test, value, measure = args
            head = '<pivotField measureFilter="1" '
            xml = _field(xml, names, name, lambda e, h=head: e.replace("<pivotField ", h, 1))
            xml, n = re.subn(
                r"(<pivotTableStyleInfo [^>]*/>)",
                rf'\1<filters count="1"><filter fld="{names.index(name)}" type="{test}" '
                rf'evalOrder="-1" id="1" iMeasureFld="{measure}"><autoFilter ref="A1">'
                '<filterColumn colId="0"><customFilters><customFilter operator="greaterThan" '
                rf'val="{value}"/></customFilters></filterColumn></autoFilter></filter></filters>',
                xml,
            )
            assert n == 1
    book.put(_TABLE, xml)
    book.put(_CACHE, re.sub(r' refreshedBy="[^"]*"', "", book.get(_CACHE)))
    book.save(path)


def rows(case: str, copy: Path, again: Path) -> list[str]:
    """``pivot_options``' rows of the moved table's copy and its page fields; whether the
    refresh's are the same."""

    def read_copy(path: Path) -> list[str]:
        pages = re.findall(r"<pageField\b[^>]*>", _Book(path).get(_TABLE))
        return [*option_rows(case, path), f"{case}\tpages\t\t\t{pages!r}"]

    out, second = read_copy(copy), read_copy(again)
    return [*out, f"{case}\tagain\t\t\t{'same' if second == out else second!r}"]


# Excel for Windows --------------------------------------------------------------------------

_REMOVE: list[object] = [{"key": "shift_f10"}, {"wait": 1}, "v", {"wait": 1}]  # "Remove ..."


def _job_steps(steps: Sequence[Step]) -> list[dict[str, object]]:
    """A case's steps in the job format's; a value field is dropped first, at its first label."""
    out: list[dict[str, object]] = []
    for what, *args in steps:
        if what == "refresh":
            out.append({"op": "refresh_pivot", "pivot": "PT", "how": "table"})
        elif what == "drop":
            cell = {_SUM_OF: "B5", _COUNT_OF: "C5"}[args[0]]
            out.append({"op": "press_keys", "sheet": "Pivot", "select": cell, "keys": _REMOVE})
        else:
            setting: dict[str, object] = (
                {"add_data_field": args[0], "function": "sum"}
                if what == "add"
                else {"field": args[0], "orientation": {"hide": "hidden"}.get(what, what)}
            )
            out.append({"op": "pivot_settings", "pivot": "PT", "settings": [setting]})
    return out


def job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Each case's workbook opened, its steps taken, a copy saved, the table refreshed, another."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for case in only or CASES:
            file = f"{case}.xlsx"
            files[file] = Path(tmp) / file
            case_file(case, files[file])
            steps = [
                {"op": "open"},
                *_job_steps(CASES[case][3]),
                {"op": "save_as", "name": f"{case}.moved.xlsx", "format": "xlsx"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.again.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: fields moved in each case", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_moved.tsv`` and its manifest."""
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
        body += rows(case, *(result / "artifacts" / f"{case}.{c}.xlsx" for c in ("moved", "again")))
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_moved_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook, moves",
        "#   its pivot table's fields and saves a copy, then refreshes the table and saves another",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


# Excel for Mac ------------------------------------------------------------------------------


def _mac(only: Sequence[str] = ()) -> None:
    """Excel for Mac's copies of each case: ``pivot_moved_mac.tsv``; of ``only`` some, no file."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_moved.applescript"
    body, failed = [], []
    for case in only or CASES:
        steps = CASES[case][3]
        print(case, flush=True)  # the case Excel was on, should it stop answering
        paths = [CONTAINER / f"xlrecalc_pm_{case}{end}.xlsx" for end in ("", "_moved", "_again")]
        for p in paths:
            p.unlink(missing_ok=True)
        case_file(case, paths[0])
        got = osascript(str(script), *map(str, paths), *("=".join(step) for step in steps))
        if got.startswith("ok"):
            body += rows(case, paths[1], paths[2])
        else:
            failed.append(f"{case}: {got}")
        for p in paths:
            p.unlink(missing_ok=True)
    if failed:
        raise SystemExit("Excel for Mac:\n" + "\n".join(failed))
    if only:
        print("\n".join(body))
        return
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_moved_probe.py (mac), capture/pivot_moved.applescript",
        "# method: each case's workbook opened, its pivot table's fields moved, a copy saved; the",
        "#   table refreshed, another saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_moved_probe", __doc__)
    driving = _cli.action(actions, "mac", "Excel for Mac's copies of each case")
    driving.add_argument("only", nargs="*", metavar="CASE")
    jobbing = _cli.action(actions, "job", "write the Windows job that takes each case's steps")
    jobbing.add_argument("job", metavar="JOB")
    jobbing.add_argument("out", type=Path, metavar="OUT")
    jobbing.add_argument("only", nargs="*", metavar="CASE")
    reading = _cli.action(actions, "read", "read the Windows job's result into the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac(args.only)
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
