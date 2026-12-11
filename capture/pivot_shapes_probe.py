"""Pivot tables in shapes other people's files have: report filters over several items, long sorts.

    uv run python -m capture.pivot_shapes_probe bases JOB_ID OUT_DIR [BASE...]  # Windows
    uv run python -m capture.pivot_shapes_probe templates RESULT_DIR  # its copies, stripped
    uv run python -m capture.pivot_shapes_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_shapes_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_shapes_probe mac                   # drives Excel for Mac

Excel for Windows builds the tables of ``BASES`` (``pivot_table``) over the records of ``SOURCES``;
the copies, stripped, are in ``tests/captures/pivot_shapes_templates/``. A case of ``CASES`` changes
one in file form: items of a report filter hidden (Select Multiple Items), over amounts of four
decimals whose last bits tell the order they are added in (``page_*``); the innermost of two row
fields, 160 items in each group and many of one total, sorted by the values (``ties_*``); a date, or
the blank, gone from a field of dates and a blank (``dates_*``); the innermost field's subtotals by
function where an item has records only under a hidden outer item (``inner_*``). Excel opens each,
refreshes the table and saves a copy (``refresh_pivot``, a step of the job format's version after
the one ``capture/job.py`` cites; Mac: ``capture/pivot_refresh_only.applescript``). ``rows`` reads
what ``pivot_options``' does.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import random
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
from capture.pivot_citem_probe import _calculated
from capture.pivot_filter_probe import _TABLE, HEADER
from capture.pivot_options_probe import patch, rows
from capture.pivot_slicer_probe import _Book

NAME = "pivot_shapes"
TEMPLATES = CAPTURES / "pivot_shapes_templates"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_DATA = "xl/worksheets/sheet1.xml"
Record = tuple[Any, ...]


def _pages() -> list[Record]:
    """Six items of each of two report filters, met out of order, over amounts of four decimals."""
    pick = random.Random(20261210)
    out: list[Record] = []
    for k in range(180):
        amount = round(pick.uniform(-900, 900), 4)
        out.append((f"P{pick.randrange(6)}", f"Q{pick.randrange(4)}", "RS"[k % 2],
                    2023 + pick.randrange(3), amount))  # fmt: skip
    return out


def _ties() -> list[Record]:
    """160 names in each of two groups, a name's total one of a dozen."""
    pick = random.Random(7)
    names = [f"N{k:03}" for k in range(160)]
    out: list[Record] = []
    for group in ("G1", "G2"):
        pick.shuffle(names)
        out += [(group, name, "Q0", 2023, float(pick.randrange(12) * 10)) for name in names]
    return out


_DAYS = [dt.datetime(2024, m, 10) for m in (1, 2, 3, 4)]
_DATES: list[Record] = [
    (day, "Q0", "RS"[r], 2023, float(2 ** (2 * k + r)))
    for k, day in enumerate([*_DAYS[:2], None, *_DAYS[2:]])
    for r in range(2)
]
_INNER: list[Record] = [
    ("A", "x", "R", 2023, 1.0), ("A", "y", "R", 2023, 2.0), ("B", "x", "R", 2023, 4.0),
    ("B", "z", "R", 2023, 8.0), ("C", "y", "S", 2023, 16.0), ("B", None, "S", 2023, 32.0),
]  # fmt: skip
FIELDS = ("Key", "Inner", "Row", "Year", "Amount")
SOURCES = {"pages": _pages(), "ties": _ties(), "dates": _DATES, "inner": _INNER}
_SUM = [{"field": "Amount", "function": "sum"}]
_FOUR = [{"field": "Amount", "function": f} for f in ("sum", "average", "count", "max")]
BASES: dict[str, tuple[str, dict[str, Any]]] = {
    "page": ("pages", {"filters": ["Key"], "rows": ["Row"], "columns": ["Year"], "values": _SUM}),
    "page_four": ("pages", {"filters": ["Key"], "rows": ["Row"], "values": _FOUR}),
    "page_two": ("pages", {"filters": ["Key", "Inner"], "rows": ["Row"], "columns": ["Year"],
                           "values": _SUM}),
    "page_nest": ("pages", {"filters": ["Key"], "rows": ["Row", "Inner"], "columns": ["Year"],
                            "values": _SUM}),
    "page_sums": ("pages", {"filters": ["Key"], "rows": ["Row", "Inner"], "columns": ["Year"],
                            "values": _SUM * 2}),
    "axis": ("pages", {"rows": ["Row"], "columns": ["Key"], "values": _SUM}),
    "ties": ("ties", {"rows": ["Key", "Inner"], "values": _SUM}),
    "dates": ("dates", {"rows": ["Key"], "columns": ["Row"], "values": _SUM}),
    "inner_page": ("inner", {"filters": ["Row"], "rows": ["Key", "Inner"], "values": _SUM}),
    "inner": ("inner", {"rows": ["Key", "Inner"], "columns": ["Row"], "values": _SUM}),
}  # fmt: skip
# a case: its table and the changes: items hidden by their places (a report filter's too), a sort
# by the values, the innermost subtotals by function, records' keys replaced by another's
CASES: dict[str, tuple[str, tuple[tuple[Any, ...], ...]]] = {
    "page_all": ("page", ()),
    "page_one": ("page", (("choose", "Key", 2),)),
    "page_some": ("page", (("hide", "Key", (1, 4)),)),
    "page_two_left": ("page", (("hide", "Key", (0, 2, 3, 5)),)),
    "page_one_left": ("page", (("hide", "Key", (0, 1, 2, 3, 5)),)),
    "page_four_all": ("page_four", ()),
    "page_four_some": ("page_four", (("hide", "Key", (0, 3)),)),
    "page_both_some": ("page_two", (("hide", "Key", (1,)), ("hide", "Inner", (2,)))),
    "page_first_some": ("page_two", (("hide", "Key", (1, 2)),)),
    "page_second_some": ("page_two", (("hide", "Inner", (0, 3)),)),
    "page_one_some": ("page_two", (("choose", "Key", 3), ("hide", "Inner", (1,)))),
    "page_nest_some": ("page_nest", (("hide", "Key", (2, 4)),)),
    "axis_all": ("axis", ()),
    "axis_some": ("axis", (("hide", "Key", (1, 4)),)),
    "ties_down": ("ties", (("sort", "Inner", "descending", 0, None),)),
    "ties_up": ("ties", (("sort", "Inner", "ascending", 0, None),)),
    "dates_same": ("dates", ()),
    "dates_date_gone": ("dates", (("gone", _DAYS[1], _DAYS[0]),)),
    "dates_blank_gone": ("dates", (("gone", None, _DAYS[0]),)),
    "dates_both_gone": ("dates", (("gone", None, _DAYS[0]), ("gone", _DAYS[3], _DAYS[0]))),
    "dates_date_new": ("dates", (("gone", _DAYS[1], dt.datetime(2024, 2, 25)),)),
    "inner_sum": ("inner", (("subtotals", "Inner", ["sum"]),)),
    "inner_hidden": ("inner", (("subtotals", "Inner", ["sum"]), ("hide", "Key", (1,)))),
    "inner_hidden_two": ("inner", (("subtotals", "Inner", ["sum", "countA"]),
                                   ("hide", "Key", (1,)))),
    "inner_hidden_column": ("inner", (("subtotals", "Inner", ["sum"]), ("hide", "Row", (1,)))),
    "inner_hidden_own": ("inner", (("subtotals", "Inner", ["sum"]), ("hide", "Inner", (2,)))),
    "inner_page_one": ("inner_page", (("subtotals", "Inner", ["sum"]), ("choose", "Row", 1))),
    "inner_label": ("inner", (("subtotals", "Inner", ["sum"]), ("label", "Key", "B"))),
    "inner_label_own": ("inner", (("subtotals", "Inner", ["sum"]), ("label", "Inner", "z"))),
    "inner_value": ("inner", (("subtotals", "Inner", ["sum"]), ("value", "Key", 20))),
    "axis_label": ("axis", (("label", "Key", "P1"),)),
    "axis_value": ("axis", (("value", "Key", 0),)),
    "axis_label_hidden": ("axis", (("hide", "Key", (4,)), ("label", "Key", "P1"))),
    "axis_value_hidden": ("axis", (("hide", "Key", (4,)), ("value", "Key", 0))),
    "page_label": ("page", (("hide", "Key", (1, 4)), ("label", "Row", "S"))),
    "page_label_year": ("page", (("hide", "Key", (1, 4)), ("label", "Year", "2024"))),
    "page_value_year": ("page", (("hide", "Key", (1, 4)), ("value", "Year", 0))),
    "page_errors": ("page_four", (("hide", "Key", (0, 3)), ("errors",))),
    "page_errors_all": ("page_four", (("errors",),)),
    "page_by_function": ("page_nest", (("hide", "Key", (2, 4)),
                                       ("subtotals", "Row", ["sum", "avg", "var"]))),
    "page_sorted": ("page_nest", (("hide", "Key", (2, 4)),
                                  ("sort", "Inner", "descending", 0, None))),
    "page_calculated": ("page_four", (("hide", "Key", (0, 3)), ("field", "Amount*3"))),
    "page_item": ("page", (("hide", "Key", (1, 4)), ("item", "Row", "T", "R-S"))),
    "nest_all": ("page_nest", ()),
    "nest_by_function": ("page_nest", (("subtotals", "Row", ["sum", "avg", "var"]),)),
    "nest_by_inner": ("page_nest", (("subtotals", "Inner", ["sum", "avg", "stdDev"]),)),
    "nest_by_year": ("page_nest", (("subtotals", "Year", ["sum", "varP"]),)),
    "page_by_inner": ("page_nest", (("hide", "Key", (2, 4)),
                                    ("subtotals", "Inner", ["sum", "avg", "stdDev"]))),
    "sums_calculated": ("page_sums", (("field", "Amount*3"),)),
    "sums_page_calculated": ("page_sums", (("hide", "Key", (2, 4)), ("field", "Amount*3"))),
    "four_calculated": ("page_four", (("field", "Amount*3"),)),
    "nest_deviation": ("page_nest", (("data_function", 0, "stdDev"),)),
    "nest_variance_page": ("page_nest", (("hide", "Key", (2, 4)), ("data_function", 0, "varp"))),
    "nest_average": ("page_nest", (("data_function", 0, "average"),)),
    "nest_product": ("page_nest", (("data_function", 0, "product"),)),
    "inner_value_own": ("inner", (("subtotals", "Inner", ["sum"]), ("value", "Inner", 3))),
    "inner_value_column": ("inner", (("subtotals", "Inner", ["sum"]), ("value", "Row", 20))),
    "inner_value_every": ("inner", (("subtotals", "Inner", ["sum"]), ("value", "Key", 0))),
    "inner_value_columns": ("inner", (("subtotals", "Inner", ["sum"]), ("value", "Row", 0),)),
    "item_all": ("page", (("item", "Row", "T", "R-S"),)),
    "axis_item": ("axis", (("hide", "Key", (1, 4)), ("item", "Row", "T", "R-S"))),
}  # fmt: skip


def records(case: str) -> list[Record]:
    """The records a case's refresh reads."""
    base, changes = CASES[case]
    moved = {c[1]: c[2] for c in changes if c[0] == "gone"}
    out = [(moved.get(r[0], r[0]), *r[1:]) for r in SOURCES[BASES[base][0]]]
    if ("errors",) in changes:  # two errors in each row field's item, of two kinds
        for k, error in ((20, "#N/A"), (21, "#REF!"), (150, "#DIV/0!"), (151, "#NUM!")):
            out[k] = (*out[k][:-1], error)
    return out


def build(path: Path, base: str) -> None:
    """The source workbook: the base's records on ``Data``, an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    for r, record in enumerate((FIELDS, *SOURCES[BASES[base][0]]), 1):
        data.append(list(record))
        if isinstance(record[0], dt.datetime):
            data.cell(r, 1).number_format = "yyyy-mm-dd"
    wb.create_sheet("Pivot")
    wb.save(path)


def _hide(book: _Book, name: str, places: Sequence[int]) -> None:
    text = book.get(_TABLE)
    found = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S))
    m = found[FIELDS.index(name)]
    element = m[0]
    items = [i.start() for i in re.finditer(r"<item x=", element)]
    for place in sorted(places, reverse=True):
        at = items[place]
        element = f'{element[:at]}<item h="1" {element[at + 6 :]}'
    if 'axis="axisPage"' in element and "multipleItemSelectionAllowed" not in element:
        head = '<pivotField multipleItemSelectionAllowed="1" '
        element = element.replace("<pivotField ", head, 1)
    book.put(_TABLE, text[: m.start()] + element + text[m.end() :])


def case_file(case: str, path: Path) -> None:
    """A case's workbook before the refresh."""
    base, changes = CASES[case]
    book = _Book(TEMPLATES / f"{base}.xlsx")
    for change in changes:
        kind, *args = change
        if kind == "hide":
            _hide(book, *args)
        elif kind == "choose":
            at = FIELDS.index(args[0])
            book.sub(_TABLE, f'<pageField fld="{at}"', f'<pageField fld="{at}" item="{args[1]}"')
        elif kind in ("label", "value"):  # not the item named; a total over the value
            name, value = args
            test, operator = (("captionNotEqual", "notEqual") if kind == "label"
                              else ("valueGreaterThan", "greaterThan"))  # fmt: skip
            extra = f'stringValue1="{value}"' if kind == "label" else 'iMeasureFld="0"'
            book.sub(
                _TABLE,
                r"(<pivotTableStyleInfo [^>]*/>)",
                rf'\1<filters count="1"><filter fld="{FIELDS.index(name)}" type="{test}" '
                rf'evalOrder="-1" id="1" {extra}><autoFilter ref="A1"><filterColumn colId="0">'
                rf'<customFilters><customFilter operator="{operator}" val="{value}"/>'
                r"</customFilters></filterColumn></autoFilter></filter></filters>",
            )
        elif kind == "field":  # the last data field over a calculated one
            added = f'<cacheField name="C" numFmtId="0" formula="{args[0]}" databaseField="0"/>'
            book.sub(_CACHE, r'<cacheFields count="5">(.*?)</cacheFields>',
                     rf'<cacheFields count="6">\1{added}</cacheFields>')  # fmt: skip
            field = '<pivotField dataField="1" dragToRow="0" dragToCol="0" dragToPage="0" '
            book.sub(_TABLE, r'<pivotFields count="5">(.*?)</pivotFields>',
                     rf'<pivotFields count="6">\1{field}showAll="0"/></pivotFields>')  # fmt: skip
            book.sub(_TABLE, r'fld="4"([^>]*/>)</dataFields>', r'fld="5"\1</dataFields>')
        elif kind == "item":
            cache, table = _calculated(book.get(_CACHE), book.get(_TABLE), [tuple(args)], FIELDS)
            book.put(_CACHE, cache)
            book.put(_TABLE, table)
        elif kind not in ("gone", "errors"):
            book.put(_TABLE, patch(book.get(_TABLE), [change], FIELDS))
    old = SOURCES[BASES[base][0]]
    styled = re.search(r'<c r="A2"( s="\d+")', book.get(_DATA))
    for r, (was, now) in enumerate(zip(old, records(case), strict=True), 2):
        if isinstance(now[4], str):
            error = f'<c r="E{r}" t="e"><v>{now[4]}</v></c>'
            book.sub(_DATA, rf'<c r="E{r}"[^>]*>.*?</c>', error)
        if was[0] != now[0]:
            days = (now[0] - dt.datetime(1899, 12, 30)).days
            assert styled is not None
            cell = f'<c r="A{r}"{styled[1]}><v>{days}</v></c>'
            text = re.sub(rf'<c r="A{r}"[^>]*?(?:/>|>.*?</c>)', "", book.get(_DATA), flags=re.S)
            book.put(_DATA, text)
            book.sub(_DATA, rf'(<row r="{r}"[^>]*>)', rf"\g<1>{cell}")
    book.save(path)


# Excel for Windows --------------------------------------------------------------------------


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each table and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for base in only or BASES:
            file = f"{base}.xlsx"
            files[file] = Path(tmp) / file
            build(files[file], base)
            steps = [
                {"op": "open"},
                {"op": "pivot_table", "source": f"Data!A1:E{len(SOURCES[BASES[base][0]]) + 1}",
                 "destination": "Pivot!A5", "name": "PT", **BASES[base][1]},
                {"op": "save_as", "name": f"{base}.built.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]  # fmt: skip
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: the tables built", workbooks)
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
    """Each case's workbook opened, its table refreshed, a copy saved."""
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


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_shapes.tsv`` and its manifest."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    body = [r for case in CASES for r in rows(case, result / "artifacts" / f"{case}.saved.xlsx")]
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_shapes_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy",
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
    """Excel for Mac's refresh of each case: ``pivot_shapes_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        source, copy = (CONTAINER / f"xlrecalc_ph_{case}{end}.xlsx" for end in ("", "_saved"))
        for p in (source, copy):
            p.unlink(missing_ok=True)
        case_file(case, source)
        got = osascript(str(script), str(source), str(copy))
        if not got.startswith("ok"):
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += rows(case, copy)
        for p in (source, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_shapes_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_shapes_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of each case")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the tables")
    basing.add_argument("job", metavar="JOB")
    basing.add_argument("out", type=Path, metavar="OUT")
    basing.add_argument("only", nargs="*", metavar="BASE")
    copying = _cli.action(actions, "templates", "the bases job's copies as the templates")
    copying.add_argument("result", type=Path, metavar="RESULT")
    jobbing = _cli.action(actions, "job", "write the Windows job that refreshes each case")
    jobbing.add_argument("job", metavar="JOB")
    jobbing.add_argument("out", type=Path, metavar="OUT")
    jobbing.add_argument("only", nargs="*", metavar="CASE")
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
