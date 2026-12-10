"""Field filters on column fields, beside calculated items and on page fields.

    uv run python -m capture.pivot_filter_axes_probe bases JOB_ID OUT_DIR   # Windows
    uv run python -m capture.pivot_filter_axes_probe templates RESULT_DIR   # its copies, stripped
    uv run python -m capture.pivot_filter_axes_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_filter_axes_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_filter_axes_probe mac                    # drives Excel for Mac

``CASES``: filters written in file form as ``capture/pivot_filter_probe.py`` writes them. ``c_*``:
on a column field, alone, inside another, beside two data fields (the values field last on the
columns or first) and beside a filter on the row field, over ``pivot_filter``'s source and tables
built here (``BASES``; the stripped copies are in ``tests/captures/pivot_filter_axes_templates/``)
or ``pivot_filter``'s own. ``k_*``: beside calculated items, on their field or another, over
``capture/pivot_calc_probe.py``'s tables with the items written as ``capture/pivot_citem_probe.py``
writes them. ``e_*``: what a value filter leaves empty on the other axis, lines and items, for the
layout and for the value filters after it. ``p_*``: on a page field. Excel opens each, refreshes its
pivot table (Windows: ``refresh_pivot``; Mac: ``capture/pivot_refresh_only.applescript``) and saves
a copy, from which ``rows`` reads what ``pivot_filter``'s does; a case Excel does not open, or does
not refresh, is a row of kind ``error``.

``ATTEMPTS``, on Windows alone: the ways a person or a macro might give a page field a filter:
``PivotFilters.Add2`` on one (``pivot_filter``), and a row field given a filter and then moved to
the report filters (``pivot_settings``). A row ``attempt`` holds each step's outcome and the
filters the field has after it; the copy's ``filters`` follow. ``press_keys``, ``pivot_filter``,
``pivot_settings`` and ``refresh_pivot`` are steps of the job format's version after the one
``capture/job.py`` cites.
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
from capture import pivot_citem_probe as ci
from capture import pivot_filter_probe as pf
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_calc_probe import FIELDS as CALC_FIELDS
from capture.pivot_filter_probe import HEADER, F, Spec, _add_filters, _hide, _top, build
from capture.pivot_slicer_probe import _Book

NAME = "pivot_filter_axes"
TEMPLATES = CAPTURES / "pivot_filter_axes_templates"
_TABLE = "xl/pivotTables/pivotTable1.xml"
_AMOUNT = {"field": "Amount", "function": "sum"}
_QTY = {"field": "Qty", "function": "sum"}
_FIRST: dict[str, object] = {"values_orientation": "columns", "values_position": 1}
# base: (its fields, its data fields, settings)
BASES: dict[str, tuple[dict[str, object], list[dict[str, str]], list[dict[str, object]]]] = {
    "cn": ({"rows": ["Cat"], "columns": ["Name"]}, [_AMOUNT], []),
    "cnn": ({"rows": ["Num"], "columns": ["Cat", "Name"]}, [_AMOUNT], []),
    "cn2": ({"rows": ["Cat"], "columns": ["Name"]}, [_AMOUNT, _QTY], []),
    "cnv": ({"rows": ["Cat"], "columns": ["Name"]}, [_AMOUNT, _QTY], [_FIRST]),
    "pn": ({"rows": ["Cat"], "filters": ["Name"]}, [_AMOUNT], []),
    "pd": ({"rows": ["Cat"], "filters": ["Date"]}, [_AMOUNT], []),
}
Items = list[tuple[str, str, str]]
EW = ("Region", "EW", "Region[East]+Region[West]")
D_AB = ("Item", "D", "Item[A]-Item[B]")
D_MUL = ("Item", "D", "Item[A]*Item[B]")


def _gt(field: str, v: float, measure: int = 0) -> Spec:
    return F(field, "valueGreaterThan", v, measure=measure)


# case: (template, calculated items, filters, changes); a change: ("hide", field, value),
# ("show_all", field), ("descending", field) or ("page", position)
Case = tuple[str, Items, list[Spec], list[tuple[Any, ...]]]
CASES: dict[str, Case] = {
    "c_gt": ("cn", [], [_gt("Name", 30)], []),
    "c_between": ("cn", [], [F("Name", "valueBetween", 20, 45, measure=0)], []),
    "c_top3": ("cn", [], [_top("Name", "count", 3)], []),
    "c_top6_tie": ("cn", [], [_top("Name", "count", 6)], []),
    "c_bottom2": ("cn", [], [_top("Name", "count", 2, False)], []),
    "c_percent50": ("cn", [], [_top("Name", "percent", 50)], []),
    "c_sum200": ("cn", [], [_top("Name", "sum", 200)], []),
    "c_label_value": (
        "cn",
        [],
        [F("Name", "captionBeginsWith", "a"), _top("Name", "count", 2)],
        [],
    ),
    "c_hidden": ("cn", [], [_top("Name", "count", 3)], [("hide", "Name", "Apple")]),
    "c_show_all": ("cn", [], [_top("Name", "count", 3)], [("show_all", "Name")]),
    "c_none": ("cn", [], [_gt("Name", 1000)], []),
    "c_inner_top1": ("cnn", [], [_top("Name", "count", 1)], []),
    "c_inner_top2": ("cnn", [], [_top("Name", "count", 2)], []),
    "c_inner_gt30": ("cnn", [], [_gt("Name", 30)], []),
    "c_outer_top1": ("cnn", [], [_top("Cat", "count", 1)], []),
    "c_outer_inner": ("cnn", [], [_top("Cat", "count", 1), _top("Name", "count", 2)], []),
    "c_inner_outer": ("cnn", [], [_top("Name", "count", 2), _top("Cat", "count", 1)], []),
    "c_two_first": ("cn2", [], [_top("Name", "count", 3)], []),
    "c_two_second": ("cn2", [], [_top("Name", "count", 3, measure=1)], []),
    "c_values_first": ("cnv", [], [_top("Name", "count", 3)], []),
    "c_values_first_qty": ("cnv", [], [_top("Name", "count", 3, measure=1)], []),
    "c_row_column": ("cols", [], [_top("Name", "count", 3), _top("Cat", "count", 1)], []),
    "c_column_row": ("cols", [], [_top("Cat", "count", 1), _top("Name", "count", 3)], []),
    "c_row_label": ("cn", [], [F("Cat", "captionEqual", "x"), _top("Name", "count", 3)], []),
    "c_row_column_cn": ("cn", [], [_gt("Cat", 245), _top("Name", "count", 3)], []),
    "c_column_row_cn": ("cn", [], [_top("Name", "count", 3), _gt("Cat", 245)], []),
    # beside calculated items: on their own field
    "k_label_e": ("r", [EW], [F("Region", "captionBeginsWith", "E")], []),
    "k_label_only": ("r", [EW], [F("Region", "captionEqual", "EW")], []),
    "k_label_w": ("r", [EW], [F("Region", "captionBeginsWith", "W")], []),
    "k_gt": ("r", [EW], [_gt("Region", 29)], []),
    "k_top1": ("r", [EW], [_top("Region", "count", 1)], []),
    "k_top2": ("r", [EW], [_top("Region", "count", 2)], []),
    "k_bottom2": ("r", [EW], [_top("Region", "count", 2, False)], []),
    "k_percent50": ("r", [EW], [_top("Region", "percent", 50)], []),
    "k_sum100": ("r", [EW], [_top("Region", "sum", 100)], []),
    "k_label_top": (
        "r",
        [EW],
        [F("Region", "captionNotEqual", "North"), _top("Region", "count", 2)],
        [],
    ),
    "k_chain": (
        "r",
        [EW, ("Region", "Z", "Region[EW]*2")],
        [F("Region", "captionNotEqual", "EW")],
        [],
    ),
    "k_position": (
        "r",
        [("Region", "P", "Region[1]*2"), ("Region", "Q", "Region[-1]*2")],
        [F("Region", "captionNotEqual", "East")],
        [],
    ),
    "k_position_top": ("r", [("Region", "P", "Region[1]*2")], [_top("Region", "count", 2)], []),
    "k_hidden": ("r", [EW], [_top("Region", "count", 2)], [("hide", "Region", "East")]),
    "k_descending": ("r", [EW], [_top("Region", "count", 2)], [("descending", "Region")]),
    # on another field
    "k_other_label": ("ri", [EW], [F("Item", "captionEqual", "A")], []),
    "k_other_label_rc": ("rc", [EW], [F("Item", "captionEqual", "A")], []),
    "k_inner_top1": ("ri", [EW], [_top("Item", "count", 1)], []),
    "k_inner_gt": ("ri", [EW], [_gt("Item", 16)], []),
    "k_outer_top2": ("ri", [D_AB], [_top("Region", "count", 2)], []),
    "k_outer_gt": ("ri", [D_MUL], [_gt("Region", 200)], []),
    "k_inner_own": ("ri", [D_AB], [_top("Item", "count", 1)], []),
    "k_inner_own_label": ("ri", [D_AB], [F("Item", "captionNotEqual", "A")], []),
    "k_rc_row": ("rc", [D_MUL], [_gt("Region", 200)], []),
    "k_rc_column": ("rc", [EW], [_top("Item", "count", 1)], []),
    "k_rc_own": ("rc", [D_MUL], [_top("Item", "count", 1)], []),
    "k_corner": ("rc", [EW, D_MUL], [_top("Region", "count", 1)], []),
    "k_corner_both": (
        "rc",
        [EW, D_MUL],
        [_top("Region", "count", 2), _top("Item", "count", 2)],
        [],
    ),
    "k_label_then_top": (
        "ri",
        [EW],
        [F("Item", "captionEqual", "A"), _top("Region", "count", 1)],
        [],
    ),
    "k_page": ("rp", [EW], [_top("Region", "count", 1)], [("page", 0)]),
    # the lines a filter empties on the other axis, and the items it leaves with no records
    "e_row_bottom1": ("cols", [], [_top("Name", "count", 1, False)], []),
    "e_row_label": ("cols", [], [F("Name", "captionBeginsWith", "c")], []),
    "e_column_label": ("cn", [], [F("Name", "captionBeginsWith", "c")], []),
    "e_row_hidden": ("cols", [], [_gt("Name", 69)], [("hide", "Name", "Apple")]),
    "e_column_bottom2": ("cn", [], [_gt("Cat", 245), _top("Name", "count", 2, False)], []),
    "e_column_less": (
        "cn",
        [],
        [_gt("Cat", 245), F("Name", "valueLessThan", 9, measure=0)],
        [],
    ),
    "e_column_label_bottom": (
        "cn",
        [],
        [F("Cat", "captionEqual", "x"), _top("Name", "count", 2, False)],
        [],
    ),
    "e_inner_gt65": ("cnn", [], [_gt("Name", 65)], []),
    "e_row_inner_gt65": ("nest", [], [_gt("Name", 65)], []),
    "e_two_columns": ("cn2", [], [_top("Name", "count", 1, measure=1)], []),
    "e_items": ("rz", [EW], [_top("Region", "count", 1, False)], []),
    "e_items_column": ("rc", [EW, D_AB], [_top("Item", "count", 1, False)], []),
    "e_zero_between": (
        "cn",
        [],
        [_gt("Cat", 245), F("Name", "valueBetween", -1, 5, measure=0)],
        [],
    ),
    "e_zero_bottom8": ("cn", [], [_gt("Cat", 245), _top("Name", "count", 8, False)], []),
    "e_zero_top12": ("cn", [], [_gt("Cat", 245), _top("Name", "count", 12)], []),
    "e_zero_row": ("cols", [], [_gt("Cat", 245), _top("Name", "count", 2, False)], []),
    "e_zero_inner": ("cnn", [], [_top("Num", "count", 1), _top("Name", "count", 1, False)], []),
    "e_zero_two": ("cn2", [], [_gt("Cat", 245), _top("Name", "count", 7, False, measure=1)], []),
    "e_zero_items": (
        "rz",
        [EW],
        [_top("Region", "count", 1), F("Zero", "valueLessThan", 5, measure=0)],
        [],
    ),
    "e_zero_items_row": (
        "rz",
        [EW],
        [_top("Zero", "count", 1), F("Region", "valueLessThan", 20, measure=0)],
        [],
    ),
    # on a page field
    "p_label": ("pn", [], [F("Name", "captionBeginsWith", "a")], []),
    "p_top": ("pn", [], [_top("Name", "count", 3)], []),
    "p_gt": ("pn", [], [_gt("Name", 30)], []),
    "p_date": ("pd", [], [F("Date", "dateEqual", "2026-12-09")], []),
    "p_today": ("pd", [], [F("Date", "today")], []),
    "p_between": ("pd", [], [F("Date", "dateBetween", "2026-12-08", "2026-12-10")], []),
}
CALCULATED = frozenset({"r", "ri", "rc", "rp", "rz"})  # pivot_calc's templates


def _om(field: str, type_: str, **values: object) -> dict[str, object]:
    return {"op": "pivot_filter", "pivot": "PT", "field": field, "type": type_, **values}


def _move(field: str, to: str) -> dict[str, object]:
    setting = {"field": field, "orientation": to}
    return {"op": "pivot_settings", "pivot": "PT", "settings": [setting]}


_LABEL = {"type_": "caption_begins_with", "value1": "a"}
_TOP = {"type_": "top_count", "value1": 3, "data_field": "Sum of Amount"}
ATTEMPTS: dict[str, tuple[str, list[dict[str, object]]]] = {
    "u_label": ("pn", [_om("Name", **_LABEL)]),  # type: ignore[arg-type]
    "u_top": ("pn", [_om("Name", **_TOP)]),  # type: ignore[arg-type]
    "u_date": ("pd", [_om("Date", "specific_date", value1="2026-12-09")]),
    "u_today": ("pd", [_om("Date", "date_today")]),
    "u_move_label": ("nest", [_om("Name", **_LABEL), _move("Name", "filters")]),  # type: ignore[arg-type]
    "u_move_top": ("nest", [_om("Name", **_TOP), _move("Name", "filters")]),  # type: ignore[arg-type]
    "u_move_date": ("date", [_om("Date", "date_today"), _move("Date", "filters")]),
}


def _template(base: str) -> Path:
    own = TEMPLATES / f"{base}.xlsx"
    return own if base in BASES else pf.TEMPLATES / f"{base}.xlsx"


def _filter(base: str, spec: Spec, k: int) -> str:
    """The filter's element, its field indexed in the table's own source."""
    if base not in CALCULATED:
        return pf.filter_xml("name", spec, k)
    text = pf.filter_xml("name", ("Name", *spec[1:]), k)  # type: ignore[arg-type]
    return text.replace('fld="1"', f'fld="{CALC_FIELDS.index(spec[0])}"', 1)


def case_file(case: str, path: Path) -> None:
    """A case's workbook before the refresh: its template, calculated items, changes, filters."""
    base, items, filters, changes = CASES[case]
    if base in CALCULATED:
        ci._write(base, items, changes, path)
        book = _Book(path)
    else:
        book = _Book(_template(base))
        for change in changes:
            if change[0] == "hide":
                _hide(book, "name", change[1], [change[2]])
            else:  # "Show items with no data" on the field
                text = book.get(_TABLE)
                fields = list(
                    re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S)
                )
                m = fields[pf.FIELDS.index(change[1])]
                shown = m[0].replace(' showAll="0"', "", 1)
                assert shown != m[0]
                book.put(_TABLE, text[: m.start()] + shown + text[m.end() :])
    _add_filters(book, _TABLE, [_filter(base, f, k) for k, f in enumerate(filters, 1)], "1")
    book.save(path)


# Excel for Windows --------------------------------------------------------------------------


def bases_job(job_id: str, out: Path) -> Path:
    """Excel for Windows builds each base's pivot table and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for base, (spec, values, settings) in BASES.items():
            file = f"{base}.xlsx"
            files[file] = Path(tmp) / file
            build(files[file], "name")
            steps: list[dict[str, object]] = [
                {"op": "open"},
                {"op": "pivot_table", "source": f"Data!A1:F{len(pf.RECORDS) + 1}",
                 "destination": "Pivot!A3", "name": "PT", "values": values, **spec},
                *([{"op": "pivot_settings", "pivot": "PT", "settings": settings}]
                  if settings else []),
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
        strip(result / "artifacts" / f"{base}.built.xlsx", TEMPLATES / f"{base}.xlsx")
        print(TEMPLATES / f"{base}.xlsx")


def job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Each case's workbook opened, refreshed, a copy saved; then the attempts."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files: dict[str, Path] = {}
        workbooks: list[dict[str, object]] = []
        for case in only or (*CASES, *ATTEMPTS):
            file = f"{case}.xlsx"
            files[file] = Path(tmp) / file
            if case in CASES:
                case_file(case, files[file])
                steps: list[dict[str, object]] = [
                    {"op": "refresh_pivot", "id": "refresh", "pivot": "PT", "how": "table"}
                ]
            else:
                base, tried = ATTEMPTS[case]
                shutil.copyfile(_template(base), files[file])
                steps = [{**step, "id": f"try_{k}"} for k, step in enumerate(tried, 1)]
            steps = [
                {"op": "open"},
                *steps,
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each case refreshed", workbooks)
        return _write_job(out / job_id, manifest, files)


def _attempt_rows(case: str, workbook: dict[str, Any], copy: Path) -> list[str]:
    out = []
    for step in workbook["steps"]:
        if str(step.get("id", "")).startswith("try_"):
            found = json.dumps((step.get("result") or {}).get("filters"), sort_keys=True)
            out.append(f"{case}\tattempt\t{step['op']}\t{step['status']}\t{found!r}")
    with zipfile.ZipFile(copy) as z:
        table = z.read(_TABLE).decode("utf-8")
    m = re.search(r"<filters\b.*?</filters>", table, re.S)
    pages = re.search(r"<pageFields\b.*?</pageFields>", table, re.S)
    out.append(f"{case}\tpages\t\t\t{(pages[0] if pages else '')!r}")
    out.append(f"{case}\tfilters\t\t\t{(m[0] if m else '')!r}")
    return out


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_filter_axes.tsv`` and its manifest."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    books = {w["file"].removesuffix(".xlsx"): w for w in outcome["workbooks"]}
    body = []
    for case in CASES:
        steps = books[case]["steps"]
        failed = next((s for s in steps[:2] if s["status"] != "ok"), None)
        if failed is not None:
            body.append(f"{case}\terror\t{failed['op']}\t\t")
        else:
            body += pf.rows(case, result / "artifacts" / f"{case}.saved.xlsx")
    for case in ATTEMPTS:
        body += _attempt_rows(case, books[case], result / "artifacts" / f"{case}.saved.xlsx")
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_filter_axes_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy; then tries to filter a page field",
        f"# refreshed on: {refresh_day(outcome)}",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def refresh_day(outcome: dict[str, Any]) -> str:
    """The day the job ran, in local time (``today``'s day)."""
    started = dt.datetime.fromisoformat(outcome["started"].replace("Z", "+00:00"))
    return started.astimezone().date().isoformat()


# Excel for Mac ------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's refresh of each case: ``pivot_filter_axes_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src, copy = (CONTAINER / f"xlrecalc_pa_{case}{end}.xlsx" for end in ("", "_saved"))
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
            body += pf.rows(case, copy)
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        f"# refreshed on: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_filter_axes_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_filter_axes_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of each case")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the bases")
    basing.add_argument("job", metavar="JOB")
    basing.add_argument("out", type=Path, metavar="OUT")
    templating = _cli.action(actions, "templates", "the bases job's copies as the templates")
    templating.add_argument("result", type=Path, metavar="RESULT")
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
        print(bases_job(args.job, args.out))
    elif args.action == "templates":
        templates(args.result)
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
