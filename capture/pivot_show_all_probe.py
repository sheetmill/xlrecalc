"""Items with no data and sorted groups: pivot tables refreshed with "Show items with no data" on,
and fields grouped by ranges or periods sorted descending.

    uv run python -m capture.pivot_show_all_probe bases JOB_ID OUT_DIR [BASE...]  # Windows
    uv run python -m capture.pivot_show_all_probe templates RESULT_DIR      # its copies, stripped
    uv run python -m capture.pivot_show_all_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_show_all_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_show_all_probe mac                       # drives Excel for Mac

The source is ``capture/pivot_filter_probe.py``'s (``RECORDS``: Cat, Name, Num, Date, Amount, Qty),
and so are four of the bases (``name``, ``nest``, ``dg``, ``cols``: its templates). Excel for
Windows builds the others (the ``bases`` job, Sum of Amount): Num on the rows, Cat and Name on the
columns (``cn``); Cat and Name on the rows with Name's "Show items with no data" set through the
object model (``nest_om``: ``pivot_settings``' ``show_all_items``); Qty on the rows grouped by
Excel's default ranges (``qr``: ``press_keys``, Alt+Shift+Right, Enter), and the same sorted
descending (``qr_desc``: ``pivot_settings``' ``auto_sort``); and the months of Date sorted
descending (``dg_desc``). Their copies, stripped, are in
``tests/captures/pivot_show_all_templates/``.

Each case of ``CASES`` changes a base in file form: a field's "Show items with no data" turned on
(its pivot field's ``showAll="0"`` removed, the schema's default), a field sorted descending
(``sortType``), a parent's subtotals at the bottom or off, items hidden, filters written (as
``pivot_filter`` writes them) or records rewritten. Excel opens each, refreshes its pivot table
(Windows: the job format's ``refresh_pivot``; Mac: ``capture/pivot_refresh_only.applescript``) and
saves a copy, from which ``rows`` reads what ``pivot_filter``'s does.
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
from capture.pivot_filter_probe import TEMPLATES as FILTER_TEMPLATES
from capture.pivot_filter_probe import (
    F,
    Spec,
    _add_filters,
    _hide,
    _records,
    _top,
    build,
    filter_xml,
)
from capture.pivot_filter_probe import rows as filter_rows
from capture.pivot_slicer_probe import _Book

NAME = "pivot_show_all"
TEMPLATES = CAPTURES / "pivot_show_all_templates"
HEADER = "# columns: case, kind, where, attributes or type, value (Python repr)"
_TABLE = "xl/pivotTables/pivotTable1.xml"
SOURCE = "Data!A1:F21"
_GROUP: dict[str, object] = {
    "op": "press_keys",
    "sheet": "Pivot",
    "select": "A4",
    "keys": [{"chord": ["alt", "shift", "right"]}, {"wait": 3}, {"key": "enter"}, {"wait": 2}],
}


def _settings(*items: dict[str, object]) -> dict[str, object]:
    return {"op": "pivot_settings", "pivot": "PT", "settings": list(items)}


_DESC = {"order": "descending"}
# base: (pivot fields, steps after the build)
BASES: dict[str, tuple[dict[str, object], list[dict[str, object]]]] = {
    "cn": ({"rows": ["Num"], "columns": ["Cat", "Name"]}, []),
    "nest_om": (
        {"rows": ["Cat", "Name"]},
        [_settings({"field": "Name", "show_all_items": True})],
    ),
    "qr": ({"rows": ["Qty"]}, [_GROUP]),
    "qr_desc": ({"rows": ["Qty"]}, [_GROUP, _settings({"field": "Qty", "auto_sort": _DESC})]),
    "dg_desc": (
        {"rows": ["Date"]},
        [_GROUP, _settings({"field": "Months (Date)", "auto_sort": _DESC})],
    ),
}
FROM_FILTER = ("name", "nest", "dg", "cols")  # pivot_filter's templates

# A case: (base, filters, changes). Changes: ("show_all", field); ("descending", field);
# ("bottom", field): its subtotals below its groups; ("no_subtotals", field); ("hide", field,
# values); ("records", {cell: value}).
Case = tuple[str, list[Spec], list[tuple[Any, ...]]]
CASES: dict[str, Case] = {
    "sa_inner": ("nest", [], [("show_all", "Name")]),
    "sa_outer": ("nest", [], [("show_all", "Cat")]),
    "sa_both": ("nest", [], [("show_all", "Cat"), ("show_all", "Name")]),
    "sa_bottom": ("nest", [], [("show_all", "Name"), ("bottom", "Cat")]),
    "sa_nosub": ("nest", [], [("show_all", "Name"), ("no_subtotals", "Cat")]),
    "sa_hidden": ("nest", [], [("show_all", "Name"), ("hide", "Name", ["Apple", "Zed"])]),
    "sa_hidden_outer": ("nest", [], [("show_all", "Name"), ("hide", "Cat", ["Y"])]),
    "sa_label": ("nest", [F("Name", "captionBeginsWith", "a")], [("show_all", "Name")]),
    "sa_top": ("nest", [_top("Name", "count", 2)], [("show_all", "Name")]),
    "sa_outer_label": ("nest", [F("Cat", "captionEqual", "x")], [("show_all", "Name")]),
    "sa_gone": ("name", [], [("show_all", "Name"), ("records", {"B10": "Zebra"})]),
    "sa_gone_nest": ("nest", [], [("show_all", "Name"), ("records", {"B10": "Zebra"})]),
    "sa_cols": ("cn", [], [("show_all", "Name")]),
    "sa_cols_rows": ("cols", [], [("show_all", "Cat")]),
    "sa_om": ("nest_om", [], []),
    "sa_months": ("dg", [], [("show_all", "Months (Date)")]),
    "sa_ranges": ("qr", [], [("show_all", "Qty")]),
    "sd_ranges": ("qr", [], [("descending", "Qty")]),
    "sd_ranges_om": ("qr_desc", [], []),
    "sd_ranges_new": ("qr_desc", [], [("records", {"F21": 35, "F20": 0})]),
    "sd_months": ("dg", [], [("descending", "Months (Date)")]),
    "sd_months_om": ("dg_desc", [], []),
}


def template(base: str) -> Path:
    """A base's template."""
    return (FILTER_TEMPLATES if base in FROM_FILTER else TEMPLATES) / f"{base}.xlsx"


def fields_of(book: _Book) -> list[str]:
    """The cache's field names, in order."""
    return re.findall(
        r'<cacheField name="([^"]*)"', book.get("xl/pivotCache/pivotCacheDefinition1.xml")
    )


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each base (``only`` those named) and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for base, (spec, after) in BASES.items():
            if only and base not in only:
                continue
            name = f"{base}.xlsx"
            files[name] = Path(tmp) / name
            build(files[name], "nest")
            pivot = {"source": SOURCE, "destination": "Pivot!A3", "name": "PT", **spec,
                     "values": [{"field": "Amount", "function": "sum"}]}  # fmt: skip
            numbered = [{**s, "id": f"{s['op']}_{k}"} for k, s in enumerate(after, 1)]
            workbooks.append({
                "file": name,
                "steps": [
                    {"op": "open"},
                    {"op": "pivot_table", **pivot},
                    *numbered,
                    {"op": "save_as", "name": f"{base}.built.xlsx", "format": "xlsx"},
                    {"op": "close", "save": False},
                ],
            })  # fmt: skip
        manifest = _manifest(job_id, f"probe {NAME}: the bases built", workbooks)
        return _write_job(out / job_id, manifest, files)


def templates(result: Path) -> None:
    """The bases job's copies, stripped, as the templates."""
    from capture.strip import strip

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    TEMPLATES.mkdir(parents=True, exist_ok=True)
    for base in BASES:
        if (result / "artifacts" / f"{base}.built.xlsx").exists():
            strip(result / "artifacts" / f"{base}.built.xlsx", TEMPLATES / f"{base}.xlsx")
            print(TEMPLATES / f"{base}.xlsx")


def _field_element(book: _Book, field: str) -> tuple[str, re.Match[str]]:
    text = book.get(_TABLE)
    found = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S))
    return text, found[fields_of(book).index(field)]


def _field_attr(book: _Book, field: str, edit: Any) -> None:
    """The opening tag of ``field``'s pivot field changed by ``edit``."""
    text, m = _field_element(book, field)
    head = re.match(r"<pivotField\b[^>]*?(/?>)", m[0])
    assert head is not None
    element = edit(head[0]) + m[0][head.end() :]
    book.put(_TABLE, text[: m.start()] + element + text[m.end() :])


def case_file(case: str, path: Path) -> None:
    """The template of ``case``'s base with its filters and changes."""
    from capture import pivot_filter_probe as pf

    base, filters, changes = CASES[case]
    book = _Book(template(base))
    if filters:
        known = pf.fields_of
        pf.fields_of = lambda _base: tuple(fields_of(book))  # type: ignore[assignment]
        try:
            _add_filters(
                book, _TABLE, [filter_xml(base, s, k) for k, s in enumerate(filters, 1)], None
            )
        finally:
            pf.fields_of = known
    for change in changes:
        kind = change[0]
        if kind == "show_all":
            _field_attr(book, change[1], lambda h: re.sub(r'\s+showAll="0"', "", h, count=1))
        elif kind == "descending":
            _field_attr(
                book,
                change[1],
                lambda h: h.replace("<pivotField ", '<pivotField sortType="descending" ', 1),
            )
        elif kind == "bottom":
            _field_attr(
                book,
                change[1],
                lambda h: h.replace("<pivotField ", '<pivotField subtotalTop="0" ', 1),
            )
        elif kind == "no_subtotals":
            text, m = _field_element(book, change[1])
            element = m[0].replace("<pivotField ", '<pivotField defaultSubtotal="0" ', 1)
            element = re.sub(r'<item t="default"/>', "", element)
            n = len(re.findall(r"<item\b", element))
            element = re.sub(r'<items count="\d+">', f'<items count="{n}">', element)
            book.put(_TABLE, text[: m.start()] + element + text[m.end() :])
        elif kind == "hide":
            _hide(book, "nest", change[1], change[2])
        elif kind == "records":
            _records(book, change[1])
        else:
            raise ValueError(kind)
    book.save(path)


def records(case: str) -> list[tuple[object, ...]]:
    """The records a case's refresh reads."""
    from capture.pivot_filter_probe import RECORDS

    out = [list(r) for r in RECORDS]
    for change in CASES[case][2]:
        if change[0] == "records":
            for ref, value in change[1].items():
                out[int(ref[1:]) - 2]["ABCDEF".index(ref[0])] = value
    return [tuple(r) for r in out]


def rows(case: str, copy: Path) -> list[str]:
    """``pivot_filter``'s rows of a copy, a field grouped in place named by its groups."""
    return filter_rows(case, copy, groups_first=True)


def job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Each case's workbook (``only`` those named) opened, refreshed, a copy saved."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for case in CASES:
            if only and case not in only:
                continue
            name = f"{case}.xlsx"
            files[name] = Path(tmp) / name
            case_file(case, files[name])
            steps = [
                {"op": "open"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each case refreshed", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_show_all.tsv`` and its manifest."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_show_all_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    body = [r for case in CASES for r in rows(case, result / "artifacts" / f"{case}.saved.xlsx")]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def _mac() -> None:
    """Excel for Mac's refresh of each case: ``pivot_show_all_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src = CONTAINER / f"xlrecalc_sa_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_sa_{case}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        case_file(case, src)
        got = osascript(str(script), str(src), str(copy))
        if not got.startswith("ok"):
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += rows(case, copy)
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_show_all_probe.py (mac),"
        " capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_show_all_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of each case")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the bases")
    basing.add_argument("job", metavar="JOB")
    basing.add_argument("out", type=Path, metavar="OUT")
    basing.add_argument("only", nargs="*", metavar="BASE")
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
        print(bases_job(args.job, args.out, args.only))
    elif args.action == "templates":
        templates(args.result)
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
