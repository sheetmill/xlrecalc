"""Pivot tables whose file lists no items for a field: the order Excel's refresh gives them.

    uv run python -m capture.pivot_unlisted_probe base JOB_ID OUT_DIR      # Windows: the table
    uv run python -m capture.pivot_unlisted_probe template RESULT_DIR      # its copy, stripped
    uv run python -m capture.pivot_unlisted_probe job JOB_ID OUT_DIR       # Windows: the cases
    uv run python -m capture.pivot_unlisted_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_unlisted_probe mac                      # drives Excel for Mac

A library that writes a pivot table without computing it names its fields and leaves their items to
Excel's first refresh. The source (``Data!A1:G15``, ``RECORDS``) holds texts (two of them months),
numbers, dates, blanks beside texts, and a column of every kind, none first seen in sorted order;
``Next`` holds it with other values (``NEXT``). Excel for Windows builds one table over it (``PT``
at ``Pivot!A3``, Sum of Amount by Text); its copy, stripped, is
``tests/captures/pivot_unlisted_template.xlsx``.

Each case of ``CASES`` rewrites that table in file form: fields on the rows, the columns and the
report filters with no items but the subtotal's (Excel may quit opening a field with none at all),
no lines and no cells. ``never``: as a library writes it, the cache without records or shared items
and marked to refresh as the file opens (``refreshOnLoad``); ``shared``: the same, but a field's
shared items listed, in an order of their own; ``cached``: the cache as Excel left it. Some fields
are sorted, and one case keeps the items of its first field. Excel opens each, refreshes it and
saves a copy, then refreshes it over ``Next``'s cells and saves another (``copy_range``,
``refresh_pivot``; Mac: ``capture/pivot_refresh_only.applescript``, the first copy's ``Data`` given
``Next``'s cells in file form). ``rows`` reads what ``pivot_options``' does from each copy, the
second as the case ``NAME.next``. ``refresh_pivot`` is a step of the job format's version after the
one ``capture/job.py`` cites.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import shutil
import sys
import tempfile
from pathlib import Path
from typing import Any

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_options_probe import HEADER
from capture.pivot_options_probe import rows as option_rows
from capture.pivot_slicer_probe import _CACHE, _TABLE, _Book

NAME = "pivot_unlisted"
TEMPLATE = CAPTURES / "pivot_unlisted_template.xlsx"
FIELDS = ("Text", "Num", "Day", "Gap", "Mix", "Side", "Amount")
D = dt.datetime
RECORDS: list[tuple[Any, ...]] = [
    ("pear", 7, D(2025, 3, 1), "m", "pear", "y", 1),
    ("Mar", 2.5, D(2024, 1, 5), None, 10, "x", 2),
    ("apple", 30, D(2025, 3, 1, 12), "c", D(2025, 1, 5), "z", 4),
    ("fig", -4, D(2023, 7, 9), "a", None, "y", 8),
    ("Jan", 7, D(2024, 1, 5), None, True, "x", 16),
    ("pear", 0, D(2026, 2, 2), "z", "Apple", "x", 32),
    ("Fig", 12, D(2023, 7, 9), "c", 2, "z", 64),
    ("10", 2.5, D(2025, 12, 31), "b", "#N/A", "y", 128),
    ("cherry", 100, D(2022, 4, 4), "a", D(2024, 1, 5), "x", 256),
    ("apple", 30, D(2025, 3, 1), "m", "10", "y", 512),
    ("Mar", 5, D(2024, 8, 8), None, False, "z", 1024),
    ("beet", 1, D(2025, 3, 1), "k", "pear", "x", 2048),
    ("zest", 7, D(2024, 1, 5), "a", "Mar", "y", 4096),
    ("Feb", 2.5, D(2022, 4, 4), "d", -1, "z", 8192),
]
NEXT: list[tuple[Any, ...]] = [
    ("yam", 6, D(2025, 5, 5), "y", "yam", "w", 1),
    *RECORDS[1:6],
    ("acorn", -9, D(2021, 1, 1), "a", 1, "a", 64),
    *RECORDS[7:13],
    ("Dec", 55, D(2022, 4, 4), None, D(2020, 1, 1), "z", 8192),
]
SOURCE = f"Data!A1:G{len(RECORDS) + 1}"
REFRESHED = f"Next!A1:G{len(NEXT) + 1}"
# case: (rows, columns, report filters, the cache: never, shared or cached; options)
Case = tuple[tuple[str, ...], tuple[str, ...], tuple[str, ...], str, dict[str, Any]]


def _one(field: str) -> Case:
    return ((field,), (), (), "never", {})


CASES: dict[str, Case] = {
    "text": _one("Text"),
    "num": _one("Num"),
    "day": _one("Day"),
    "gap": _one("Gap"),
    "mix": _one("Mix"),
    "columns": ((), ("Text",), (), "never", {}),
    "columns_mix": (("Side",), ("Mix",), (), "never", {}),
    "nested": (("Side", "Text"), (), (), "never", {}),
    "nested_columns": (("Gap",), ("Side", "Num"), (), "never", {}),
    "page": (("Side",), (), ("Text", "Mix"), "never", {}),
    "ascending": (("Text",), ("Num",), (), "never", {"sort": {"Text": "ascending"}}),
    "descending": (("Mix",), (), (), "never", {"sort": {"Mix": "descending"}}),
    "shared": (("Text",), (), (), "shared", {}),
    "cached": (("Text",), (), (), "cached", {}),
    "cached_other": (("Mix",), (), (), "cached", {}),
    "partly": (("Text", "Side"), (), (), "cached", {"listed": ("Text",)}),
}
SHARED = ("zest", "Mar", "cherry", "beet", "apple", "fig", "Jan", "pear", "10", "Feb", "gone")
"""``Text``'s shared items in the case ``shared``, in no order of the source's, one gone."""


def build(path: Path) -> None:
    """The source on ``Data``, the other records on ``Next``, an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    for name, records in (("Data", RECORDS), ("Next", NEXT)):
        sheet = wb.active if name == "Data" else wb.create_sheet(name)
        sheet.title = name
        sheet.append(list(FIELDS))
        for r, record in enumerate(records, 2):
            sheet.append(list(record))
            for c, value in enumerate(record, 1):
                cell = sheet.cell(r, c)
                if isinstance(value, dt.datetime):
                    cell.number_format = "yyyy-mm-dd hh:mm"
                elif value == "#N/A":
                    cell.data_type = "e"
    wb.create_sheet("Pivot")
    wb.save(path)


def base_job(job_id: str, out: Path) -> Path:
    """Excel for Windows builds the table and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / "base.xlsx"
        build(path)
        steps = [
            {"op": "open"},
            {"op": "pivot_table", "source": SOURCE, "destination": "Pivot!A3", "name": "PT",
             "rows": ["Text"], "values": [{"field": "Amount", "function": "sum"}]},
            {"op": "save_as", "name": "base.built.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]  # fmt: skip
        work = [{"file": "base.xlsx", "steps": steps}]
        manifest = _manifest(job_id, f"probe {NAME}: the table its cases rewrite", work)
        return _write_job(out / job_id, manifest, {"base.xlsx": path})


def template(result: Path) -> None:
    """The base job's copy, stripped, as the template."""
    from capture.strip import strip

    strip(result / "artifacts" / "base.built.xlsx", TEMPLATE)


# The cases ----------------------------------------------------------------------------------

_NONE = '<items count="1"><item t="default"/></items>'


def _table(xml: str, case: str) -> str:
    """The table's part with the case's fields, unlisted but those it keeps, and no lines."""
    rows, columns, pages, _, options = CASES[case]
    items = re.search(r'<pivotField axis="axisRow".*?(<items\b.*?</items>)', xml, re.S)
    assert items is not None
    fields = []
    for name in FIELDS:
        axis = {**dict.fromkeys(rows, "axisRow"), **dict.fromkeys(columns, "axisCol"),
                **dict.fromkeys(pages, "axisPage")}.get(name)  # fmt: skip
        if axis is None:
            data = 'dataField="1" ' if name == "Amount" else ""
            fields.append(f'<pivotField {data}showAll="0"/>')
            continue
        order = options.get("sort", {}).get(name)
        sort = f' sortType="{order}"' if order else ""
        own = items[1] if name in options.get("listed", ()) else _NONE
        fields.append(f'<pivotField axis="{axis}" showAll="0"{sort}>{own}</pivotField>')
    body = f'<pivotFields count="{len(FIELDS)}">{"".join(fields)}</pivotFields>'
    for tag, placed in (("rowFields", rows), ("colFields", columns)):
        if placed:
            inner = "".join(f'<field x="{FIELDS.index(f)}"/>' for f in placed)
            body += f'<{tag} count="{len(placed)}">{inner}</{tag}>'
    if pages:
        inner = "".join(f'<pageField fld="{FIELDS.index(f)}" hier="-1"/>' for f in pages)
        body += f'<pageFields count="{len(pages)}">{inner}</pageFields>'
    xml = re.sub(r"<(rowFields|rowItems|colFields|colItems)\b.*?</\1>", "", xml, flags=re.S)
    xml = re.sub(r"<pivotFields\b.*?</pivotFields>", lambda _: body, xml, flags=re.S)
    top = max(3, len(pages) + 2)  # the report filters and a blank row above the table
    place = f'ref="A{top}:C{top + 5}" firstHeaderRow="1" firstDataRow="2" firstDataCol="1"'
    if pages:
        place += f' rowPageCount="{len(pages)}" colPageCount="1"'
    return re.sub(r"<location\b[^>]*/>", f"<location {place}/>", xml)


def case_file(case: str, path: Path) -> None:
    """The template with the case's table, its cells gone."""
    kind = CASES[case][3]
    book = _Book(TEMPLATE)
    book.put(_TABLE, _table(book.get(_TABLE), case))
    sheet = "xl/worksheets/sheet3.xml"
    book.sub(sheet, r"<sheetData>.*</sheetData>", "<sheetData/>")
    if kind != "cached":
        cache = re.sub(r"<sharedItems\b[^>]*?(?:/>|>.*?</sharedItems>)", "<sharedItems/>",
                       book.get(_CACHE), flags=re.S)  # fmt: skip
        if kind == "shared":
            listed = "".join(f'<s v="{v}"/>' for v in SHARED)
            listed = f'<sharedItems count="{len(SHARED)}">{listed}</sharedItems>'
            cache = cache.replace("<sharedItems/>", listed, 1)
        cache = re.sub(r' (?:recordCount|refreshedBy|refreshedDate|r:id)="[^"]*"', "", cache)
        marked = '<pivotCacheDefinition saveData="1" refreshOnLoad="1" '
        cache = cache.replace("<pivotCacheDefinition ", marked, 1)
        book.put(_CACHE, cache)
        gone = [n for n in book.order if "pivotCacheRecords" in n]
        gone.append("xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels")
        for name in gone:
            book.order.remove(name)
            del book.parts[name]
        book.sub(
            "[Content_Types].xml",
            r'<Override PartName="/xl/pivotCache/pivotCacheRecords1.xml"[^>]*/>',
            "",
        )
    book.save(path)


def renewed(copy: Path, path: Path) -> None:
    """A copy with ``Next``'s cells on ``Data``."""
    book = _Book(copy)
    cells = re.search(r"<sheetData>.*</sheetData>", book.get("xl/worksheets/sheet2.xml"), re.S)
    assert cells is not None
    book.sub("xl/worksheets/sheet1.xml", r"<sheetData>.*</sheetData>", lambda _: cells[0])
    book.save(path)


def rows(case: str, copy: Path, after: Path) -> list[str]:
    """``pivot_options``' rows of both copies, and the axis fields' shared items of the first."""
    out = option_rows(case, copy)
    shared = re.findall(r'<cacheField name="([^"]*)".*?</cacheField>', _Book(copy).get(_CACHE))
    out.append(f"{case}\tfields\t\t\t{shared!r}")
    return out + option_rows(f"{case}.next", after)


# Excel for Windows --------------------------------------------------------------------------


def job(job_id: str, out: Path) -> Path:
    """Each case refreshed, a copy saved, then refreshed over the other records."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, work = {}, []
        for case in CASES:
            file = f"{case}.xlsx"
            files[file] = Path(tmp) / file
            case_file(case, files[file])
            refresh = {"op": "refresh_pivot", "pivot": "PT", "how": "table"}
            steps: list[dict[str, object]] = [
                {"op": "open"},
                # the refresh on opening, which Excel takes calls only after
                {"op": "press_keys", "sheet": "Pivot", "select": "A1", "keys": [{"wait": 3}]},
                refresh,
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "copy_range", "range": REFRESHED, "destination": "Data!A1"},
                refresh,
                {"op": "save_as", "name": f"{case}.next.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            work.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: tables that list no items, refreshed", work)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_unlisted.tsv`` and its manifest."""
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
        body += rows(case, *(result / "artifacts" / f"{case}.{c}.xlsx" for c in ("saved", "next")))
    lines = [
        f"# suite: {NAME}",
        f"# generator: capture/{NAME}_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy, then refreshes it over other records",
        "#   and saves another",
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
    """Excel for Mac's two refreshes of each case: ``pivot_unlisted_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        ends = ("", "_saved", "_renewed", "_next")
        source, saved, again, after = (
            CONTAINER / f"xlrecalc_ul_{case}{end}.xlsx" for end in ends
        )  # fmt: skip
        for p in (source, saved, again, after):
            p.unlink(missing_ok=True)
        case_file(case, source)
        for first, second in ((source, saved), (again, after)):
            if first == again:
                renewed(saved, again)
            got = osascript(str(script), str(first), str(second))
            if not got.startswith("ok"):
                raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += rows(case, saved, after)
        for p in (source, saved, again, after):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        f"# generator: capture/{NAME}_probe.py (mac), capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   with other records refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command(f"capture.{NAME}_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refreshes of each case")
    basing = _cli.action(actions, "base", "write the Windows job that builds the table")
    jobbing = _cli.action(actions, "job", "write the Windows job that refreshes each case")
    for action in (basing, jobbing):
        action.add_argument("job", metavar="JOB")
        action.add_argument("out", type=Path, metavar="OUT")
    templating = _cli.action(actions, "template", "the base job's copy as the template")
    templating.add_argument("result", type=Path, metavar="RESULT")
    reading = _cli.action(actions, "read", "read the Windows job's result into the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac()
    elif args.action == "base":
        print(base_job(args.job, args.out))
    elif args.action == "template":
        template(args.result)
    elif args.action == "job":
        print(job(args.job, args.out))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
