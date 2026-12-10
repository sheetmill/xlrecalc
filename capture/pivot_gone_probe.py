"""An item a refresh drops, where the table points at it; count subtotals over errors.

    uv run python -m capture.pivot_gone_probe bases JOB_ID OUT_DIR [BASE...]  # Windows
    uv run python -m capture.pivot_gone_probe templates RESULT_DIR       # its copies, stripped
    uv run python -m capture.pivot_gone_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_gone_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_gone_probe mac                        # drives Excel for Mac

A field of dates alone loses the items no record has any more, a field of numbers and texts the
texts (``pm_*``, ``dm_*``). Excel for Windows builds the tables
of ``BASES`` (``pivot_table``) over ``RECORDS``: four dates (Key) by Region and Item, each Qty a
power of two; the copies, stripped, are in ``tests/captures/pivot_gone_templates/``. A case of
``CASES`` points at one of Key's items in file form: the page shown (``pg_*``), the base item of a
difference or a percent (``df_*``, ``pc_*``) or the item Item is sorted at (``so_*``); and rewrites
the source so that the items numbered after ``g`` have no record, another date's or a new one's
(``_new``) in their place. ``ct_*``: a count of Qty, two of them errors, with Region's subtotals by
function, count alone or beside max. Excel opens each, refreshes the table twice and saves a copy
after each (``refresh_pivot``, a step of the job format's version after the one ``capture/job.py``
cites; Mac: ``capture/pivot_refresh_only.applescript`` over the file, then over its copy). ``rows``
reads what ``pivot_options``' does and the page fields (``pages``); a row ``again`` says the second
copy gives the same.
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
from capture.pivot_filter_probe import _TABLE, HEADER
from capture.pivot_options_probe import rows as option_rows
from capture.pivot_slicer_probe import _Book

NAME = "pivot_gone"
TEMPLATES = CAPTURES / "pivot_gone_templates"
_DATA = "xl/worksheets/sheet1.xml"
D = dt.datetime
KEYS = [D(2024, 1, 10), D(2024, 2, 20), D(2024, 3, 30), D(2024, 4, 9)]
NEW = D(2024, 2, 25)
FIELDS = ("Key", "Region", "Item", "Qty")
_PLACES = [("X", "A"), ("X", "B"), ("Y", "A"), ("Y", "B")]
# each Qty a power of two, in an order that makes A and B change places from date to date
_POWERS = [0, 1, 2, 3, 5, 4, 7, 6, 8, 9, 10, 11, 13, 12, 15, 14]
RECORDS: list[tuple[Any, ...]] = [
    (key, region, item, 2 ** _POWERS[4 * k + p])
    for k, key in enumerate(KEYS)
    for p, (region, item) in enumerate(_PLACES)
]
MIXED = [1, 2, "s", "t"]  # Key in mpage and mrows: numbers, and texts a refresh drops alike
BASES: dict[str, dict[str, Any]] = {
    "page": {"filters": ["Key"], "rows": ["Item"]},
    "rows": {"rows": ["Key"], "columns": ["Item"]},
    "cols": {"rows": ["Item"], "columns": ["Key"]},
    "nest": {"rows": ["Region", "Item"], "columns": ["Key"]},
    "mpage": {"filters": ["Key"], "rows": ["Item"]},
    "mrows": {"rows": ["Key"], "columns": ["Item"]},
}
# a case: (the table, what points at an item or the subtotals, Key's items gone, a new date there)
CASES: dict[str, tuple[str, tuple[Any, ...], tuple[int, ...], bool]] = {
    "pg_1_g1": ("page", ("page", 1), (1,), False),
    "pg_0_g0": ("page", ("page", 0), (0,), False),
    "pg_3_g3": ("page", ("page", 3), (3,), False),
    "pg_2_g0": ("page", ("page", 2), (0,), False),
    "pg_1_g12": ("page", ("page", 1), (1, 2), False),
    "pg_1_g1_new": ("page", ("page", 1), (1,), True),
    "df_1_g1": ("rows", ("show", "difference", 1), (1,), False),
    "df_0_g0": ("rows", ("show", "difference", 0), (0,), False),
    "df_3_g3": ("rows", ("show", "difference", 3), (3,), False),
    "df_2_g0": ("rows", ("show", "difference", 2), (0,), False),
    "df_1_g1_new": ("rows", ("show", "difference", 1), (1,), True),
    "pc_1_g1": ("rows", ("show", "percent", 1), (1,), False),
    "so_1_g1": ("cols", ("sort", 1), (1,), False),
    "so_0_g0": ("cols", ("sort", 0), (0,), False),
    "so_3_g3": ("cols", ("sort", 3), (3,), False),
    "so_2_g0": ("cols", ("sort", 2), (0,), False),
    "ct_count": ("nest", ("count", ("countA",)), (), False),
    "ct_count_max": ("nest", ("count", ("countA", "max")), (), False),
    "pm_3_g3": ("mpage", ("page", 3), (3,), False),
    "pm_3_g2": ("mpage", ("page", 3), (2,), False),
    "dm_3_g3": ("mrows", ("show", "difference", 3), (3,), False),
    "dm_3_g2": ("mrows", ("show", "difference", 3), (2,), False),
}
ERRORS = (2, 9)  # the records whose Qty is an error in ct_*


def base_records(base: str) -> list[tuple[Any, ...]]:
    """A table's records."""
    keys: list[Any] = MIXED if base in ("mpage", "mrows") else KEYS
    return [(keys[KEYS.index(r[0])], *r[1:]) for r in RECORDS]


def records(case: str) -> list[tuple[Any, ...]]:
    """The records a case's refresh reads (an error as its text)."""
    base, spec, gone, new = CASES[case]
    out = [list(r) for r in base_records(base)]
    for r, (key, *_) in zip(out, RECORDS, strict=True):
        if KEYS.index(key) in gone:
            left = [k for k in range(len(KEYS)) if k not in gone]
            r[0] = NEW if new else out[4 * left[0]][0]
    if spec[0] == "count":
        for k in ERRORS:
            out[k][3] = "#N/A"
    return [tuple(r) for r in out]


def build(path: Path, base: str) -> None:
    """The source workbook: the table's records on ``Data``, an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(FIELDS))
    for r, record in enumerate(base_records(base), 2):
        data.append(list(record))
        if isinstance(record[0], dt.datetime):
            data.cell(r, 1).number_format = "yyyy-mm-dd"
    wb.create_sheet("Pivot")
    wb.save(path)


def _field(book: _Book, at: int, edit: Any) -> None:
    text = book.get(_TABLE)
    m = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S))[at]
    element = edit(m[0])
    assert element != m[0]
    book.put(_TABLE, text[: m.start()] + element + text[m.end() :])


def case_file(case: str, path: Path) -> None:
    """A case's workbook before the refresh."""
    base, spec, _, _ = CASES[case]
    book = _Book(TEMPLATES / f"{base}.xlsx")
    for r, (old, new) in enumerate(zip(base_records(base), records(case), strict=True), 2):
        if old[0] != new[0] and isinstance(old[0], str):  # a text gone, a number there
            book.sub(_DATA, rf'<c r="A{r}"[^>]*>.*?</c>', f'<c r="A{r}"><v>{new[0]}</v></c>')
        elif old[0] != new[0]:
            day = (new[0] - D(1899, 12, 30)).days
            book.sub(_DATA, rf'(<c r="A{r}"[^>]*><v>)[^<]*', rf"\g<1>{day}")
        if old[3] != new[3]:
            book.sub(_DATA, rf'<c r="D{r}"[^>]*>.*?</c>', f'<c r="D{r}" t="e"><v>{new[3]}</v></c>')
    if spec[0] == "page":
        book.sub(_TABLE, '<pageField fld="0"', f'<pageField fld="0" item="{spec[1]}"')
    elif spec[0] == "show":
        shown = f'showDataAs="{spec[1]}" baseField="0" baseItem="{spec[2]}"'
        book.sub(_TABLE, r'(<dataField [^>]*?)baseField="0" baseItem="0"', rf"\1{shown}")
    elif spec[0] == "sort":
        scope = (
            '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references '
            'count="2"><reference field="4294967294" count="1" selected="0"><x v="0"/></reference>'
            f'<reference field="0" count="1" selected="0"><x v="{spec[1]}"/></reference>'
            "</references></pivotArea></autoSortScope>"
        )
        _field(book, 2, lambda e: e.replace("<pivotField ", '<pivotField sortType="descending" ', 1)
               .replace("</pivotField>", scope + "</pivotField>"))  # fmt: skip
    else:
        functions: tuple[str, ...] = spec[1]
        flags = "".join(f' {f}Subtotal="1"' for f in functions)
        totals = "".join(f'<item t="{f}"/>' for f in functions)

        def by_function(e: str) -> str:
            e = e.replace("<pivotField ", f'<pivotField defaultSubtotal="0"{flags} ', 1)
            n = e.count("<item ") - 1 + len(functions)
            e = re.sub(r'<items count="\d+"', f'<items count="{n}"', e)
            return e.replace('<item t="default"/>', totals)

        _field(book, 1, by_function)
        book.sub(_TABLE, r'(<dataField name=")Sum( of Qty" fld="3")', r'\1Count\2 subtotal="count"')
    book.save(path)


def rows(case: str, copy: Path, again: Path) -> list[str]:
    """``pivot_options``' rows of a refresh's copy and its page fields; whether the second
    refresh's are the same."""

    def read_copy(path: Path) -> list[str]:
        pages = re.findall(r"<pageField\b[^>]*>", _Book(path).get(_TABLE))
        return [*option_rows(case, path), f"{case}\tpages\t\t\t{pages!r}"]

    out, second = read_copy(copy), read_copy(again)
    return [*out, f"{case}\tagain\t\t\t{'same' if second == out else second!r}"]


# Excel for Windows --------------------------------------------------------------------------


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each table and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for base in only or BASES:
            spec = BASES[base]
            file = f"{base}.xlsx"
            files[file] = Path(tmp) / file
            build(files[file], base)
            steps = [
                {"op": "open"},
                {"op": "pivot_table", "source": f"Data!A1:D{len(RECORDS) + 1}",
                 "destination": "Pivot!A3", "name": "PT", **spec,
                 "values": [{"field": "Qty", "function": "sum"}]},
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
    """``tests/captures/windows/pivot_gone.tsv`` and its manifest."""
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
        body += rows(case, *(result / "artifacts" / f"{case}.{c}.xlsx" for c in ("saved", "again")))
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_gone_probe.py",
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
    """Excel for Mac's refreshes of each case: ``pivot_gone_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        paths = [CONTAINER / f"xlrecalc_pq_{case}{end}.xlsx" for end in ("", "_saved", "_again")]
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
        "# generator: capture/pivot_gone_probe.py (mac), capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   opened and refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_gone_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refreshes of each case")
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
