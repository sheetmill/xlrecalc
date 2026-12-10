"""A grouped field's source changed past its grouping: a blank, a text or another kind arriving.

    uv run python -m capture.pivot_group_breaks_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_group_breaks_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_group_breaks_probe mac                    # drives Excel for Mac

Each case is one of ``capture/pivot_group_filters_probe.py``'s grouped tables (dates grouped by
Excel itself, by years and months, by quarters, by 7 days, numbers by 10) with one cell of the
grouped column rewritten (``CHANGES``) after Excel grouped it, with the column's number format or,
for a number among dates and a date among numbers, its own. Excel opens it, refreshes the table
and saves a copy, then refreshes again and saves another (``refresh_pivot``, a step of the job
format's version after the one ``capture/job.py`` cites; Mac:
``capture/pivot_refresh_only.applescript`` over the file, then over its copy). ``rows`` reads what
``pivot_filter``'s does, the group fields named by their groups, and the parts a writer gives:
``cacheField``, each cache field's element, and ``pivotField``, each pivot field's, the axes' fields
(``axes``) and the cell styles' count aside. A row ``again`` says the second copy gives the same. A
refresh Excel refuses is a row ``error``.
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
import zipfile
from collections.abc import Sequence
from pathlib import Path

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_filter_probe import HEADER
from capture.pivot_filter_probe import rows as filter_rows
from capture.pivot_group_filters_probe import table_file
from capture.pivot_slicer_probe import _Book

NAME = "pivot_group_breaks"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_TABLE = "xl/pivotTables/pivotTable1.xml"
# what arrives: the cell's attribute and content
CHANGES: dict[str, tuple[str, str]] = {
    "blank": ("", ""),
    "text": (' t="inlineStr"', "<is><t>none</t></is>"),
    "logical": (' t="b"', "<v>1</v>"),
    "error": (' t="e"', "<v>#N/A</v>"),
    "number": ("", "<v>5.5</v>"),  # with the column's style: among dates, a date
    "plain": (" ", "<v>5.5</v>"),
    "plain_inside": (" ", "<v>45400</v>"),
    "date": (' s="1"', "<v>45400</v>"),  # a date, the style of the dates' column
}
# table: (the grouped column, the row rewritten)
TABLES = {"auto": ("A", 4), "g_my_range": ("A", 12), "g_q": ("A", 12), "g_d7": ("A", 12),
          "n10": ("C", 12)}  # fmt: skip
CASES: dict[str, tuple[str, str]] = {
    f"{table}_{change}": (table, change)
    for table in TABLES
    for change in ("blank", "text", "logical", "error", "number")
    if change in ("blank", "text") or (table in ("g_my_range", "n10") and change != "number")
    or (table, change) == ("g_my_range", "number")
}  # fmt: skip
CASES |= {
    f"{table}_{change}": (table, change)
    for table, change in (
        ("auto", "plain"), ("auto", "plain_inside"), ("g_my_range", "plain"),
        ("g_my_range", "plain_inside"), ("g_q", "plain_inside"), ("g_d7", "plain"), ("n10", "date"),
    )
}  # fmt: skip


def case_file(case: str, path: Path) -> None:
    """The case's grouped table, one cell of the grouped column rewritten."""
    table, change = CASES[case]
    table_file(table, path)
    book = _Book(path)
    column, row = TABLES[table]
    kind, body = CHANGES[change]
    sheet = "xl/worksheets/sheet1.xml"

    def cell(m: re.Match[str]) -> str:
        style = re.search(r'\bs="\d+"', m[1])
        own = change in ("plain", "plain_inside", "date")  # a style of its own, or General
        attrs = (
            f' r="{column}{row}"' + (f" {style[0]}" if style and not own else "") + kind.rstrip()
        )
        return f"<c{attrs}>{body}</c>" if body else f"<c{attrs}/>"

    book.sub(sheet, rf'<c r="{column}{row}"([^>]*?)(?:/>|>.*?</c>)', cell)
    book.save(path)


def _rows(case: str, copy: Path) -> list[str]:
    out = filter_rows(case, copy, groups_first=True)
    with zipfile.ZipFile(copy) as z:
        cache, table = z.read(_CACHE).decode("utf-8"), z.read(_TABLE).decode("utf-8")
    for tag, text in (("cacheField", cache), ("pivotField", table)):
        for k, m in enumerate(re.finditer(rf"<{tag}\b[^>]*?(?:/>|>.*?</{tag}>)", text, re.S)):
            out.append(f"{case}\t{tag}\t{k}\t\t{m[0]!r}")
    axes = re.findall(r"<(?:row|col|page)Fields\b.*?</(?:row|col|page)Fields>", table, re.S)
    out.append(f"{case}\taxes\t\t\t{''.join(axes)!r}")
    return out


def rows(case: str, copy: Path, again: Path) -> list[str]:
    """A refresh's copy's rows; whether the second refresh's are the same, or they."""
    out, second = _rows(case, copy), _rows(case, again)
    out.append(f"{case}\tagain\t\t\t{'same' if second == out else second!r}")
    return out


# Excel for Windows --------------------------------------------------------------------------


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
    """``tests/captures/windows/pivot_group_breaks.tsv`` and its manifest."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    body = []
    books = {w["file"].removesuffix(".xlsx"): w["steps"] for w in outcome["workbooks"]}
    for case in CASES:
        failed = next((s for s in books[case][:2] if s["status"] != "ok"), None)
        if failed is not None:
            body.append(f"{case}\terror\t{failed['op']}\t\t")
            continue
        copies = [result / "artifacts" / f"{case}.{copy}.xlsx" for copy in ("saved", "again")]
        body += rows(case, *copies)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_group_breaks_probe.py",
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
    """Excel for Mac's refreshes of each case: ``pivot_group_breaks_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        paths = [CONTAINER / f"xlrecalc_pw_{case}{end}.xlsx" for end in ("", "_saved", "_again")]
        for p in paths:
            p.unlink(missing_ok=True)
        case_file(case, paths[0])
        outcomes = [
            osascript(str(script), str(source), str(copy))
            for source, copy in itertools.pairwise(paths)
        ]
        if all(got.startswith("ok") for got in outcomes):
            body += rows(case, paths[1], paths[2])
        elif outcomes[0].startswith("error at refresh"):
            body.append(f"{case}\terror\trefresh_pivot\t\t")
        else:
            raise SystemExit(f"Excel for Mac, {case}: {outcomes}")
        for p in paths:
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_group_breaks_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   opened and refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_group_breaks_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refreshes of each case")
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
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
