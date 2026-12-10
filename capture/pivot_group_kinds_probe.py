"""Which kinds of values a grouped column may hold before and after a refresh that keeps it grouped.

    uv run python -m capture.pivot_group_kinds_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_group_kinds_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_group_kinds_probe mac                    # drives Excel for Mac

``months``, ``days`` and ``numbers`` are xlio's tables ``blank_*``, grouped by Excel for Mac over a
column with a blank (by months and years, by 7 days, by 10; in
``tests/captures/pivot_group_kinds_templates/``); ``bounded``, ``below`` and ``late`` are
``numbers`` and ``months`` with the first group's start given in file form; ``auto`` and ``n10``
those of ``capture/pivot_group_filters_probe.py``, grouped over dates or numbers alone. ``dates``
and ``dated`` are not grouped: ``pivot_discrete``' table ``d``, dates alone, one of them gone, and
``pivot_keys``' ``text_date``, its texts gone. A case rewrites cells of the column (``CASES``: a
letter a cell of ``KINDS``), and Excel opens it, refreshes the table and saves a copy, then
refreshes again and saves another (``refresh_pivot``, a step of the job format's version after the
one ``capture/job.py`` cites; Mac: ``capture/pivot_refresh_only.applescript`` over the file, then
over its copy). ``rows`` reads what ``pivot_group_breaks``' does; a row ``again`` says the second
copy gives the same, or (Mac) that Excel does not open the first: numbers still grouped with another
kind than blanks among them.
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
from typing import Any
from xml.sax.saxutils import unescape

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_filter_probe import HEADER
from capture.pivot_filter_probe import rows as filter_rows
from capture.pivot_group_filters_probe import DISCRETE, table_file
from capture.pivot_keys_probe import TEMPLATES as KEYS
from capture.pivot_keys_probe import Error
from capture.pivot_slicer_probe import _Book

NAME = "pivot_group_kinds"
TEMPLATES = CAPTURES / "pivot_group_kinds_templates"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_TABLE = "xl/pivotTables/pivotTable1.xml"
# a value: its attributes past the cell's reference (a date with the column's style), its content
KINDS: dict[str, tuple[str, str]] = {
    "b": ("", ""),
    "t": (' t="inlineStr"', "<is><t>none</t></is>"),
    "e": (' t="e"', "<v>#N/A</v>"),
    "l": (' t="b"', "<v>1</v>"),
    "n": ("", "<v>7</v>"),
    "d": (' s="{date}"', "<v>45351</v>"),
}
# a table: (the grouped column, the rows rewritten, the first of them blank in xlio's tables)
_NUMBERS, _DATES = ("B", (6, 7, 8)), ("A", (6, 7, 8))
TABLES: dict[str, tuple[str, tuple[int, ...]]] = {
    "months": _DATES,
    "days": _DATES,
    "auto": _DATES,
    "numbers": _NUMBERS,
    "n10": ("C", (6, 7, 8)),
    "bounded": _NUMBERS,
    "below": _NUMBERS,
    "late": _DATES,
    "in_place": _DATES,
    "in_place_late": _DATES,
    "dates": ("A", (2, 8)),  # the records of one date
    "dated": ("A", (2, 4)),  # the two texts, a date between them
}
# the cells from the first on, each a kind ("." leaves it)
_FIRST = {
    "numbers": ["...", "n", "t", "e", "l", "d", ".t", ".e", ".l", ".d", "te", ".te", "tt", ".b"],
    "months": ["...", "d", "t", "e", "l", "n", ".t", ".e", ".l", ".n", ".b"],
    "days": ["e", ".e"],
    "bounded": ["...", "n"],
    "below": ["..."],
    "late": ["..."],
    "dates": ["dd", "tt", "bb", "nn", "t."],
    "dated": ["dd", "dt", "bd", "nd"],
    "n10": ["bt", "be", "te"],
    "auto": ["bt", "be", "te"],
    "in_place": ["...", ".b"],
    "in_place_late": ["..."],
}
CASES: dict[str, tuple[str, str]] = {
    f"{table}_{change.replace('.', 'x')}": (table, change)
    for table, changes in _FIRST.items()
    for change in changes
}


def _in_place(book: _Book) -> None:
    """The months of Date in Date itself, as earlier versions of Excel group the finest period,
    not in a field beside it."""
    cache = book.get(_CACHE)
    fields = re.findall(r"<cacheField\b[^>]*?(?:/>|>.*?</cacheField>)", cache, re.S)
    k = next(n for n, f in enumerate(fields) if 'groupBy="months"' in f)
    group = re.search(r'<fieldGroup base="0">(.*?)</fieldGroup>', fields[k], re.S)
    assert group is not None
    date = re.sub(r'<fieldGroup par="\d+"/>',
                  f'<fieldGroup par="{k}" base="0">{group[1]}</fieldGroup>', fields[0])  # fmt: skip
    assert date != fields[0]
    cache = cache.replace(fields[k], "").replace(fields[0], date)
    count = len(fields)
    cache = cache.replace(f'<cacheFields count="{count}"', f'<cacheFields count="{count - 1}"')
    book.put(_CACHE, cache)
    table = book.get(_TABLE)
    own = re.findall(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", table, re.S)
    months = own[k].replace("<pivotField ", '<pivotField numFmtId="165" ', 1)
    table = table.replace("".join(own), "".join([months, *own[1:k], *own[k + 1 :]]))
    table = table.replace(f'<pivotFields count="{count}"', f'<pivotFields count="{count - 1}"')

    def place(m: re.Match[str]) -> str:
        x = int(m[1])
        return f'<field x="{0 if x == k else x - (x > k)}"/>'

    book.put(_TABLE, re.sub(r'<field x="(\d+)"/>', place, table))


def case_file(case: str, path: Path) -> None:
    """The case's grouped table, cells of the grouped column rewritten."""
    table, change = CASES[case]
    if table in ("auto", "n10"):
        table_file(table, path)
    elif table in ("dates", "dated"):
        shutil.copyfile(DISCRETE / "d.xlsx" if table == "dates" else KEYS / "text_date.xlsx", path)
    else:
        name = {
            "bounded": "numbers",
            "below": "numbers",
            "late": "months",
            "in_place": "months",
            "in_place_late": "months",
        }.get(table, table)
        shutil.copyfile(TEMPLATES / f"{name}.xlsx", path)
    book = _Book(path)
    if table in ("bounded", "below"):  # the first group's start given, past some numbers or none
        start = "10" if table == "bounded" else "2"
        book.sub(_CACHE, r'<rangePr startNum="2.5"', f'<rangePr autoStart="0" startNum="{start}"')
    elif table in ("late", "in_place_late"):
        given = r'\1autoStart="0" \2startDate="2024-02-01T00:00:00"'
        book.sub(_CACHE, r'(<rangePr )([^>]*)startDate="[^"]*"', given, count=2)
    if table.startswith("in_place"):
        _in_place(book)
    column, places = TABLES[table]
    sheet = "xl/worksheets/sheet1.xml"
    date = re.search(r'<c r="A\d+"[^>]*\bs="(\d+)"', book.get(sheet))
    assert date is not None
    for row, kind in zip(places, change, strict=False):
        if kind == ".":
            continue
        attrs, body = KINDS[kind]
        ref = f"{column}{row}"
        new = f'<c r="{ref}"{attrs.format(date=date[1])}>{body}</c>' if body else f'<c r="{ref}"/>'
        if f'<c r="{ref}"' in book.get(sheet):
            book.sub(sheet, rf'<c r="{ref}"[^>]*?(?:/>|>.*?</c>)', lambda m, new=new: new)
        else:  # a blank Excel left out
            before = "" if column == "A" else rf'(?:<c r="A{row}"[^>]*?(?:/>|>.*?</c>))?'
            book.sub(sheet, rf'(<row r="{row}"[^>]*>{before})', lambda m, new=new: m[1] + new)
    book.save(path)


def records(path: Path) -> list[list[Any]]:
    """The source a workbook's refresh reads: ``Data``'s rows, headers first, an error as its text
    (``Error``); a number in the first column's date style is a date."""
    book = _Book(path)
    texts = re.findall(r"<si>.*?</si>", book.get("xl/sharedStrings.xml"), re.S)
    shared = [unescape("".join(re.findall(r"<t[^>]*>([^<]*)</t>", t))) for t in texts]
    sheet = book.get("xl/worksheets/sheet1.xml")
    date = re.search(r'<c r="A\d+"[^>]*\bs="(\d+)"', sheet)
    assert date is not None
    out = []
    for row in re.findall(r"<row .*?</row>", sheet, re.S):
        cells: dict[str, Any] = {}
        for column, attrs, body in re.findall(r'<c r="([A-Z])\d+"([^>]*?)(?:/>|>(.*?)</c>)', row):
            kind = re.search(r'\bt="(\w+)"', attrs)
            v = re.search(r"<v>([^<]*)</v>", body)
            if kind and kind[1] == "inlineStr":
                cells[column] = "".join(re.findall(r"<t[^>]*>([^<]*)</t>", body))
            elif v is None:
                cells[column] = None
            elif kind and kind[1] == "s":
                cells[column] = shared[int(v[1])]
            elif kind and kind[1] == "e":
                cells[column] = Error(v[1])
            elif kind and kind[1] == "b":
                cells[column] = v[1] == "1"
            elif f's="{date[1]}"' in attrs:
                seconds = round(float(v[1]) * 86400)
                cells[column] = dt.datetime(1899, 12, 30) + dt.timedelta(seconds=seconds)
            else:
                cells[column] = float(v[1])
        out.append([cells.get(c) for c in "ABCD"[: len(out[0]) if out else len(cells)]])
    return out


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


def rows(case: str, copy: Path, again: Path | None) -> list[str]:
    """A refresh's copy's rows; whether the second refresh's are the same, or they."""
    out = _rows(case, copy)
    if again is None:
        return [*out, f"{case}\tagain\t\t\t{'not opened'!r}"]
    second = _rows(case, again)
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
    """``tests/captures/windows/pivot_group_kinds.tsv`` and its manifest."""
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
        "# generator: capture/pivot_group_kinds_probe.py",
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
    """Excel for Mac's refreshes of each case: ``pivot_group_kinds_mac.tsv``."""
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
        if outcomes[0].startswith("ok") and outcomes[1].startswith("error at open"):
            body += rows(case, paths[1], None)
        elif all(got.startswith("ok") for got in outcomes):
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
        "# generator: capture/pivot_group_kinds_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   opened and refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_group_kinds_probe", __doc__)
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
