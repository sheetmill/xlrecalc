"""New items beside hidden ones: "Include new items in manual filter", off and on.

    uv run python -m capture.pivot_new_items_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_new_items_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_new_items_probe mac                  # drives Excel for Mac

Each case of ``CASES`` is another probe's table (``tests/captures/pivot_*_templates/``) changed in
file form: an item hidden (``h``), on the rows, the columns or the report filters (with
``multipleItemSelectionAllowed``), or left out by a slicer; the source rewritten so that a new item
arrives (``_new``), the hidden one has no record any more (``_gone``), both, or a hidden item gone
before has records again (``back``); and the field's ``includeNewItemsInFilter`` left out (``off``)
or ``1`` (``on``). Excel opens each, refreshes the table twice and saves a copy after each
(``refresh_pivot``, a step of the job format's version after the one ``capture/job.py`` cites; Mac:
``capture/pivot_refresh_only.applescript`` over the file, then over its copy). ``rows`` reads what
``pivot_options``' does and the page fields (``pages``); a row ``again`` gives the second copy's
where they differ.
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
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any

from capture import (
    _cli,
    pivot_calc_probe,
    pivot_discrete_probe,
    pivot_gone_probe,
    pivot_groups_probe,
    pivot_slicer_probe,
)
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_filter_probe import _TABLE, HEADER
from capture.pivot_filter_probe import _records as write_cells
from capture.pivot_filter_probe import rows as filter_rows
from capture.pivot_slicer_probe import _Book, _select

NAME = "pivot_new_items"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
D = dt.datetime
# a table: its template, its source's fields and records
TABLES: dict[str, tuple[str, Sequence[str], Sequence[tuple[Any, ...]]]] = {
    "calc": ("pivot_calc_templates", pivot_calc_probe.FIELDS, pivot_calc_probe.RECORDS),
    "gone": ("pivot_gone_templates", pivot_gone_probe.FIELDS, pivot_gone_probe.RECORDS),
    "groups": ("pivot_group_templates", ("Date", "Short", "Num", "Amount"),
               pivot_groups_probe.RECORDS),
    "discrete": ("pivot_discrete_templates", pivot_discrete_probe.FIELDS,
                 pivot_discrete_probe.RECORDS),
    "slicer": ("pivot_slicer_templates", pivot_slicer_probe.FIELDS, pivot_slicer_probe.RECORDS),
}  # fmt: skip


def _all(old: object, new: object) -> Callable[[int, object], object]:
    return lambda k, v: new if v == old else v


def _one(at: int, new: object) -> Callable[[int, object], object]:
    return lambda k, v: new if k == at else v


# a case: (table, template, the field filtered, its hidden shared items, the source column
# rewritten, how, more)
_BASES: dict[str, tuple[str, str, int, tuple[int, ...], str, Any, str]] = {
    "rows_new": ("calc", "r", 0, (2,), "Region", _one(4, "South"), ""),
    "rows_gone": ("calc", "r", 0, (2,), "Region", _all("West", "East"), ""),
    "rows_gone_new": ("calc", "r", 0, (2,), "Region", _all("West", "South"), ""),
    "rows_back": ("calc", "r", 0, (), "Region", _one(4, "South"), "back"),
    "rows_back_new": ("calc", "r", 0, (2,), "Region", _one(4, "South"), "back"),
    "rows_sorted_new": ("calc", "r", 0, (2,), "Region", _one(4, "Aland"), "sorted"),
    "inner_new": ("calc", "ri", 1, (1,), "Item", _one(0, "C"), ""),
    "columns_new": ("calc", "rc", 1, (1,), "Item", _one(0, "C"), ""),
    "columns_gone": ("calc", "rc", 1, (1,), "Item", _all("B", "A"), ""),
    "filters_new": ("calc", "rp", 1, (1,), "Item", _one(0, "C"), "multiple"),
    "filters_gone": ("calc", "rp", 1, (1,), "Item", _all("B", "A"), "multiple"),
    "filters_gone_new": ("calc", "rp", 1, (1,), "Item", _all("B", "C"), "multiple"),
    "dates_new": ("gone", "page", 0, (1,), "Key", _one(0, D(2024, 2, 25)), "multiple"),
    "dates_gone_new": ("gone", "page", 0, (1,), "Key", _all(D(2024, 2, 20), D(2024, 2, 25)),
                       "multiple"),
    "ranges_new": ("groups", "n10", 2, (2,), "Num", _one(0, 108.0), ""),
    "years_new": ("groups", "g_y", 4, (1,), "Date", _one(3, D(2026, 5, 5)), ""),
    "hand_new": ("discrete", "g_t_mid", 4, (2,), "Item", _one(0, "kiwi"), ""),
    "hand_base_new": ("discrete", "g_t_mid", 0, (1,), "Item", _one(0, "kiwi"), ""),
    "slicer_new": ("slicer", "one", 0, (2, 3), "Region", _one(0, "Alpha"), "slicer"),
    "slicer_gone": ("slicer", "one", 0, (2,), "Region", _all("North", "East"), "slicer"),
    "slicer_off_axis_new": ("slicer", "one", 1, (2, 4), "Product", _one(0, "kiwi"), "slicer"),
    "slicer_off_axis_gone_new": ("slicer", "one", 1, (2,), "Product", _all("banana", "kiwi"),
                                 "slicer"),
}  # fmt: skip
CASES = tuple(f"{base}_{state}" for base in _BASES for state in ("off", "on"))


def source(case: str) -> dict[str, list[Any]]:
    """The columns a case's refresh reads (an error as its text)."""
    table, _, _, _, column, change, _ = _BASES[case.rpartition("_")[0]]
    _, fields, records = TABLES[table]
    out = {f: list(c) for f, c in zip(fields, zip(*records, strict=True), strict=True)}
    out[column] = [change(k, v) for k, v in enumerate(out[column])]
    return out


def case_file(case: str, path: Path) -> None:
    """A case's workbook before the refresh."""
    base, _, state = case.rpartition("_")
    table, template, at, hidden, column, change, more = _BASES[base]
    folder, fields, records = TABLES[table]
    if table == "groups":  # its source written over the template's
        pivot_groups_probe.build(template, path)
        book = _Book(path)
    else:
        book = _Book(CAPTURES / folder / f"{template}.xlsx")
    letter = "ABCDEFGHIJ"[fields.index(column)]
    cells: dict[str, object] = {}
    for k, record in enumerate(records):
        old = record[fields.index(column)]
        new = change(k, old)
        if new != old:
            cells[f"{letter}{k + 2}"] = (
                (new - D(1899, 12, 30)).days if isinstance(new, dt.datetime) else new
            )
    write_cells(book, cells)

    def field(m: re.Match[str]) -> str:
        e = m[0]
        for x in hidden:
            e, n = re.subn(rf'<item x="{x}"/>', f'<item h="1" x="{x}"/>', e)
            assert n == 1, (case, x)
        added = ' includeNewItemsInFilter="1"' if state == "on" else ""
        added += ' multipleItemSelectionAllowed="1"' if more == "multiple" else ""
        added += ' sortType="ascending"' if more == "sorted" else ""
        if more == "back":  # South had records once, and was hidden
            e = e.replace('<item t="default"/>', '<item h="1" m="1" x="3"/><item t="default"/>')
            e = e.replace('<items count="4">', '<items count="5">')
        return e.replace("<pivotField", "<pivotField" + added, 1)

    xml = book.get(_TABLE)
    m = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", xml, re.S))[at]
    book.put(_TABLE, xml[: m.start()] + field(m) + xml[m.end() :])
    if more == "back":
        book.sub(_CACHE, r'<sharedItems count="3">(.*?)</sharedItems>',
                 r'<sharedItems count="4">\1<s v="South"/></sharedItems>')  # fmt: skip
    if more == "slicer":
        values = pivot_slicer_probe.shared_values(book.get(_CACHE), fields[at])
        _select(book, fields[at], [v for k, v in enumerate(values) if k not in hidden])
    book.put(_CACHE, re.sub(r' refreshedBy="[^"]*"', "", book.get(_CACHE)))
    book.save(path)


def rows(case: str, copy: Path, again: Path) -> list[str]:
    """``pivot_options``' rows of a refresh's copy and its page fields; the second refresh's
    where they differ."""

    def read_copy(path: Path) -> list[str]:
        pages = re.findall(r"<pageField\b[^>]*>", _Book(path).get(_TABLE))
        out = filter_rows(case, path, groups_first=True)
        return [*out, f"{case}\tpages\t\t\t{pages!r}"]

    out, second = read_copy(copy), read_copy(again)
    return [*out, f"{case}\tagain\t\t\t{'same' if second == out else second!r}"]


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
    """``tests/captures/windows/pivot_new_items.tsv`` and its manifest."""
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
        "# generator: capture/pivot_new_items_probe.py",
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
    """Excel for Mac's refreshes of each case: ``pivot_new_items_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        paths = [CONTAINER / f"xlrecalc_pn_{case}{end}.xlsx" for end in ("", "_saved", "_again")]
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
        "# generator: capture/pivot_new_items_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   opened and refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_new_items_probe", __doc__)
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
