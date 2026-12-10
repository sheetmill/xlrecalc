"""Grouped fields sorted, value filters over computed values, filters on fields of mixed kinds.

    uv run python -m capture.pivot_rest_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_rest_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_rest_probe mac                    # drives Excel for Mac

Other probes' tables changed in file form. ``s_*``: a field of groups sorted (``sortType``), over
``capture/pivot_group_filters_probe.py``'s tables and ``pivot_groups``' templates ``g_d`` and
``g_y``. ``v_*``: a value filter over a calculated field, or over Sum of Qty shown as another
value, on ``capture/pivot_calc_probe.py``'s table ``r`` (rows Region), written as
``capture/pivot_citem_probe.py`` writes such data fields. ``x_*``: a label or a date filter on a
field of mixed kinds (a number, a text, logicals, errors, a date and a blank), ``pivot_discrete``'s
table ``k``, as it is or with the field's number format changed. ``b_*``: one on its table ``d``, a
field of dates, a record's date (the last one's first record) blanked. Excel opens each, refreshes
it twice and saves a copy after each (``refresh_pivot``, a step of the job format's version after
the one ``capture/job.py`` cites; Mac: ``capture/pivot_refresh_only.applescript`` over the file,
then over its copy). ``rows`` reads what ``pivot_filter``'s does, the group fields named by their
groups; a row ``again`` says the second copy gives the same.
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
from capture import pivot_citem_probe as ci
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_filter_probe import _TABLE, HEADER, F, _add_filters, _top, filter_xml
from capture.pivot_filter_probe import rows as filter_rows
from capture.pivot_group_filters_probe import DISCRETE, table_file
from capture.pivot_slicer_probe import _Book

NAME = "pivot_rest"
# a sort: (the table, the cache field sorted, ascending or descending)
_SORTED = {"g_my_range": {"months": 4, "years": 5}, "g_q": {"quarters": 4}, "g_d7": {"days": 4},
           "g_d": {"day": 4}, "g_y": {"year": 4}, "n10": {"num": 2},
           "auto": {"months": 3, "quarters": 4, "years": 5}}  # fmt: skip
SORTS = {
    f"s_{table}_{name}_{order[:-6]}": (table, field, order)
    for table, fields in _SORTED.items()
    for name, field in fields.items()
    for order in ("ascending", "descending")
}
_REV = ("calc_field", "Rev", "Qty*Price", "Sum of Rev")
_PCT, _RUN = ("show", "percentOfTotal", None, 0), ("show", "runTotal", "Region", 0)
_DIFF = ("show", "difference", "Region", 0)


def _gt(value: float, measure: int = 0) -> Any:
    return F("Name", "valueGreaterThan", value, measure=measure)


# a value filter on Region: (the data field's change, the filter)
VALUES: dict[str, tuple[tuple[Any, ...], Any]] = {
    "v_calc_gt": (_REV, _gt(450, 1)),
    "v_calc_top": (_REV, _top("Name", "count", 1, measure=1)),
    "v_calc_bottom": (_REV, _top("Name", "count", 1, False, measure=1)),
    "v_beside_calc": (_REV, _gt(29)),
    "v_pct_gt": (_PCT, _gt(0.35)),
    "v_pct_gt_raw": (_PCT, _gt(35)),
    "v_pct_top": (_PCT, _top("Name", "count", 1)),
    "v_run_gt": (_RUN, _gt(60)),
    "v_run_gt_raw": (_RUN, _gt(29)),
    "v_run_top": (_RUN, _top("Name", "count", 1)),
    "v_diff_gt": (_DIFF, _gt(10)),
    "v_diff_top": (_DIFF, _top("Name", "count", 1)),
}
# a filter on Item of mixed kinds: (its number format or None, the filter)
MIXED: dict[str, tuple[int | None, Any]] = {
    "x_contains_2": (None, F("Name", "captionContains", "2")),
    "x_contains_2_14": (14, F("Name", "captionContains", "2")),
    "x_contains_slash": (None, F("Name", "captionContains", "/")),
    "x_contains_slash_14": (14, F("Name", "captionContains", "/")),
    "x_contains_dash": (None, F("Name", "captionContains", "-")),
    "x_contains_colon": (None, F("Name", "captionContains", ":")),
    "x_contains_colon_14": (14, F("Name", "captionContains", ":")),
    "x_true": (None, F("Name", "captionEqual", "TRUE")),
    "x_begins_t": (None, F("Name", "captionBeginsWith", "t")),
    "x_error": (None, F("Name", "captionBeginsWith", "#")),
    "x_not_error": (None, F("Name", "captionNotBeginsWith", "#")),
    "x_gt_a": (None, F("Name", "captionGreaterThan", "a")),
    "x_lt_a": (None, F("Name", "captionLessThan", "a")),
    "x_gt_0": (None, F("Name", "captionGreaterThan", "0")),
    "x_lt_99999": (None, F("Name", "captionLessThan", "99999")),
    "x_date_after": (None, F("Name", "dateNewerThan", "1990-01-01")),
    "x_date_december": (None, F("Name", "M12")),
    "x_top": (None, _top("Name", "count", 2)),
}
# a filter on Item, dates but for one blank
BLANKED: dict[str, Any] = {
    "b_after": F("Name", "dateNewerThan", "2024-06-01"),
    "b_not_equal": F("Name", "dateNotEqual", "2024-01-05"),
    "b_december": F("Name", "M12"),
    "b_label": F("Name", "captionContains", "2024"),
    "b_label_blank": F("Name", "captionEqual", "(blank)"),
    "b_top": _top("Name", "count", 2),
}
# Region sorted by a calculated field's values, whose order is not the Sum of Qty's
BY_CALCULATED = {"o_calc_up": "ascending", "o_calc_down": "descending"}
_RATIO = ("calc_field", "Ratio", "Price/Qty", "Sum of Ratio")
CASES = (*SORTS, *VALUES, *MIXED, *BLANKED, *BY_CALCULATED)


def case_file(case: str, path: Path) -> None:
    """A case's workbook before the refresh."""
    if case in SORTS:
        table, field, order = SORTS[case]
        table_file(table, path)
        book = _Book(path)
        text = book.get(_TABLE)
        fields = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S))
        m = fields[field]
        element = re.sub(r"\s+sortType=\"\w+\"", "", m[0])
        element = element.replace("<pivotField", f'<pivotField sortType="{order}"', 1)
        book.put(_TABLE, text[: m.start()] + element + text[m.end() :])
        book.save(path)
        return
    if case in BY_CALCULATED:
        ci._write("r", [], [_RATIO], path)
        book = _Book(path)
        scope = (
            '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references '
            'count="1"><reference field="4294967294" count="1" selected="0"><x v="1"/></reference>'
            "</references></pivotArea></autoSortScope></pivotField>"
        )
        book.sub(
            _TABLE, r"<pivotField (.*?)</pivotField>",
            rf'<pivotField sortType="{BY_CALCULATED[case]}" \1{scope}',
        )  # fmt: skip
        book.save(path)
        return
    if case in VALUES:
        change, spec = VALUES[case]
        ci._write("r", [], [change], path)
    elif case in BLANKED:
        shutil.copyfile(DISCRETE / "d.xlsx", path)
        spec = BLANKED[case]
    else:
        shutil.copyfile(DISCRETE / "k.xlsx", path)
        number_format, spec = MIXED[case]
    book = _Book(path)
    if case in MIXED and number_format is not None:
        book.sub(_TABLE, r"<pivotField ", f'<pivotField numFmtId="{number_format}" ')
        cache = "xl/pivotCache/pivotCacheDefinition1.xml"
        pattern = r'(<cacheField name="Item" numFmtId=)"\d+"'
        book.sub(cache, pattern, rf'\g<1>"{number_format}"')
    if case in BLANKED:
        sheet = "xl/worksheets/sheet1.xml"
        book.sub(sheet, r'<c r="A6"([^>]*?)(?:/>|>.*?</c>)', '<c r="A6"/>')
    xml = filter_xml("name", spec, 1).replace('fld="1"', 'fld="0"', 1)
    _add_filters(book, _TABLE, [xml], None)
    book.save(path)


def rows(case: str, copy: Path, again: Path) -> list[str]:
    """``pivot_filter``'s rows of a refresh's copy; whether the second refresh's are the same."""
    out = filter_rows(case, copy, groups_first=True)
    second = filter_rows(case, again, groups_first=True)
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
    """``tests/captures/windows/pivot_rest.tsv`` and its manifest."""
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
        "# generator: capture/pivot_rest_probe.py",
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
    """Excel for Mac's refreshes of each case: ``pivot_rest_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        paths = [CONTAINER / f"xlrecalc_px_{case}{end}.xlsx" for end in ("", "_saved", "_again")]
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
        "# generator: capture/pivot_rest_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   opened and refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_rest_probe", __doc__)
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
