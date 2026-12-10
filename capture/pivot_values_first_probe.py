"""Subtotals by function under the values field, in the totals across the other axis.

    uv run python -m capture.pivot_values_first_probe bases JOB_ID OUT_DIR [BASE...]  # Windows
    uv run python -m capture.pivot_values_first_probe templates RESULT_DIR   # its copies, stripped
    uv run python -m capture.pivot_values_first_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_values_first_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_values_first_probe mac                    # drives Excel for Mac

With the values field outside a row field, a column field and two data fields or more, Excel shows
that field's subtotals by function in the Grand Total column as 0 or ``#DIV/0!`` unless a data field
keeps what they need. Excel for Windows builds the tables of ``BASES`` over ``RECORDS``
(``pivot_table``, ``pivot_settings``), the values field last on the columns and the subtotals
automatic; the copies, stripped, are in ``tests/captures/pivot_values_first_templates/``. On each
platform Excel then lays each case out itself: it opens the template (``CASES``; with items hidden
or a calculated field added in file form first, and refreshed), moves the values field and sets the
subtotals by function (Windows: ``pivot_settings``; Mac:
``capture/pivot_values_first.applescript``), and saves a copy, then refreshes the table
(``refresh_pivot``) and saves another. ``rows`` reads what ``pivot_options``' does from the first; a
row ``again`` says the second gives the same. ``pivot_settings`` and ``refresh_pivot`` are steps of
the job format's version after the one ``capture/job.py`` cites.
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
from capture.pivot_filter_probe import _TABLE, HEADER
from capture.pivot_options_probe import rows as option_rows
from capture.pivot_slicer_probe import _Book, shared_values

NAME = "pivot_values_first"
TEMPLATES = CAPTURES / "pivot_values_first_templates"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
FIELDS = ("Region", "Item", "Kind", "Year", "Half", "Amount", "Qty", "Mixed", "Err")
_AMOUNTS = [3, 7, 2, 9, 4, 11, 6, 5, 8, 13, 2.5, 10, 12, 1, 6, 14, 9, 3, 15, 7, 5, 4, 8, 2]
_QTYS = [5, 1, 8, 2, 7, 3, 9, 4, 6, 2, 11, 5, 3, 10, 4, 1, 12, 6, 2, 8, 7, 9, 1, 13]
RECORDS: list[tuple[Any, ...]] = [
    (region, item, "CD"[(k // 4) % 2], 2024 + k % 2, "H1" if k % 3 else "H2", _AMOUNTS[k], _QTYS[k],
     None if k in (3, 8) else "x" if k in (5, 14) else _AMOUNTS[k], "#N/A" if k == 9 else _QTYS[k])
    for k, (region, item) in enumerate(
        (r, i) for r in ("X", "Y", "Z") for i in ("A", "B") for _ in range(4)
    )
]  # fmt: skip
"""A text ``#N/A`` is the error. Mixed: Amount's numbers, two blanks and two texts among them."""
FUNCTIONS = (
    "sum", "count", "average", "max", "min", "product", "count_nums", "stdev", "stdevp", "var",
    "varp",
)  # fmt: skip
"""The subtotal functions, as the job format names them, in the file's order."""
_RI, _Y = ["Region", "Item"], ["Year"]
_SM = [("Amount", "sum"), ("Qty", "max")]
# a base: (rows, columns, data fields, its settings)
Base = tuple[list[str], list[str], list[tuple[str, str]], list[dict[str, Any]]]
BASES: dict[str, Base] = {
    **{f"two_{f}": (_RI, _Y, [("Amount", f), ("Amount", f)], []) for f in FUNCTIONS},
    "sum_max": (_RI, _Y, _SM, []),
    "avg_count": (_RI, _Y, [("Amount", "average"), ("Qty", "count")], []),
    "var_min": (_RI, _Y, [("Amount", "var"), ("Qty", "min")], []),
    "sum_nums": (_RI, _Y, [("Amount", "sum"), ("Qty", "count_nums")], []),
    "sum_avg": (_RI, _Y, [("Amount", "sum"), ("Amount", "average")], []),
    "three": (_RI, _Y, [*_SM, ("Amount", "count")], []),
    "rows3": (["Region", "Item", "Kind"], _Y, _SM, []),
    "rows1": (["Region"], _Y, _SM, []),
    "cols2": (_RI, ["Year", "Half"], _SM, []),
    "cols0": (_RI, [], _SM, []),
    "one": (_RI, _Y, [("Amount", "sum")], []),
    "mixed": (_RI, _Y, [("Mixed", "sum"), ("Mixed", "max")], []),
    "mixed_count": (_RI, _Y, [("Mixed", "count"), ("Amount", "sum")], []),
    "err_sum": (_RI, _Y, [("Err", "sum"), ("Amount", "max")], []),
    "err_count": (_RI, _Y, [("Err", "count"), ("Err", "count_nums")], []),
    "pct": (_RI, _Y, _SM, [{"data_field": "Sum of Amount", "calculation": "percent_of_total"}]),
    "run": (_RI, _Y, _SM, [{"data_field": "Sum of Amount", "calculation": "running_total",
                            "base_field": "Region"}]),
    "pct_col": (_RI, _Y, _SM, [{"data_field": "Sum of Amount",
                                "calculation": "percent_of_column"}]),
}  # fmt: skip
_ALL = FUNCTIONS
# a case: (its base, where the values field goes: (axis, place) or None, the subtotals by field,
# changes in file form: ("hide", field, value), ("calc", name, formula))
Case = tuple[str, tuple[str, int] | None, dict[str, Sequence[str]], tuple[tuple[Any, ...], ...]]
_FIRST = ("rows", 1)
_MIN_AVG = ["min", "average"]
CASES: dict[str, Case] = {
    **{f"k_{f}": (f"two_{f}", _FIRST, {"Region": _ALL}, ()) for f in FUNCTIONS},
    "k_sum_max": ("sum_max", _FIRST, {"Region": _ALL}, ()),
    "k_avg_count": ("avg_count", _FIRST, {"Region": _ALL}, ()),
    "k_var_min": ("var_min", _FIRST, {"Region": _ALL}, ()),
    "k_sum_avg": ("sum_avg", _FIRST, {"Region": _ALL}, ()),
    "k_three": ("three", _FIRST, {"Region": _ALL}, ()),
    # one function, two, the innermost field's, both fields'
    "n_one_kept": ("sum_max", _FIRST, {"Region": ["sum"]}, ()),
    "n_one_not": ("sum_max", _FIRST, {"Region": ["count"]}, ()),
    "n_two": ("sum_max", _FIRST, {"Region": ["average", "min"]}, ()),
    "n_inner": ("sum_max", _FIRST, {"Item": _ALL}, ()),
    "n_both": ("sum_max", _FIRST, {"Region": ["count", "max"], "Item": ["min", "average"]}, ()),
    # three row fields, one
    "r3_outer": ("rows3", _FIRST, {"Region": _ALL}, ()),
    "r3_middle": ("rows3", _FIRST, {"Item": _ALL}, ()),
    "r3_inner": ("rows3", _FIRST, {"Kind": _ALL}, ()),
    "r3_two": ("rows3", _FIRST, {"Region": ["count"], "Item": ["min", "var"]}, ()),
    "r1": ("rows1", _FIRST, {"Region": _ALL}, ()),
    # blanks and texts, errors
    "m_mixed": ("mixed", _FIRST, {"Region": _ALL}, ()),
    "m_count": ("mixed_count", _FIRST, {"Region": _ALL}, ()),
    "e_sum": ("err_sum", _FIRST, {"Region": _ALL}, ()),
    "e_count": ("err_count", _FIRST, {"Region": _ALL}, ()),
    # items hidden on the rows, the innermost field and the columns
    "h_region": ("sum_max", _FIRST, {"Region": _ALL}, (("hide", "Region", "Y"),)),
    "h_item": ("sum_max", _FIRST, {"Region": _ALL}, (("hide", "Item", "B"),)),
    "h_year": ("sum_max", _FIRST, {"Region": _ALL}, (("hide", "Year", 2025),)),
    # a calculated field, values shown as others
    "f_calc": ("sum_max", _FIRST, {"Region": _ALL}, (("calc", "AQ", "Amount*Qty"),)),
    "s_pct": ("pct", _FIRST, {"Region": _ALL}, ()),
    "s_run": ("run", _FIRST, {"Region": ["sum", "count", "average"]}, ()),
    "s_pct_col": ("pct_col", _FIRST, {"Region": ["sum", "count", "average"]}, ()),
    # two column fields, subtotals by function on one, the values first on the columns
    "c2_rows": ("cols2", _FIRST, {"Region": _ALL}, ()),
    "c2_year": ("cols2", _FIRST, {"Year": ["sum", "count", "average"]}, ()),
    "c2_both": ("cols2", _FIRST, {"Region": ["count", "sum"], "Year": ["count", "sum"]}, ()),
    "t_year": ("cols2", ("columns", 1), {"Year": _ALL}, ()),
    "t_region": ("sum_max", ("columns", 1), {"Region": _ALL}, ()),
    # the values between, last and on the columns; no column field; one data field
    "p_between": ("sum_max", ("rows", 2), {"Region": _ALL}, ()),
    "p_last": ("sum_max", ("rows", 3), {"Region": _ALL}, ()),
    "p_columns": ("sum_max", None, {"Region": _ALL}, ()),
    "p_r3_second": ("rows3", ("rows", 2), {"Item": _ALL}, ()),
    "p_cols0": ("cols0", _FIRST, {"Region": _ALL}, ()),
    "p_one": ("one", None, {"Region": _ALL}, ()),
    # the same function on another field: inside, outside the values, on the columns
    "g_inner": ("sum_max", _FIRST, {"Region": _MIN_AVG, "Item": _MIN_AVG}, ()),
    "g_outside": ("rows3", ("rows", 2), {"Region": _MIN_AVG, "Item": _MIN_AVG}, ()),
    "g_outer_other": ("rows3", ("rows", 2), {"Region": ["product"], "Item": _MIN_AVG}, ()),
    "g_both_inside": ("rows3", _FIRST, {"Region": _MIN_AVG, "Item": _MIN_AVG}, ()),
    "g_columns": ("cols2", _FIRST, {"Region": _MIN_AVG, "Year": _MIN_AVG}, ()),
    "k_sum_nums": ("sum_nums", _FIRST, {"Region": _ALL}, ()),
    "g_t_inner": ("cols2", ("columns", 1), {"Year": _MIN_AVG, "Half": _MIN_AVG}, ()),
    "g_t_outside": ("cols2", ("columns", 2), {"Year": _MIN_AVG, "Half": _MIN_AVG}, ()),
    "e_inner": ("err_count", _FIRST, {"Region": ["count", "max"], "Item": ["max"]}, ()),
    "e_outer": ("err_count", _FIRST, {"Region": ["count", "max"]}, ()),
}


def build(path: Path) -> None:
    """The source workbook: ``RECORDS`` on ``Data``, an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(FIELDS))
    for record in RECORDS:
        data.append(list(record))
    wb.create_sheet("Pivot")
    wb.save(path)


def case_file(case: str, path: Path) -> bool:
    """A case's template with its changes in file form; whether it needs a refresh first."""
    from capture.pivot_citem_probe import _calc_field

    base, _, _, changes = CASES[case]
    book = _Book(TEMPLATES / f"{base}.xlsx")
    for change in changes:
        if change[0] == "calc":
            _, name, formula = change
            cache, table = _calc_field(
                book.get(_CACHE), book.get(_TABLE), name, formula, f"Sum of {name}"
            )
            book.put(_CACHE, cache)
            book.put(_TABLE, table)
            continue
        _, field, value = change
        shared = shared_values(book.get(_CACHE), field)
        x = next(k for k, v in enumerate(shared) if v == value)
        text = book.get(_TABLE)
        pattern = r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)"
        m = list(re.finditer(pattern, text, re.S))[FIELDS.index(field)]
        assert f'<item x="{x}"/>' in m[0]
        element = m[0].replace(f'<item x="{x}"/>', f'<item h="1" x="{x}"/>')
        book.put(_TABLE, text[: m.start()] + element + text[m.end() :])
    book.save(path)
    return bool(changes)


def rows(case: str, laid: Path, again: Path) -> list[str]:
    """``pivot_options``' rows of the table as laid out; whether a refresh gives the same."""
    out, second = option_rows(case, laid), option_rows(case, again)
    return [*out, f"{case}\tagain\t\t\t{'same' if second == out else second!r}"]


# Excel for Windows --------------------------------------------------------------------------


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each base's table and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    simple = {"sum", "count", "average", "max", "min"}  # what pivot_table's values take
    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for base in only or BASES:
            on_rows, columns, data, settings = BASES[base]
            file = f"{base}.xlsx"
            files[file] = Path(tmp) / file
            build(files[file])
            first, *others = data
            made: list[dict[str, Any]] = [
                {"add_data_field": field, "function": function} for field, function in others
            ]
            if first[1] not in simple:  # summed first, then the function given
                made.insert(0, {"data_field": f"Sum of {first[0]}", "function": first[1]})
            made += settings
            pivot = {
                "source": f"Data!A1:I{len(RECORDS) + 1}", "destination": "Pivot!A3", "name": "PT",
                "rows": on_rows, **({"columns": columns} if columns else {}),
                "values": [{"field": first[0],
                            "function": first[1] if first[1] in simple else "sum"}],
            }  # fmt: skip
            steps: list[dict[str, Any]] = [{"op": "open"}, {"op": "pivot_table", **pivot}]
            if made:
                steps.append({"op": "pivot_settings", "pivot": "PT", "settings": made})
            steps += [
                {"op": "save_as", "name": f"{base}.built.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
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
    """Each case laid out by Excel, a copy saved, the table refreshed and another saved."""
    from capture.errors_trusted_probe import _manifest, _write_job

    refresh = {"op": "refresh_pivot", "pivot": "PT", "how": "table"}
    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for case in only or CASES:
            file = f"{case}.xlsx"
            files[file] = Path(tmp) / file
            changed = case_file(case, files[file])
            _, place, subtotals, _ = CASES[case]
            settings: list[dict[str, Any]] = []
            if place is not None:
                settings.append({"values_orientation": place[0], "values_position": place[1]})
            settings += [{"field": f, "subtotals": list(fs)} for f, fs in subtotals.items()]
            steps: list[dict[str, Any]] = [
                {"op": "open"},
                *([refresh] if changed else []),
                {"op": "pivot_settings", "pivot": "PT", "settings": settings},
                {"op": "save_as", "name": f"{case}.laid.xlsx", "format": "xlsx"},
                refresh,
                {"op": "save_as", "name": f"{case}.again.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each case laid out and refreshed", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_values_first.tsv`` and its manifest."""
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
        body += rows(case, *(result / "artifacts" / f"{case}.{c}.xlsx" for c in ("laid", "again")))
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_values_first_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook, moves",
        "#   its pivot table's values field, sets its subtotals by function and saves a copy, then",
        "#   refreshes the table and saves another",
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
    """Excel for Mac lays each case out: ``pivot_values_first_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_values_first.applescript"
    body = []
    for case in CASES:
        paths = [CONTAINER / f"xlrecalc_pv_{case}{end}.xlsx" for end in ("", "_laid", "_again")]
        for p in paths:
            p.unlink(missing_ok=True)
        changed = case_file(case, paths[0])
        _, place, subtotals, _ = CASES[case]
        axis, at = place or ("keep", 0)
        fields = [f"{f}={','.join(fs)}" for f, fs in subtotals.items()]
        got = osascript(
            str(script), *map(str, paths), "yes" if changed else "no", axis, str(at), *fields
        )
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
        "# generator: capture/pivot_values_first_probe.py (mac),",
        "#   capture/pivot_values_first.applescript",
        "# method: each case's workbook opened, its table's values field moved and subtotals by",
        "#   function set, a copy saved; the table refreshed and another copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_values_first_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac lays each case out")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the tables")
    basing.add_argument("job", metavar="JOB")
    basing.add_argument("out", type=Path, metavar="OUT")
    basing.add_argument("only", nargs="*", metavar="BASE")
    copying = _cli.action(actions, "templates", "the bases job's copies as the templates")
    copying.add_argument("result", type=Path, metavar="RESULT")
    jobbing = _cli.action(actions, "job", "write the Windows job that lays each case out")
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
