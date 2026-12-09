"""Field filters: pivot tables refreshed with label, value, Top 10 and date filters.

    uv run python -m capture.pivot_filter_probe bases JOB_ID OUT_DIR [BASE...]  # Windows
    uv run python -m capture.pivot_filter_probe templates RESULT_DIR      # its copies, stripped
    uv run python -m capture.pivot_filter_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_filter_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_filter_probe mac                       # drives Excel for Mac

The source (``Data``, ``RECORDS``) holds 20 records of Cat (``X``, ``Y``), Name (texts in mixed
case, texts holding ``*``, ``?`` and ``~``, the text ``"123"``, the number 45 and a blank), Num
(numbers), Date (days around 2026-12-09, three of them on that day at 00:00, 15:30 and 23:59),
Amount and Qty. Excel for Windows builds the bases (``PT`` at ``Pivot!A3``, the job format's
``pivot_table``; the ``bases`` job): rows Name with Sum of Amount (``name``), and Sum of Qty
(``name2``), rows Num (``num``), rows Date (``date``), the same grouped by Excel's default for a
date field, months (``dg``: ``press_keys``, Alt+Shift+Right, Enter), rows Cat and Name
(``nest``), rows Name and columns Cat (``cols``); and over sources of their own, rows Name with
Sum of Amount: totals of both signs (``neg``, ``neg2``) and texts led by symbols (``sym``). Its
copies, stripped (``capture/strip.py``), are the templates in
``tests/captures/pivot_filter_templates/``.

Each case of ``CASES`` writes filters into its base's pivot table in file form (``filters``:
ECMA-376's ``filter`` with its ``autoFilter``, as ``filter_xml`` writes them), and may hide
items, rewrite records of ``Data`` (which the cache does not hold yet) or change the written
filter. Excel applies a written filter at a refresh: it opens each case, refreshes its pivot table
(Windows: the job format's ``refresh_pivot``; Mac: ``capture/pivot_refresh_only.applescript``) and
saves a copy, from which ``rows`` reads every cell of ``Pivot``, each pivot field's items and
flags, the data fields, the row and column items, and the ``filters`` part as Excel rewrote it
(the relative date filters' ``val``, the day of the refresh, among them).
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
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_slicer_probe import _Book

NAME = "pivot_filter"
TEMPLATES = CAPTURES / "pivot_filter_templates"
HEADER = "# columns: case, kind, where, attributes or type, value (Python repr)"
FIELDS = ("Cat", "Name", "Num", "Date", "Amount", "Qty")
D = dt.datetime
RECORDS: list[tuple[object, ...]] = [
    ("X", "Apple", 5, D(2026, 12, 9), 50, 1),
    ("X", "apricot", 10, D(2026, 12, 9, 15, 30), 40, 2),
    ("Y", "Banana", 25, D(2026, 12, 8), 30, 3),
    ("Y", "a*b", 100, D(2026, 12, 10), 30, 4),
    ("X", "a?c", 2.5, D(2026, 12, 5), 20, 5),
    ("Y", "a~b", 1000, D(2026, 12, 6), 10, 6),
    ("X", "Cherry pie", 9, D(2026, 12, 12), 70, 7),
    ("Y", "123", 5, D(2026, 12, 13), 15, 8),
    ("X", 45, 10, D(2026, 11, 15), 25, 9),
    ("Y", "Zed", 25, D(2027, 1, 4), 60, 10),
    ("X", None, 100, D(2026, 1, 1), 5, 11),
    ("Y", "Apple", 2.5, D(2025, 12, 31), 35, 12),
    ("X", "Banana", 1000, D(2026, 7, 4), -10, 13),
    ("Y", "Kiwi", 9, D(2026, 12, 9, 23, 59), 45, 14),
    ("Y", "kiwi fruit", 5, D(2026, 10, 1), 8, 15),
    ("X", "Mango", 25, D(2026, 9, 30), 12, 16),
    ("Y", "Mango", 10, D(2026, 11, 30), 18, 17),
    ("X", "Plum", 100, D(2027, 3, 1), 22, 18),
    ("Y", "Plum", 9, D(2024, 2, 29), 3, 19),
    ("X", "Fig", 2.5, D(2025, 6, 15), 7, 20),
]
SYMBOLS = ["!a", "#a", "$a", "%a", "&a", "(a", "*a", ",a", "-a", ".a", "/a", ":a", ";a", "?a",
           "@a", "[a", "\\a", "^a", "_a", "`a", "{a", "|a", "}a", "~a", "+a", "<a", "=a", ">a",
           "'a", "0a", "a", "b"]  # fmt: skip
SMALL: dict[str, list[tuple[object, ...]]] = {  # sources of their own: Name, Amount
    "neg": [("A", 50), ("B", 30), ("C", -20), ("D", 10), ("E", -40)],
    "neg2": [("A", 10), ("B", -50), ("C", 5)],
    "sym": [(s, 1) for s in SYMBOLS],
}
SMALL_FIELDS = ("Name", "Amount")
_GROUP: dict[
    str, object
] = {  # the Grouping dialog on the first date, Enter: Excel's default grouping
    "op": "press_keys",
    "id": "group",
    "sheet": "Pivot",
    "select": "A4",
    "keys": [{"chord": ["alt", "shift", "right"]}, {"wait": 3}, {"key": "enter"}, {"wait": 2}],
}
BASES: dict[str, dict[str, object]] = {  # base: pivot fields (values: Sum of Amount by default)
    "name": {"rows": ["Name"]},
    "name2": {"rows": ["Name"], "values": ["Amount", "Qty"]},
    "num": {"rows": ["Num"]},
    "date": {"rows": ["Date"]},
    "dg": {"rows": ["Date"]},
    "nest": {"rows": ["Cat", "Name"]},
    "cols": {"rows": ["Name"], "columns": ["Cat"]},
    "neg": {"rows": ["Name"]},
    "neg2": {"rows": ["Name"]},
    "sym": {"rows": ["Name"]},
}
GROUPED = {"dg"}


def fields_of(base: str) -> tuple[str, ...]:
    """A base's source fields, in the cache's order."""
    return SMALL_FIELDS if base in SMALL else FIELDS


def records_of(base: str) -> list[tuple[object, ...]]:
    """A base's records."""
    return SMALL.get(base, RECORDS)


# A filter: (field, file type, value1, value2, options); options: "measure" (iMeasureFld),
# "top" (False: top10 top="0"), "eval" (evalOrder).
Spec = tuple[str, str, Any, Any, dict[str, Any]]


def F(field: str, kind: str, v1: Any = None, v2: Any = None, **options: Any) -> Spec:  # noqa: N802
    """A filter of ``CASES``."""
    return (field, kind, v1, v2, options)


def _top(field: str, kind: str, v: float, top: bool = True, **options: Any) -> Spec:
    return F(field, kind, v, None, measure=options.pop("measure", 0), top=top, **options)


# A case: (base, filters, multipleFieldFilters or None, changes). Changes: ("hide", field,
# values): the field's items of those values hidden; ("records", {cell: value}): Data's cells
# rewritten; ("sub", pattern, replacement): the table's XML changed.
Case = tuple[str, list[Spec], str | None, list[tuple[Any, ...]]]
_DYNAMIC = (
    "today yesterday tomorrow thisWeek lastWeek nextWeek thisMonth lastMonth nextMonth thisQuarter "
    "lastQuarter nextQuarter thisYear lastYear nextYear yearToDate Q4 M12 M2"
)
CASES: dict[str, Case] = {
    # label filters on Name
    "l_eq_apple": ("name", [F("Name", "captionEqual", "apple")], None, []),
    "l_eq_star": ("name", [F("Name", "captionEqual", "a*")], None, []),
    "l_eq_tilde": ("name", [F("Name", "captionEqual", "a~*b")], None, []),
    "l_eq_q": ("name", [F("Name", "captionEqual", "a?b")], None, []),
    "l_ne": ("name", [F("Name", "captionNotEqual", "Apple")], None, []),
    "l_begins": ("name", [F("Name", "captionBeginsWith", "a")], None, []),
    "l_notbegins": ("name", [F("Name", "captionNotBeginsWith", "k")], None, []),
    "l_ends": ("name", [F("Name", "captionEndsWith", "e")], None, []),
    "l_notends": ("name", [F("Name", "captionNotEndsWith", "e")], None, []),
    "l_contains": ("name", [F("Name", "captionContains", "i")], None, []),
    "l_notcontains": ("name", [F("Name", "captionNotContains", "an")], None, []),
    "l_gt": ("name", [F("Name", "captionGreaterThan", "b")], None, []),
    "l_ge": ("name", [F("Name", "captionGreaterThanOrEqual", "kiwi")], None, []),
    "l_lt5": ("name", [F("Name", "captionLessThan", "5")], None, []),
    "l_le": ("name", [F("Name", "captionLessThanOrEqual", "apricot")], None, []),
    "l_between": ("name", [F("Name", "captionBetween", "b", "d")], None, []),
    "l_notbetween": ("name", [F("Name", "captionNotBetween", "b", "d")], None, []),
    "l_num_gt9": ("num", [F("Num", "captionGreaterThan", "9")], None, []),
    "l_num_begins1": ("num", [F("Num", "captionBeginsWith", "1")], None, []),
    "l_num_eq25": ("num", [F("Num", "captionEqual", "2.5")], None, []),
    "l_date_begins": ("date", [F("Date", "captionBeginsWith", "2026-12")], None, []),
    # value filters (name2: Sum of Amount, measure 0; Sum of Qty, measure 1)
    "v_gt_amt": ("name2", [F("Name", "valueGreaterThan", 30, measure=0)], None, []),
    "v_gt_qty": ("name2", [F("Name", "valueGreaterThan", 30, measure=1)], None, []),
    "v_eq": ("name2", [F("Name", "valueEqual", 20, measure=0)], None, []),
    "v_ne": ("name2", [F("Name", "valueNotEqual", 20, measure=0)], None, []),
    "v_ge": ("name2", [F("Name", "valueGreaterThanOrEqual", 30, measure=0)], None, []),
    "v_lt": ("name2", [F("Name", "valueLessThan", 10, measure=0)], None, []),
    "v_le": ("name2", [F("Name", "valueLessThanOrEqual", 10, measure=0)], None, []),
    "v_between": ("name2", [F("Name", "valueBetween", 20, 30, measure=0)], None, []),
    "v_notbetween": ("name2", [F("Name", "valueNotBetween", 20, 30, measure=0)], None, []),
    "t_top3": ("name2", [_top("Name", "count", 3)], None, []),
    "t_top6_tie": ("name2", [_top("Name", "count", 6)], None, []),
    "t_bot2": ("name2", [_top("Name", "count", 2, False)], None, []),
    "t_bot6_tie": ("name2", [_top("Name", "count", 6, False)], None, []),
    "t_toppct50": ("name2", [_top("Name", "percent", 50)], None, []),
    "t_botpct10": ("name2", [_top("Name", "percent", 10, False)], None, []),
    "t_topsum200": ("name2", [_top("Name", "sum", 200)], None, []),
    "t_botsum20": ("name2", [_top("Name", "sum", 20, False)], None, []),
    "t_top2_qty": ("name2", [_top("Name", "count", 2, measure=1)], None, []),
    "n_inner_top1": ("nest", [_top("Name", "count", 1)], None, []),
    "n_inner_gt30": ("nest", [F("Name", "valueGreaterThan", 30, measure=0)], None, []),
    "n_outer_gt": ("nest", [F("Cat", "valueGreaterThan", 245, measure=0)], None, []),
    "n_outer_label": ("nest", [F("Cat", "captionEqual", "x")], None, []),
    "c_gt": ("cols", [F("Name", "valueGreaterThan", 40, measure=0)], None, []),
    # date filters
    "d_eq": ("date", [F("Date", "dateEqual", "2026-12-09")], None, []),
    "d_ne": ("date", [F("Date", "dateNotEqual", "2026-12-09")], None, []),
    "d_older": ("date", [F("Date", "dateOlderThan", "2026-01-01")], None, []),
    "d_older_eq": ("date", [F("Date", "dateOlderThanOrEqual", "2026-01-01")], None, []),
    "d_newer": ("date", [F("Date", "dateNewerThan", "2026-12-12")], None, []),
    "d_newer_eq": ("date", [F("Date", "dateNewerThanOrEqual", "2026-12-12")], None, []),
    "d_between": ("date", [F("Date", "dateBetween", "2026-12-08", "2026-12-10")], None, []),
    "d_notbetween": ("date", [F("Date", "dateNotBetween", "2026-12-08", "2026-12-10")], None, []),
    **{f"d_{k.lower()}": ("date", [F("Date", k)], None, []) for k in _DYNAMIC.split()},
    # several filters on one field; hidden items
    "m_label_value": (
        "name",
        [F("Name", "captionBeginsWith", "a"), F("Name", "valueGreaterThan", 30, measure=0)],
        "1",
        [],
    ),
    "m_label_value_off": (
        "name",
        [F("Name", "captionBeginsWith", "a"), F("Name", "valueGreaterThan", 30, measure=0)],
        None,
        [],
    ),
    "h_label": ("name", [F("Name", "captionBeginsWith", "a")], None, [("hide", "Name", ["Apple"])]),
    # held out for the ordered label rule; filters dropped; several filters
    "h_lt_b": ("name", [F("Name", "captionLessThan", "b")], None, []),
    "h_ge_1": ("name", [F("Name", "captionGreaterThanOrEqual", "1")], None, []),
    "h_gt_tilde": ("name", [F("Name", "captionGreaterThan", "a~")], None, []),
    "h_eq_blank": ("name", [F("Name", "captionEqual", "(blank)")], None, []),
    "h_num_lt_text": ("num", [F("Num", "captionLessThan", "a")], None, []),
    "h_num_contains0": ("num", [F("Num", "captionContains", "0")], None, []),
    "h_date_contains": ("date", [F("Date", "captionContains", "2026")], None, []),
    "h_date_value": ("date", [F("Date", "valueGreaterThan", 30, measure=0)], None, []),
    "h_num_date": ("num", [F("Num", "dateNewerThan", "1900-01-05")], None, []),
    "h_v_none": ("name2", [F("Name", "valueGreaterThan", 1000, measure=0)], None, []),
    "h_top_all": ("name2", [_top("Name", "count", 50)], None, []),
    "h_botpct_tie": ("name2", [_top("Name", "percent", 3, False)], None, []),
    "h_n_outer_top1": ("nest", [_top("Cat", "count", 1)], None, []),
    "h_c_top2": ("cols", [_top("Name", "count", 2)], None, []),
    "h_m_label_top": (
        "name",
        [F("Name", "captionBeginsWith", "a"), _top("Name", "count", 2)],
        "1",
        [],
    ),
    "h_m_top_label": (
        "name",
        [_top("Name", "count", 2), F("Name", "captionBeginsWith", "a")],
        "1",
        [],
    ),
    "h_m_two_label": (
        "name",
        [F("Name", "captionBeginsWith", "a"), F("Name", "captionEndsWith", "b")],
        "1",
        [],
    ),
    "h_two_fields": (
        "nest",
        [F("Cat", "captionEqual", "y"), _top("Name", "count", 2)],
        None,
        [],
    ),
    "p_stale_week": (
        "date",
        [F("Date", "thisWeek")],
        None,
        [
            (
                "sub",
                r'<dynamicFilter type="thisWeek"/>',
                '<dynamicFilter type="thisWeek" val="46000" maxVal="46007"/>',
            )
        ],
    ),
    "p_measure_oob": ("name", [F("Name", "valueGreaterThan", 30, measure=1)], None, []),
    # a refresh with items appearing and vanishing
    "r_label_new": (
        "name",
        [F("Name", "captionBeginsWith", "a")],
        None,
        [("records", {"B21": "avocado", "B10": "Zebra"})],
    ),
    "r_top_change": ("name2", [_top("Name", "count", 3)], None, [("records", {"E11": 100})]),
    "r_hidden_new": (
        "name",
        [F("Name", "captionBeginsWith", "a")],
        None,
        [("hide", "Name", ["Apple"]), ("records", {"B21": "avocado"})],
    ),
    # value filters in order: on two fields, and two on one field (evalOrder written)
    "e_default": ("nest", [_top("Cat", "count", 1), _top("Name", "count", 2)], None, []),
    "e_elem_rev": ("nest", [_top("Name", "count", 2), _top("Cat", "count", 1)], None, []),
    "e_cat_first": (
        "nest",
        [_top("Cat", "count", 1, eval=0), _top("Name", "count", 2, eval=1)],
        None,
        [],
    ),
    "e_name_first": (
        "nest",
        [_top("Cat", "count", 1, eval=1), _top("Name", "count", 2, eval=0)],
        None,
        [],
    ),
    "vv_t_default": (
        "name",
        [F("Name", "valueLessThan", 65, measure=0), _top("Name", "count", 3)],
        "1",
        [],
    ),
    "vv_t_rev": (
        "name",
        [_top("Name", "count", 3), F("Name", "valueLessThan", 65, measure=0)],
        "1",
        [],
    ),
    "vv_t_eval": (
        "name",
        [F("Name", "valueLessThan", 65, measure=0, eval=1), _top("Name", "count", 3, eval=0)],
        "1",
        [],
    ),
    "n_date_between": ("name", [F("Date", "dateBetween", "2026-12-08", "2026-12-10")], None, []),
    # Top 10 by percent and sum over totals of both signs
    "neg_toppct50": ("neg", [_top("Name", "percent", 50)], None, []),
    "neg_botpct50": ("neg", [_top("Name", "percent", 50, False)], None, []),
    "neg_topsum60": ("neg", [_top("Name", "sum", 60)], None, []),
    "neg_botsum_m30": ("neg", [_top("Name", "sum", -30, False)], None, []),
    "neg_botsum10": ("neg", [_top("Name", "sum", 10, False)], None, []),
    "neg_botsum_m100": ("neg", [_top("Name", "sum", -100, False)], None, []),
    "neg_topsum_m10": ("neg", [_top("Name", "sum", -10)], None, []),
    "neg2_toppct50": ("neg2", [_top("Name", "percent", 50)], None, []),
    # texts led by symbols, compared as labels
    "sym_none": ("sym", [], None, []),
    "sym_gt_hash": ("sym", [F("Name", "captionGreaterThan", "#a")], None, []),
    "sym_lt_under": ("sym", [F("Name", "captionLessThan", "_a")], None, []),
    "sym_gt_plus": ("sym", [F("Name", "captionGreaterThan", "+a")], None, []),
    "sym_lt_dash": ("sym", [F("Name", "captionLessThan", "-b")], None, []),
    # a date field grouped by months
    "g_none": ("dg", [], None, []),
    "g_month": ("dg", [F("Date", "thisMonth")], None, []),
    "g_between": ("dg", [F("Date", "dateBetween", "2026-12-08", "2026-12-10")], None, []),
    "g_today": ("dg", [F("Date", "today")], None, []),
    "g_top": ("dg", [_top("Date", "count", 2)], None, []),
    "g_value": ("dg", [F("Date", "valueGreaterThan", 40, measure=0)], None, []),
}


def build(path: Path, base: str) -> None:
    """The source workbook: the base's records on ``Data`` (dates shown so), an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(fields_of(base)))
    for r, record in enumerate(records_of(base), 2):
        for c, value in enumerate(record, 1):
            cell = data.cell(r, c)
            cell.value = value
            if isinstance(value, str):
                cell.data_type = "s"  # "=a" a text, not a formula
            if isinstance(value, dt.datetime):
                timed = value.hour or value.minute
                cell.number_format = "yyyy-mm-dd hh:mm" if timed else "yyyy-mm-dd"
    wb.create_sheet("Pivot")
    wb.save(path)


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each base's pivot table (``only`` those named) and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for base, spec in BASES.items():
            if only and base not in only:
                continue
            name = f"{base}.xlsx"
            files[name] = Path(tmp) / name
            build(files[name], base)
            values: list[str] = spec.get("values", ["Amount"])  # type: ignore[assignment]
            pivot: dict[str, object] = {
                "source": f"Data!A1:{'BF'[base not in SMALL]}{len(records_of(base)) + 1}",
                "destination": "Pivot!A3",
                "name": "PT",
                **{k: v for k, v in spec.items() if k != "values"},
                "values": [{"field": v, "function": "sum"} for v in values],
            }
            steps: list[dict[str, object]] = [
                {"op": "open"},
                {"op": "pivot_table", **pivot},
                *([_GROUP] if base in GROUPED else []),
                {"op": "save_as", "name": f"{base}.built.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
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
        if not (result / "artifacts" / f"{base}.built.xlsx").exists():
            continue  # a job of some bases only
        strip(result / "artifacts" / f"{base}.built.xlsx", TEMPLATES / f"{base}.xlsx")
        print(TEMPLATES / f"{base}.xlsx")


# The filters in file form ----------------------------------------------------------------------

_TABLE = "xl/pivotTables/pivotTable1.xml"
_OPS = {"Equal": "equal", "NotEqual": "notEqual", "GreaterThan": "greaterThan",
        "GreaterThanOrEqual": "greaterThanOrEqual", "LessThan": "lessThan",
        "LessThanOrEqual": "lessThanOrEqual"}  # fmt: skip
_DATE_OPS = {
    "dateOlderThan": "lessThan", "dateOlderThanOrEqual": "lessThanOrEqual",
    "dateNewerThan": "greaterThan", "dateNewerThanOrEqual": "greaterThanOrEqual",
}  # fmt: skip
DYNAMIC = frozenset({
    "tomorrow", "today", "yesterday", "nextWeek", "thisWeek", "lastWeek", "nextMonth", "thisMonth",
    "lastMonth", "nextQuarter", "thisQuarter", "lastQuarter", "nextYear", "thisYear", "lastYear",
    "yearToDate", "Q1", "Q2", "Q3", "Q4", *(f"M{k}" for k in range(1, 13)),
})  # fmt: skip
_WHOLE_DAY = (
    '<extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}" '
    'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
    '<x15:pivotFilter useWholeDay="1"/></ext></extLst>'
)


def _esc(value: object) -> str:
    return str(value).replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;")


def serial(day: str) -> int:
    """A day's serial number (1900 date system)."""
    return (dt.date.fromisoformat(day) - dt.date(1899, 12, 30)).days


def _cf(op: str, val: object) -> str:
    operator = "" if op == "equal" else f' operator="{op}"'
    return f'<customFilter{operator} val="{_esc(val)}"/>'


def _inner(kind: str, v1: Any, v2: Any, top: bool) -> str:
    """The ``autoFilter``'s ``filterColumn`` content of a filter."""
    if kind in ("count", "percent", "sum"):
        bottom = "" if top else ' top="0"'
        percent = ' percent="1"' if kind == "percent" else ""
        return f'<top10{bottom}{percent} val="{v1}" filterVal="{v1}"/>'
    if kind in DYNAMIC:
        return f'<dynamicFilter type="{kind}"/>'
    group = re.match(r"caption|value|date", kind)
    assert group is not None, kind
    rest = kind[len(group[0]) :]
    if group[0] == "date":
        a, b = serial(v1), (serial(v2) if v2 else 0)
        pairs = {
            "Equal": (True, _cf("greaterThanOrEqual", a) + _cf("lessThan", a + 1)),
            "NotEqual": (False, _cf("lessThan", a) + _cf("greaterThanOrEqual", a + 1)),
            "Between": (True, _cf("greaterThanOrEqual", a) + _cf("lessThanOrEqual", b)),
            "NotBetween": (False, _cf("lessThan", a) + _cf("greaterThan", b)),
        }
        both, conditions = pairs.get(rest, (False, _cf(_DATE_OPS.get(kind, ""), a)))
        return _custom(conditions, both)
    if rest == "Between":
        return _custom(_cf("greaterThanOrEqual", v1) + _cf("lessThanOrEqual", v2), True)
    if rest == "NotBetween":
        return _custom(_cf("lessThan", v1) + _cf("greaterThan", v2), False)
    patterns = {
        "BeginsWith": ("equal", f"{v1}*"), "NotBeginsWith": ("notEqual", f"{v1}*"),
        "EndsWith": ("equal", f"*{v1}"), "NotEndsWith": ("notEqual", f"*{v1}"),
        "Contains": ("equal", f"*{v1}*"), "NotContains": ("notEqual", f"*{v1}*"),
    }  # fmt: skip
    op, val = patterns[rest] if rest in patterns else (_OPS[rest], v1)
    return _custom(_cf(op, val), False)


def _custom(conditions: str, both: bool) -> str:
    joined = ' and="1"' if both else ""
    return f"<customFilters{joined}>{conditions}</customFilters>"


def filter_xml(base: str, spec: Spec, fid: int) -> str:
    """One ``filter`` element, ECMA-376's form (``stringValue1`` and ``2`` on label and value
    filters, the whole-day extension on the date filters that compare with given days)."""
    field, kind, v1, v2, options = spec
    eval_order = options.get("eval", -1)
    out = (
        f'<filter fld="{fields_of(base).index(field)}" type="{kind}" evalOrder="{eval_order}" '
        f'id="{fid}"'
    )
    if "measure" in options:
        out += f' iMeasureFld="{options["measure"]}"'
    if kind.startswith(("caption", "value")) and v1 is not None:
        out += f' stringValue1="{_esc(v1)}"'
        if v2 is not None:
            out += f' stringValue2="{_esc(v2)}"'
    inner = _inner(kind, v1, v2, options.get("top", True))
    body = f'<autoFilter ref="A1"><filterColumn colId="0">{inner}</filterColumn></autoFilter>'
    ext = _WHOLE_DAY if kind.startswith("date") else ""
    return f"{out}>{body}{ext}</filter>"


def _add_filters(book: _Book, part: str, xml: Sequence[str], multiple: str | None) -> None:
    text = book.get(part)
    assert "<filters" not in text
    block = f'<filters count="{len(xml)}">{"".join(xml)}</filters>'
    tail = text[text.index("pivotTableStyleInfo") :]
    if "<extLst>" in tail:
        assert text.count("<extLst>") == 1
        text = text.replace("<extLst>", block + "<extLst>", 1)
    else:
        text = text.replace("</pivotTableDefinition>", block + "</pivotTableDefinition>", 1)
    if multiple is not None:
        text = re.sub(r'\s+multipleFieldFilters="[01]"', "", text)
        text = text.replace(
            "<pivotTableDefinition ", f'<pivotTableDefinition multipleFieldFilters="{multiple}" ', 1
        )
    book.put(part, text)


def _hide(book: _Book, base: str, field: str, values: Sequence[object]) -> None:
    """``h="1"`` on the field's items of those values (its shared items' indexes)."""
    from capture.pivot_slicer_probe import shared_values

    shared = shared_values(book.get("xl/pivotCache/pivotCacheDefinition1.xml"), field)
    hidden = {shared.index(v) for v in values}
    text = book.get(_TABLE)
    fields = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S))
    m = fields[fields_of(base).index(field)]

    def item(k: re.Match[str]) -> str:
        return f'<item x="{k[1]}"' + (' h="1"' if int(k[1]) in hidden else "")

    element = re.sub(r'<item x="(\d+)"', item, m[0])
    book.put(_TABLE, text[: m.start()] + element + text[m.end() :])


def _records(book: _Book, cells: dict[str, object]) -> None:
    """Data's cells rewritten: text as inline strings, numbers as numbers, keeping each style."""
    for ref, value in cells.items():

        def cell(m: re.Match[str], ref: str = ref, value: object = value) -> str:
            attrs = re.sub(r'\s+t="[^"]*"', "", m[1])
            if isinstance(value, str):
                return f'<c r="{ref}"{attrs} t="inlineStr"><is><t>{value}</t></is></c>'
            return f'<c r="{ref}"{attrs}><v>{value!r}</v></c>'

        book.sub("xl/worksheets/sheet1.xml", rf'<c r="{ref}"([^>]*?)(?:/>|>.*?</c>)', cell)


def case_file(case: str, path: Path) -> None:
    """The template of ``case``'s base with its filters and changes."""
    base, filters, multiple, changes = CASES[case]
    book = _Book(TEMPLATES / f"{base}.xlsx")
    if filters:
        xml = [filter_xml(base, spec, k) for k, spec in enumerate(filters, 1)]
        _add_filters(book, _TABLE, xml, multiple)
    for change in changes:
        if change[0] == "hide":
            _hide(book, base, change[1], change[2])
        elif change[0] == "records":
            _records(book, change[1])
        elif change[0] == "sub":
            book.sub(_TABLE, change[1], change[2])
        else:
            raise ValueError(change[0])
    book.save(path)


def records(case: str) -> list[tuple[object, ...]]:
    """The records a case's refresh reads."""
    base = CASES[case][0]
    out = [list(r) for r in records_of(base)]
    for change in CASES[case][3]:
        if change[0] == "records":
            for ref, value in change[1].items():
                out[int(ref[1:]) - 2]["ABCDEF".index(ref[0])] = value
    return [tuple(r) for r in out]


def rows(case: str, copy: Path, groups_first: bool = False) -> list[str]:
    """``pivot_options``' rows of a copy, and its ``filters`` part as Excel rewrote it."""
    from capture.pivot_options_probe import rows as option_rows

    out = option_rows(case, copy, groups_first)
    with zipfile.ZipFile(copy) as z:
        table = z.read(_TABLE).decode("utf-8")
    m = re.search(r"<filters\b.*?</filters>", table, re.S)
    out.append(f"{case}\tfilters\t\t\t{(m[0] if m else '')!r}")
    return out


# Excel for Windows --------------------------------------------------------------------------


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
    """``tests/captures/windows/pivot_filter.tsv`` and its manifest; a case Excel does not open
    is a row of kind ``error``."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    refused = {
        w["file"].removesuffix(".xlsx"): w["steps"][0].get("error", {}).get("description", "")
        for w in outcome["workbooks"]
        if w["status"] != "ok"
    }
    body = []
    for case in CASES:  # a case Excel does not open is a row of kind error
        if case in refused:
            body.append(f"{case}\terror\t\t\t{refused[case]!r}")
        else:
            body += rows(case, result / "artifacts" / f"{case}.saved.xlsx")
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_filter_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy",
        f"# refreshed on: {refresh_day(body)} (the day the relative date filters count from)",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def refresh_day(body: Sequence[str]) -> str:
    """The day of the refresh, as Excel wrote it in ``today``'s filter (``val``, a serial)."""
    for row in body:
        m = re.search(r'type=\\?"today\\?" val=\\?"(\d+)', row)
        if m and row.startswith("d_today\tfilters"):
            return (dt.date(1899, 12, 30) + dt.timedelta(days=int(m[1]))).isoformat()
    raise SystemExit("no refresh day: d_today's filter has no val")


# Excel for Mac ------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's refresh of each case: ``pivot_filter_mac.tsv``; a case Excel does not open
    is a row of kind ``error``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src = CONTAINER / f"xlrecalc_pf_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_pf_{case}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        case_file(case, src)
        got = osascript(str(script), str(src), str(copy))
        if got.startswith("ok"):
            body += rows(case, copy)
        elif got.startswith("error at open"):
            body.append(f"{case}\terror\t\t\t{got!r}")
        else:
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        f"# refreshed on: {refresh_day(body)} (the day the relative date filters count from)",
        "# generator: capture/pivot_filter_probe.py (mac), capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_filter_probe", __doc__)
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
