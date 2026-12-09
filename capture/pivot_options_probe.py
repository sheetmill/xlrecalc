"""Values shown as, subtotals by function and sorts by value: pivot tables refreshed under each.

    uv run python -m capture.pivot_options_probe bases JOB_ID OUT_DIR [BASE...]  # Windows: bases
    uv run python -m capture.pivot_options_probe templates RESULT_DIR       # its copies, stripped
    uv run python -m capture.pivot_options_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_options_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_options_probe mac                        # drives Excel for Mac

The source (``Data!A1:D16``, ``RECORDS``) holds Region, Product, Year and Amount: three regions,
four products, two years; a combination no record has (North and D), rows whose amounts add to 0
(East and D; North and C), equal amounts (20 three times), a negative and two amounts with a
fraction; ``TIES`` holds records whose sums tie, ``MIXED`` text, logicals and blanks among the
amounts, ``ERRORS`` two errors, ``TEXTS`` text beside blanks and numbers. Excel for Windows builds
nine pivot tables, each the only one of its workbook (``PT`` at ``Pivot!A3``), through the job
format's ``pivot_table`` operation (the ``bases`` job, optionally of some bases only): ``rc``,
rows Region and Product, columns Year, values Sum and Count of Amount; ``cc``, rows Product,
columns Region and Year, values Count and Sum of Amount; ``r1`` and ``c1``, the same axes with
Sum of Amount alone; ``tie``, as ``rc`` over ``TIES``; ``fx``, ``fe`` and ``ct``, as ``rc`` with
six data fields (``SIX``) over ``MIXED``, ``ERRORS`` and ``TEXTS``; ``ctc``, as ``rc`` with Count
of Amount alone over ``TEXTS``. Its copies, stripped (``capture/strip.py``), are the templates in
``tests/captures/pivot_option_templates/``.

Each case of ``CASES`` is a template with its pivot table's definition changed in file form
(``patch``): a data field shown as another value (``showDataAs``, ``baseField``, ``baseItem``;
the forms Excel 2010 added as an ``x14:dataField`` extension's ``pivotShowAs``), a field's
subtotals by one function or several (``defaultSubtotal="0"``, ``sumSubtotal="1"`` and the like,
one ``<item t="sum"/>`` each), a field's subtotals below its groups (``subtotalTop="0"``), a
data field's function (``subtotal``), the values field moved among the row or column fields
(``dataOnRows``, ``dataPosition``, the row and column items one line each until the refresh), or
a field sorted by a data field's values (``sortType`` and ``autoSortScope``, optionally at one
item of a column field). Excel opens each case, refreshes its pivot table (Windows: the job format's
``refresh_pivot``, a field of its version after the one ``capture/job.py`` cites; Mac:
``capture/pivot_refresh_only.applescript``) and saves a copy, from which ``rows`` reads every
cell of ``Pivot``, each pivot field's items and changed attributes, the data fields, and the row
and column items (the lines) as Excel wrote them.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import io
import json
import re
import shutil
import sys
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Callable, Sequence
from pathlib import Path
from typing import Any

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_probe import _sheet_part, _strings, _value

NAME = "pivot_options"
TEMPLATES = CAPTURES / "pivot_option_templates"
HEADER = "# columns: case, kind, where, attributes or type, value (Python repr)"
FIELDS = ("Region", "Product", "Year", "Amount")
RECORDS = [
    ("East", "A", 2023, 10.1),
    ("East", "A", 2024, 30.0),
    ("East", "B", 2023, 20.0),
    ("East", "C", 2024, -5.0),
    ("East", "D", 2023, 7.0),
    ("East", "D", 2024, -7.0),
    ("West", "A", 2023, 40.0),
    ("West", "B", 2023, 20.0),
    ("West", "B", 2024, 60.0),
    ("West", "C", 2023, 15.0),
    ("West", "D", 2024, 5.0),
    ("North", "A", 2024, 25.2),
    ("North", "B", 2023, 20.0),
    ("North", "C", 2023, 0.0),
    ("North", "C", 2024, 0.0),
]
"""Region, Product, Year, Amount: ``Data!A2:D16``."""
SOURCE = f"Data!A1:D{len(RECORDS) + 1}"
FIELDS4 = ("Region", "Product", "Year", "Channel", "Amount")
"""The fields of a base with two column fields (``BASE_FIELDS``): ``Channel`` added."""
TIES = [
    *(("East", p, 2023, 1.0) for p in "ABCDEF"),
    *(("West", p, 2023, a) for p, a in zip("ABCDEF", (2.0, 1.0, 2.0, 1.0, 2.0, 1.0), strict=True)),
    *(("North", p, 2023, a) for p, a in zip("ABC", (1.0, 2.0, 3.0), strict=True)),
]
"""Records whose sums tie: six products of East alike, West's in two groups of three, and
East's total equal to North's."""
SUM, COUNT = {"field": "Amount", "function": "sum"}, {"field": "Amount", "function": "count"}
SIX = [{"field": "Amount", "function": f} for f in ("sum", "count", "average", "max", "min", "sum")]
"""Six data fields of Amount, the job format's functions; a case may change one's function."""
MIXED: list[tuple[str, str, int, object]] = [
    ("East", "A", 2023, 3.0),
    ("East", "A", 2024, "x"),
    ("East", "B", 2023, None),
    ("East", "B", 2024, 2.0),
    ("East", "C", 2023, True),
    ("East", "C", 2024, -4.0),
    ("North", "A", 2023, 5.0),
    ("North", "A", 2024, 5.0),
    ("North", "B", 2023, "t"),
    ("North", "B", 2024, None),
    ("West", "A", 2023, 2.5),
    ("West", "B", 2023, 1.5),
    ("West", "B", 2024, -1.0),
    ("West", "C", 2024, 0.0),
    ("West", "C", 2023, 7.0),
]
"""Amounts with text, blanks and a logical among the numbers: groups of one number, of none."""
ERRORS: list[tuple[str, str, int, object]] = [
    (r, p, y, {2: "=NA()", 9: "=1/0"}.get(k, a)) for k, (r, p, y, a) in enumerate(RECORDS)
]
"""``RECORDS`` with ``#N/A`` (East, B, 2023) and ``#DIV/0!`` (West, C, 2023) as amounts."""
BASES: dict[str, dict[str, object]] = {
    "rc": {"rows": ["Region", "Product"], "columns": ["Year"], "values": [SUM, COUNT]},
    "cc": {"rows": ["Product"], "columns": ["Region", "Year"], "values": [COUNT, SUM]},
    "r1": {"rows": ["Region", "Product"], "columns": ["Year"], "values": [SUM]},
    "c1": {"rows": ["Product"], "columns": ["Region", "Year"], "values": [SUM]},
    "tie": {"rows": ["Region", "Product"], "columns": ["Year"], "values": [SUM, COUNT]},
    "fx": {"rows": ["Region", "Product"], "columns": ["Year"], "values": SIX},
    "fe": {"rows": ["Region", "Product"], "columns": ["Year"], "values": SIX},
    "ct": {"rows": ["Region", "Product"], "columns": ["Year"], "values": SIX},
    "ctc": {"rows": ["Region", "Product"], "columns": ["Year"], "values": [COUNT]},
    "md": {"rows": ["Product"], "columns": ["Year"], "values": [SUM]},
    "mn": {"rows": ["Product"], "columns": ["Year"], "values": [SUM]},
    "mb": {"rows": ["Product"], "columns": ["Year"], "values": [SUM]},
    "mx": {"rows": ["Product"], "columns": ["Year"], "values": [SUM]},
    "cts": {"rows": ["Region", "Product"], "columns": ["Year"], "values": [SUM]},
    "ctcc": {"rows": ["Region", "Product"], "columns": ["Year"], "values": [COUNT, COUNT]},
    "ctcm": {
        "rows": ["Region", "Product"],
        "columns": ["Year"],
        "values": [COUNT, {"field": "Amount", "function": "max"}],
    },
    "rz": {"rows": ["Region", "Product"], "columns": ["Year"], "values": [SUM, COUNT]},
    "e4": {"rows": ["Region", "Product"], "columns": ["Year", "Channel"], "values": [SUM, COUNT]},
}
"""Each base's pivot table, over ``SOURCES[base]``, else ``RECORDS``."""
TEXTS: list[tuple[str, str, int, object]] = [
    ("East", "A", 2023, "t"),
    ("East", "A", 2024, None),
    ("East", "B", 2023, "u"),
    ("East", "B", 2024, "v"),
    ("East", "C", 2023, "w"),
    ("East", "C", 2024, 1.0),
    ("North", "A", 2023, "y"),
    ("North", "B", 2023, None),
    ("North", "B", 2024, None),
    ("North", "C", 2023, True),
    ("North", "C", 2024, None),
    ("West", "A", 2023, 2.0),
    ("West", "A", 2024, None),
    ("West", "B", 2023, "z"),
    ("West", "B", 2024, 3.0),
]
"""Amounts for counting: text beside a blank, text alone, two texts, text beside a number, a
logical beside a blank, blanks alone."""
D = dt.datetime


def _typed(kinds: dict[str, object]) -> list[tuple[str, object, int, object]]:
    """``RECORDS`` with each product replaced by ``kinds[product]``."""
    return [(r, kinds[p], y, a) for r, p, y, a in RECORDS]


DATES = {"A": D(2024, 1, 5), "B": D(2024, 2, 29), "C": D(2024, 3, 1), "D": D(2024, 12, 31)}
NUMBERS = {"A": 2.5, "B": 10.0, "C": 7.25, "D": 100.0}
LOGICALS = {"A": True, "B": False, "C": True, "D": False}
KINDS = {"A": "A", "B": 2.5, "C": D(2024, 3, 1), "D": True}
"""The product field as dates, numbers, logicals, or one item of each kind."""
ZEROS: list[tuple[str, str, int, object]] = [
    ("East", "A", 2023, 5.0),
    ("East", "B", 2023, 0.0),
    ("East", "C", 2023, -5.0),
    ("East", "D", 2024, 1.0),
    ("North", "A", 2023, 0.0),
    ("North", "B", 2023, 0.0),
    ("North", "C", 2024, 2.0),
    ("West", "A", 2023, 3.0),
    ("West", "B", 2023, -3.0),
    ("West", "C", 2023, 2.0),
    ("West", "D", 2023, -2.0),
    ("East", "A", 2024, 4.0),
    ("North", "A", 2024, -2.0),
    ("West", "A", 2024, 1.0),
    ("West", "B", 2024, 1.0),
]
"""Groups adding to 0 with values above, at and below 0 and empty ones among them."""
SOURCES = {
    "tie": TIES, "fx": MIXED, "fe": ERRORS, "ct": TEXTS, "ctc": TEXTS, "cts": TEXTS,
    "ctcc": TEXTS, "ctcm": TEXTS, "md": _typed(DATES), "mn": _typed(NUMBERS),
    "mb": _typed(LOGICALS), "mx": _typed(KINDS), "rz": ZEROS,
    "e4": [(r, p, y, "web" if k % 3 else "shop", a) for k, (r, p, y, a) in enumerate(ERRORS)],
}  # fmt: skip
BASE_FIELDS = frozenset({"e4"})
"""The bases over ``FIELDS4``: ``ERRORS`` with a channel, shop every third record, else web."""
REWRITES = {
    "text_gone": [(r, "C" if p == "D" else p, y, a) for r, p, y, a in RECORDS],
    "date_gone": _typed({**DATES, "D": DATES["C"]}),
    "date_new": _typed({**DATES, "D": D(2025, 6, 1)}),
    "number_gone": _typed({**NUMBERS, "D": NUMBERS["C"]}),
    "number_new": _typed({**NUMBERS, "D": 3.0}),
    "logical_gone": _typed({**LOGICALS, "B": True, "D": True}),
    "kinds_no_text": _typed({**KINDS, "A": 2.5}),
    "kinds_no_number": _typed({**KINDS, "B": "A"}),
    "kinds_no_date": _typed({**KINDS, "C": "A"}),
    "kinds_no_logical": _typed({**KINDS, "D": "A"}),
}
"""Source records written over ``Data`` before the refresh, each dropping one item (``_new``:
another in its place), the product in each row of the same kind as before or text."""
PREV, NEXT = 1048828, 1048829
"""``baseItem``'s previous and next item."""
X14 = frozenset(
    {
        "percentOfParentRow",
        "percentOfParentCol",
        "percentOfParent",
        "percentOfRunningTotal",
        "rankAscending",
        "rankDescending",
    }
)
"""The forms written as an ``x14:dataField`` extension's ``pivotShowAs``."""

# A case: its base and its changes. A change is one of
#   ("show", data field, form, base field or None, base item or None)
#   ("subtotals", field, functions as the items' t values, defaultSubtotal written as "0")
#   ("sum_beside_default", field): sumSubtotal="1" and its item, defaultSubtotal not written
#   ("sort", field, "ascending" or "descending", data field, (column field, item) or None)
#   ("bottom", field): subtotalTop="0", the field's subtotals below its groups
CASES: dict[str, tuple[str, list[tuple[Any, ...]]]] = {
    "of_total": ("rc", [("show", 0, "percentOfTotal", None, None)]),
    "of_row": ("rc", [("show", 0, "percentOfRow", None, None)]),
    "of_column": ("rc", [("show", 0, "percentOfCol", None, None)]),
    "of_region_1": ("rc", [("show", 0, "percent", "Region", 1)]),
    "of_product_prev": ("rc", [("show", 0, "percent", "Product", PREV)]),
    "of_product_next": ("rc", [("show", 0, "percent", "Product", NEXT)]),
    "of_year_0": ("rc", [("show", 0, "percent", "Year", 0)]),
    "diff_region_0": ("rc", [("show", 0, "difference", "Region", 0)]),
    "diff_year_prev": ("rc", [("show", 0, "difference", "Year", PREV)]),
    "pdiff_product_0": ("rc", [("show", 0, "percentDiff", "Product", 0)]),
    "pdiff_year_next": ("rc", [("show", 0, "percentDiff", "Year", NEXT)]),
    "run_product": ("rc", [("show", 0, "runTotal", "Product", None)]),
    "run_region": ("rc", [("show", 0, "runTotal", "Region", None)]),
    "run_year": ("rc", [("show", 0, "runTotal", "Year", None)]),
    "index": ("rc", [("show", 0, "index", None, None)]),
    "of_parent_row": ("rc", [("show", 0, "percentOfParentRow", None, None)]),
    "of_parent_col": ("rc", [("show", 0, "percentOfParentCol", None, None)]),
    "of_parent_region": ("rc", [("show", 0, "percentOfParent", "Region", None)]),
    "of_parent_product": ("rc", [("show", 0, "percentOfParent", "Product", None)]),
    "run_pct_product": ("rc", [("show", 0, "percentOfRunningTotal", "Product", None)]),
    "rank_up_product": ("rc", [("show", 0, "rankAscending", "Product", None)]),
    "rank_down_region": ("rc", [("show", 0, "rankDescending", "Region", None)]),
    "count_of_total": ("rc", [("show", 1, "percentOfTotal", None, None)]),
    "count_rank_product": ("rc", [("show", 1, "rankDescending", "Product", None)]),
    "cc_of_column": ("cc", [("show", 1, "percentOfCol", None, None)]),
    "cc_of_row": ("cc", [("show", 1, "percentOfRow", None, None)]),
    "cc_of_parent_col": ("cc", [("show", 1, "percentOfParentCol", None, None)]),
    "cc_of_year_0": ("cc", [("show", 1, "percent", "Year", 0)]),
    "cc_diff_region_prev": ("cc", [("show", 1, "difference", "Region", PREV)]),
    "cc_run_year": ("cc", [("show", 1, "runTotal", "Year", None)]),
    "cc_run_region": ("cc", [("show", 1, "runTotal", "Region", None)]),
    "cc_rank_year": ("cc", [("show", 1, "rankDescending", "Year", None)]),
    "sub_sum": ("rc", [("subtotals", "Region", ["sum"])]),
    "sub_three": ("rc", [("subtotals", "Region", ["countA", "avg", "max"])]),
    "sub_all": (
        "rc",
        [
            (
                "subtotals",
                "Region",
                [
                    "sum",
                    "countA",
                    "avg",
                    "max",
                    "min",
                    "product",
                    "count",
                    "stdDev",
                    "stdDevP",
                    "var",
                    "varP",
                ],
            )
        ],
    ),
    "sub_inner": ("rc", [("subtotals", "Product", ["sum"])]),
    "sub_inner_two": ("rc", [("subtotals", "Product", ["min", "max"])]),
    "sub_beside_default": ("rc", [("sum_beside_default", "Region")]),
    "cc_sub_sum": ("cc", [("subtotals", "Region", ["sum"])]),
    "cc_sub_two": ("cc", [("subtotals", "Region", ["sum", "avg"])]),
    "cc_sub_inner": ("cc", [("subtotals", "Year", ["sum"])]),
    "cc_sub_beside_default": ("cc", [("sum_beside_default", "Region")]),
    "sort_region_down": ("rc", [("sort", "Region", "descending", 0, None)]),
    "sort_region_up": ("rc", [("sort", "Region", "ascending", 0, None)]),
    "sort_product_down": ("rc", [("sort", "Product", "descending", 0, None)]),
    "sort_product_count": ("rc", [("sort", "Product", "ascending", 1, None)]),
    "sort_region_at_year": ("rc", [("sort", "Region", "descending", 0, ("Year", 1))]),
    "sort_both": (
        "rc",
        [("sort", "Region", "ascending", 0, None), ("sort", "Product", "descending", 0, None)],
    ),
    "cc_sort_region": ("cc", [("sort", "Region", "descending", 1, None)]),
    "cc_sort_product": ("cc", [("sort", "Product", "descending", 1, None)]),
    "sort_shown_as": (
        "rc",
        [("show", 0, "percentOfTotal", None, None), ("sort", "Product", "descending", 0, None)],
    ),
    "sub_and_show": (
        "rc",
        [("subtotals", "Region", ["sum", "max"]), ("show", 0, "percentOfTotal", None, None)],
    ),
    "b_run_region": ("r1", [("bottom", "Region"), ("show", 0, "runTotal", "Region", None)]),
    "b_diff_region_prev": (
        "r1",
        [("bottom", "Region"), ("show", 0, "difference", "Region", PREV)],
    ),
    "b_diff_region_0": ("r1", [("bottom", "Region"), ("show", 0, "difference", "Region", 0)]),
    "b_of_region_2": ("r1", [("bottom", "Region"), ("show", 0, "percent", "Region", 2)]),
    "b_pdiff_region_next": (
        "r1",
        [("bottom", "Region"), ("show", 0, "percentDiff", "Region", NEXT)],
    ),
    "b_parent_region": (
        "r1",
        [("bottom", "Region"), ("show", 0, "percentOfParent", "Region", None)],
    ),
    "b_parent_row": ("r1", [("bottom", "Region"), ("show", 0, "percentOfParentRow", None, None)]),
    "b_rank_region": ("r1", [("bottom", "Region"), ("show", 0, "rankAscending", "Region", None)]),
    "b_run_pct_region": (
        "r1",
        [("bottom", "Region"), ("show", 0, "percentOfRunningTotal", "Region", None)],
    ),
    "b_run_product": ("r1", [("bottom", "Region"), ("show", 0, "runTotal", "Product", None)]),
    "b_sub_sum": ("r1", [("bottom", "Region"), ("subtotals", "Region", ["sum"])]),
    "b_sub_run_region": (
        "r1",
        [("subtotals", "Region", ["sum", "max"]), ("show", 0, "runTotal", "Region", None)],
    ),
    "b_sub_of_region_0": (
        "r1",
        [("subtotals", "Region", ["sum", "max"]), ("show", 0, "percent", "Region", 0)],
    ),
    "b_sub_parent_row": (
        "r1",
        [("subtotals", "Region", ["sum", "min"]), ("show", 0, "percentOfParentRow", None, None)],
    ),
    "c1_run_region": ("c1", [("show", 0, "runTotal", "Region", None)]),
    "c1_of_region_0": ("c1", [("show", 0, "percent", "Region", 0)]),
    "c1_pdiff_region_prev": ("c1", [("show", 0, "percentDiff", "Region", PREV)]),
    "c1_rank_region": ("c1", [("show", 0, "rankDescending", "Region", None)]),
    "c1_parent_region": ("c1", [("show", 0, "percentOfParent", "Region", None)]),
    "c1_run_pct_region": ("c1", [("show", 0, "percentOfRunningTotal", "Region", None)]),
    "c1_parent_col": ("c1", [("show", 0, "percentOfParentCol", None, None)]),
    "c1_sub_inner": ("c1", [("subtotals", "Year", ["sum"])]),
    "c1_sub_inner_two": ("c1", [("subtotals", "Year", ["min", "max"])]),
    "c1_sort_region": ("c1", [("sort", "Region", "ascending", 0, None)]),
    "tie_up": ("tie", [("sort", "Product", "ascending", 0, None)]),
    "tie_down": ("tie", [("sort", "Product", "descending", 0, None)]),
    "tie_count_up": ("tie", [("sort", "Product", "ascending", 1, None)]),
    "tie_count_down": ("tie", [("sort", "Product", "descending", 1, None)]),
    "tie_region_up": ("tie", [("sort", "Region", "ascending", 0, None)]),
    "tie_region_down": ("tie", [("sort", "Region", "descending", 0, None)]),
    "tie_rank": ("tie", [("show", 0, "rankDescending", "Product", None)]),
    "sort_at_empty_down": ("rc", [("sort", "Product", "descending", 0, ("Year", 0))]),
    "sort_at_empty_up": ("rc", [("sort", "Product", "ascending", 0, ("Year", 0))]),
    "sort_by_rank": (
        "rc",
        [("show", 0, "rankAscending", "Product", None), ("sort", "Product", "descending", 0, None)],
    ),
    "sort_by_difference": (
        "rc",
        [("show", 0, "difference", "Region", 0), ("sort", "Region", "ascending", 0, None)],
    ),
    "cc_of_region_0": ("cc", [("show", 1, "percent", "Region", 0)]),
    "cc_diff_region_0": ("cc", [("show", 1, "difference", "Region", 0)]),
    "cc_pdiff_region_next": ("cc", [("show", 1, "percentDiff", "Region", NEXT)]),
    "cc_rank_region": ("cc", [("show", 1, "rankAscending", "Region", None)]),
    "cc_parent_region": ("cc", [("show", 1, "percentOfParent", "Region", None)]),
    "cc_run_pct_region": ("cc", [("show", 1, "percentOfRunningTotal", "Region", None)]),
    "cc_count_run_region": ("cc", [("show", 0, "runTotal", "Region", None)]),
    "v_rows_last": ("rc", [("values_at", "rows", 2)]),
    "v_rows_mid": ("rc", [("values_at", "rows", 1)]),
    "v_rows_last_inner": ("rc", [("values_at", "rows", 2), ("subtotals", "Product", ["sum"])]),
    "v_rows_mid_inner": ("rc", [("values_at", "rows", 1), ("subtotals", "Product", ["sum"])]),
    "v_rows_first_inner": ("rc", [("values_at", "rows", 0), ("subtotals", "Product", ["sum"])]),
    "v_rows_last_inner_two": (
        "rc",
        [("values_at", "rows", 2), ("subtotals", "Product", ["min", "max"])],
    ),
    "v_cols_first_inner": ("rc", [("values_at", "columns", 0), ("subtotals", "Product", ["sum"])]),
    "v_rows_last_outer": (
        "rc",
        [("values_at", "rows", 2), ("subtotals", "Region", ["sum", "max"])],
    ),
    "v_rows_mid_outer": ("rc", [("values_at", "rows", 1), ("subtotals", "Region", ["sum", "max"])]),
    "cv_cols_first_inner": ("cc", [("values_at", "columns", 0), ("subtotals", "Year", ["sum"])]),
    "cv_cols_mid_inner": ("cc", [("values_at", "columns", 1), ("subtotals", "Year", ["sum"])]),
    "cv_rows_inner": ("cc", [("values_at", "rows", 1), ("subtotals", "Year", ["sum"])]),
    "cv_rows_first_inner": ("cc", [("values_at", "rows", 0), ("subtotals", "Year", ["sum"])]),
    "cc_single_row_sub": ("cc", [("subtotals", "Product", ["sum"])]),
    "c1_single_row_sub": ("c1", [("subtotals", "Product", ["sum", "max"])]),
    "fx_plain": ("fx", []),
    "fx_functions": (
        "fx",
        [
            ("data_function", d, f)
            for d, f in enumerate(["product", "countNums", "stdDev", "stdDevp", "var", "varp"])
        ],
    ),
    "fe_plain": ("fe", []),
    "fe_functions": (
        "fe",
        [
            ("data_function", d, f)
            for d, f in enumerate(["product", "countNums", "stdDev", "stdDevp", "var", "varp"])
        ],
    ),
    "fe_sort_down": ("fe", [("sort", "Product", "descending", 0, None)]),
    "fe_sort_up": ("fe", [("sort", "Product", "ascending", 0, None)]),
    "fe_sort_region": ("fe", [("sort", "Region", "descending", 0, None)]),
    "fe_sort_at_year": ("fe", [("sort", "Region", "ascending", 0, ("Year", 0))]),
    "fe_of_total": ("fe", [("show", 0, "percentOfTotal", None, None)]),
    "fe_of_row": ("fe", [("show", 0, "percentOfRow", None, None)]),
    "fe_index": ("fe", [("show", 0, "index", None, None)]),
    "fe_of_parent_row": ("fe", [("show", 0, "percentOfParentRow", None, None)]),
    "fe_of_region_1": ("fe", [("show", 0, "percent", "Region", 1)]),
    "fe_diff_region_0": ("fe", [("show", 0, "difference", "Region", 0)]),
    "fe_pdiff_product_prev": ("fe", [("show", 0, "percentDiff", "Product", PREV)]),
    "fe_run_product": ("fe", [("show", 0, "runTotal", "Product", None)]),
    "fe_run_pct_region": ("fe", [("show", 0, "percentOfRunningTotal", "Region", None)]),
    "fe_rank_product": ("fe", [("show", 0, "rankDescending", "Product", None)]),
    "fe_parent_region": ("fe", [("show", 0, "percentOfParent", "Region", None)]),
    "run_pct_year": ("rc", [("show", 0, "percentOfRunningTotal", "Year", None)]),
    "sort_by_row_pct": (
        "rc",
        [("show", 0, "percentOfRow", None, None), ("sort", "Product", "descending", 0, None)],
    ),
    "sort_by_rank_region": (
        "rc",
        [("show", 0, "rankDescending", "Region", None), ("sort", "Region", "ascending", 0, None)],
    ),
    "sort_by_diff_prev": (
        "rc",
        [("show", 0, "difference", "Product", PREV), ("sort", "Product", "ascending", 0, None)],
    ),
    "ct_plain": ("ct", []),
    "ct_functions": (
        "ct",
        [
            ("data_function", d, f)
            for d, f in enumerate(["product", "countNums", "stdDev", "stdDevp", "var", "varp"])
        ],
    ),
    "ctc_plain": ("ctc", []),
    "sort_by_pct_prev": (
        "rc",
        [("show", 0, "percent", "Product", PREV), ("sort", "Product", "ascending", 0, None)],
    ),
    "sort_by_pdiff_next": (
        "rc",
        [("show", 0, "percentDiff", "Product", NEXT), ("sort", "Product", "descending", 0, None)],
    ),
    "sort_by_diff_fixed": (
        "rc",
        [("show", 0, "difference", "Product", 1), ("sort", "Product", "ascending", 0, None)],
    ),
    "sort_by_diff_other_prev": (
        "rc",
        [("show", 0, "difference", "Region", PREV), ("sort", "Product", "ascending", 0, None)],
    ),
    "text_gone": ("rc", [("records", "text_gone")]),
    "date_gone": ("md", [("records", "date_gone")]),
    "date_new": ("md", [("records", "date_new")]),
    "number_gone": ("mn", [("records", "number_gone")]),
    "number_new": ("mn", [("records", "number_new")]),
    "logical_gone": ("mb", [("records", "logical_gone")]),
    "kinds_no_text": ("mx", [("records", "kinds_no_text")]),
    "kinds_no_number": ("mx", [("records", "kinds_no_number")]),
    "kinds_no_date": ("mx", [("records", "kinds_no_date")]),
    "kinds_no_logical": ("mx", [("records", "kinds_no_logical")]),
    "cts_plain": ("cts", []),
    "ctcc_plain": ("ctcc", []),
    "ctcm_plain": ("ctcm", []),
    "rz_run_pct_product": ("rz", [("show", 0, "percentOfRunningTotal", "Product", None)]),
    "rz_run_pct_region": ("rz", [("show", 0, "percentOfRunningTotal", "Region", None)]),
    "rz_run_pct_year": ("rz", [("show", 0, "percentOfRunningTotal", "Year", None)]),
    "rz_count_run_pct": ("rz", [("show", 1, "percentOfRunningTotal", "Product", None)]),
    "e4_plain": ("e4", []),
    "e4_both_functions": (
        "e4",
        [("subtotals", "Region", ["sum", "max"]), ("subtotals", "Year", ["sum", "min"])],
    ),
    "e4_both_counts": (
        "e4",
        [("subtotals", "Region", ["countA", "avg"]), ("subtotals", "Year", ["max", "count"])],
    ),
    "e4_inner_parent_row": (
        "e4",
        [("subtotals", "Product", ["sum", "max"]), ("show", 0, "percentOfParentRow", None, None)],
    ),
    "e4_inner_parent_col": (
        "e4",
        [
            ("values_at", "columns", 0),
            ("subtotals", "Channel", ["sum", "max"]),
            ("show", 0, "percentOfParentCol", None, None),
        ],
    ),
    "e4_fn_parent_region": (
        "e4",
        [("subtotals", "Region", ["sum", "max"]), ("show", 0, "percentOfParent", "Region", None)],
    ),
    "e4_fn_parent_year": (
        "e4",
        [("subtotals", "Year", ["sum", "min"]), ("show", 0, "percentOfParent", "Year", None)],
    ),
    "e4_fn_parent_product": (
        "e4",
        [("subtotals", "Product", ["sum", "max"]), ("show", 0, "percentOfParent", "Region", None)],
    ),
    "e4_fn_parent_rows_cols": (
        "e4",
        [
            ("subtotals", "Region", ["sum", "max"]),
            ("subtotals", "Year", ["sum", "min"]),
            ("show", 0, "percentOfParentRow", None, None),
        ],
    ),
}

_ATTRIBUTE = {
    "sum": "sumSubtotal",
    "countA": "countASubtotal",
    "avg": "avgSubtotal",
    "max": "maxSubtotal",
    "min": "minSubtotal",
    "product": "productSubtotal",
    "count": "countSubtotal",
    "stdDev": "stdDevSubtotal",
    "stdDevP": "stdDevPSubtotal",
    "var": "varSubtotal",
    "varP": "varPSubtotal",
}
"""An item's ``t`` and the pivot field's attribute that turns its subtotal on."""


# The workbook and the bases -----------------------------------------------------------------


def build(
    path: Path, records: Sequence[tuple[object, ...]] = RECORDS, fields: tuple[str, ...] = FIELDS
) -> None:
    """The source workbook: ``records`` on ``Data`` and an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(fields))
    for record in records:
        data.append(list(record))
    wb.create_sheet("Pivot")
    buffer = io.BytesIO()
    wb.save(buffer)
    path.write_bytes(buffer.getvalue())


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
            records = SOURCES.get(base, RECORDS)
            build(files[name], records, fields_of(base))
            last = "ABCDEFGH"[len(fields_of(base)) - 1]
            source = f"Data!A1:{last}{len(records) + 1}"
            pivot = {"source": source, "destination": "Pivot!A3", "name": "PT", **spec}
            steps = [
                {"op": "open"},
                {"op": "pivot_table", **pivot},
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


# The cases ----------------------------------------------------------------------------------


def case_file(case: str, path: Path) -> None:
    """The template of ``case``'s base with its changes made in the pivot table's definition."""
    base, changes = CASES[case]
    with zipfile.ZipFile(TEMPLATES / f"{base}.xlsx") as src:
        part = next(
            n for n in src.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        )
        data = _sheet_part(src, "Data")
        rewrite = [REWRITES[c[1]] for c in changes if c[0] == "records"]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
            for info in src.infolist():
                body = src.read(info)
                if info.filename == part:
                    body = patch(body.decode("utf-8"), changes, fields_of(base)).encode("utf-8")
                elif info.filename == data and rewrite:
                    body = _records(body.decode("utf-8"), rewrite[0]).encode("utf-8")
                out.writestr(info, body)


def _records(xml: str, records: Sequence[tuple[str, object, int, object]]) -> str:
    """The sheet with rows 2 on rewritten as ``records``, each cell keeping its own style."""
    rows = []
    for r, record in enumerate(records, 2):
        cells = []
        for col, value in zip("ABCD", record, strict=True):
            m = re.search(rf'<c r="{col}{r}"([^>]*?)/?>', xml)
            style = re.search(r'\bs="\d+"', m.group(1)) if m else None
            s = f" {style[0]}" if style else ""
            if value is None:
                continue
            if isinstance(value, bool):
                cells.append(f'<c r="{col}{r}"{s} t="b"><v>{int(value)}</v></c>')
            elif isinstance(value, dt.datetime):
                serial = (value - dt.datetime(1899, 12, 30)) / dt.timedelta(days=1)
                cells.append(f'<c r="{col}{r}"{s}><v>{serial!r}</v></c>')
            elif isinstance(value, str):
                cells.append(f'<c r="{col}{r}"{s} t="inlineStr"><is><t>{value}</t></is></c>')
            else:
                cells.append(f'<c r="{col}{r}"{s}><v>{float(value)!r}</v></c>')  # type: ignore[arg-type]
        rows.append(f'<row r="{r}">{"".join(cells)}</row>')
    head = re.search(r'<row r="1"[^>]*>.*?</row>', xml, re.S)
    assert head is not None
    body = f"<sheetData>{head[0]}{''.join(rows)}</sheetData>"
    return re.sub(r"<sheetData>.*?</sheetData>", lambda _: body, xml, count=1, flags=re.S)


def fields_of(base: str) -> tuple[str, ...]:
    """A base's source fields: ``FIELDS``, or ``FIELDS4`` for the bases that hold a channel."""
    return FIELDS4 if base in BASE_FIELDS else FIELDS


def patch(xml: str, changes: list[tuple[Any, ...]], fields: tuple[str, ...] = FIELDS) -> str:
    """The definition with ``changes`` made (``CASES``), its source of ``fields``."""
    global _NAMES
    _NAMES = fields
    for change in changes:
        kind, *args = change
        if kind == "show":
            xml = _data_field(xml, *args)
        elif kind == "subtotals":
            name, functions = args
            xml = _pivot_field(xml, name, lambda e, f=functions: _subtotals(e, f, False))
        elif kind == "sum_beside_default":
            xml = _pivot_field(xml, args[0], lambda e: _subtotals(e, ["sum"], True))
        elif kind == "records":
            pass  # the source's cells, not the definition (case_file)
        elif kind == "values_at":
            xml = _values_at(xml, *args)
        elif kind == "data_function":
            xml = _data_function(xml, *args)
        elif kind == "bottom":
            xml = _pivot_field(xml, args[0], _bottom)
        elif kind == "sort":
            name, direction, d, at = args
            xml = _pivot_field(xml, name, lambda e, a=(direction, d, at): _sort(e, *a))
        else:
            raise ValueError(kind)
    return xml


_NAMES: tuple[str, ...] = FIELDS
"""The source fields of the definition ``patch`` is changing."""


def _fields(xml: str) -> list[re.Match[str]]:
    block = re.search(r"<pivotFields\b.*?</pivotFields>", xml, re.S)
    assert block is not None
    found = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", block[0], re.S))
    assert len(found) == len(_NAMES), len(found)
    return found


def _pivot_field(xml: str, name: str, change: Callable[[str], str]) -> str:
    block = re.search(r"<pivotFields\b.*?</pivotFields>", xml, re.S)
    assert block is not None
    found = _fields(xml)
    m = found[_NAMES.index(name)]
    new = change(m[0])
    inner = block[0][: m.start()] + new + block[0][m.end() :]
    return xml[: block.start()] + inner + xml[block.end() :]


def _subtotals(element: str, functions: list[str], beside_default: bool) -> str:
    head = re.match(r"<pivotField\b[^>]*?(?=/?>)", element)
    assert head is not None
    attrs = re.sub(r'\s(defaultSubtotal|\w+Subtotal)="[^"]*"', "", head[0])
    added = "".join(f' {_ATTRIBUTE[f]}="1"' for f in functions)
    if not beside_default:
        added = ' defaultSubtotal="0"' + added
    element = attrs + added + element[head.end() :]
    items = "".join(f'<item t="{f}"/>' for f in functions)
    element, n = re.subn(r'<item t="default"/>', items, element)
    assert n == 1, element
    return re.sub(
        r'<items count="\d+">(.*?)</items>',
        lambda m: f'<items count="{m[1].count("<item ")}">{m[1]}</items>',
        element,
        flags=re.S,
    )


def _bottom(element: str) -> str:
    head = re.match(r"<pivotField\b[^>]*?(?=/?>)", element)
    assert head is not None
    attrs = re.sub(r'\ssubtotalTop="[^"]*"', "", head[0]) + ' subtotalTop="0"'
    return attrs + element[head.end() :]


def _sort(element: str, direction: str, d: int, at: tuple[str, int] | None) -> str:
    head = re.match(r"<pivotField\b[^>]*?(?=/?>)", element)
    assert head is not None
    attrs = re.sub(r'\ssortType="[^"]*"', "", head[0]) + f' sortType="{direction}"'
    element = attrs + element[head.end() :]
    refs = f'<reference field="4294967294" count="1" selected="0"><x v="{d}"/></reference>'
    count = 1
    if at is not None:
        field, item = at
        refs += (
            f'<reference field="{_NAMES.index(field)}" count="1" selected="0">'
            f'<x v="{item}"/></reference>'
        )
        count = 2
    scope = (
        '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0">'
        f'<references count="{count}">{refs}</references></pivotArea></autoSortScope>'
    )
    element, n = re.subn(r"</items>", "</items>" + scope, element)
    assert n == 1, element
    return element


def _values_at(xml: str, axis: str, position: int) -> str:
    """The values field moved to ``position`` among the row or column fields (``dataOnRows``,
    ``dataPosition``), the row and column items one line each until the refresh."""
    fields = {}
    for tag in ("rowFields", "colFields"):
        m = re.search(rf"<{tag} count=\"\d+\">(.*?)</{tag}>", xml, re.S)
        fields[tag] = re.findall(r'<field x="(-?\d+)"/>', m[1]) if m else []
        if m:
            xml = xml[: m.start()] + f"<{tag}/>" + xml[m.end() :]
        elif tag == "colFields":
            xml = xml.replace("</rowFields>", "</rowFields><colFields/>", 1)
        fields[tag] = [x for x in fields[tag] if x != "-2"]
    target = "rowFields" if axis == "rows" else "colFields"
    fields[target].insert(position, "-2")
    for tag, xs in fields.items():
        body = "".join(f'<field x="{x}"/>' for x in xs)
        xml = xml.replace(f"<{tag}/>", f'<{tag} count="{len(xs)}">{body}</{tag}>' if xs else "")
    for tag in ("rowItems", "colItems"):  # one line each: the refresh lays them out anew
        xml = re.sub(rf"<{tag}\b.*?</{tag}>", f'<{tag} count="1"><i/></{tag}>', xml, flags=re.S)
    head = re.search(r"<pivotTableDefinition\b[^>]*>", xml)
    assert head is not None
    attrs = re.sub(r'\s(dataOnRows|dataPosition)="[^"]*"', "", head[0][:-1])
    if axis == "rows":
        attrs += ' dataOnRows="1"'
    if position < len(fields[target]) - 1:
        attrs += f' dataPosition="{position}"'
    return xml[: head.start()] + attrs + ">" + xml[head.end() :]


def _data_function(xml: str, d: int, function: str) -> str:
    """Data field ``d`` summarized by ``function``, the file's name (``subtotal``)."""
    found = list(re.finditer(r"<dataField\b[^>]*?(?=/?>)", xml))
    m = found[d]
    attrs = re.sub(r'\ssubtotal="[^"]*"', "", m[0])
    if function != "sum":
        attrs += f' subtotal="{function}"'
    return xml[: m.start()] + attrs + xml[m.end() :]


def _data_field(xml: str, d: int, form: str, base_field: str | None, base_item: int | None) -> str:
    found = list(re.finditer(r"<dataField\b[^>]*?(?:/>|>.*?</dataField>)", xml, re.S))
    m = found[d]
    head = re.match(r"<dataField\b[^>]*?(?=/?>)", m[0])
    assert head is not None
    attrs = re.sub(r'\s(showDataAs|baseField|baseItem)="[^"]*"', "", head[0])
    if form not in X14:
        attrs += f' showDataAs="{form}"'
    attrs += f' baseField="{_NAMES.index(base_field) if base_field else 0}"'
    attrs += f' baseItem="{0 if base_item is None else base_item}"'
    if form in X14:
        new = (
            f'{attrs}><extLst><ext uri="{{E15A36E0-9728-4e99-A89B-3F7291B0FE68}}" '
            'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
            f'<x14:dataField pivotShowAs="{form}"/></ext></extLst></dataField>'
        )
    else:
        new = attrs + "/>"
    return xml[: m.start()] + new + xml[m.end() :]


# Reading a saved copy -----------------------------------------------------------------------

_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
_X14 = "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}dataField"


def rows(case: str, copy: Path, groups_first: bool = False) -> list[str]:
    """Every cell of ``Pivot``; each pivot field's items and attributes; data fields; lines.

    ``groups_first``: a field grouped in place names its items by its groups, not its values.
    """
    out: list[str] = []
    with zipfile.ZipFile(copy) as z:
        strings = _strings(z)
        root = ET.fromstring(z.read(_sheet_part(z, "Pivot")))
        for c in root.iterfind(".//m:sheetData/m:row/m:c", _NS):
            kind, value = _value(c, strings)
            if kind:
                out.append(f"{case}\tcell\t{c.get('r')}\t{kind}\t{value!r}")
        part = next(
            n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        )
        table = ET.fromstring(z.read(part))
        cache_part = next(
            n
            for n in z.namelist()
            if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)
        )
        cache = ET.fromstring(z.read(cache_part))
        shared = [  # a field grouped beside its base: its groups
            (groups_first and [x.get("v") for x in f.iterfind("m:fieldGroup/m:groupItems/*", _NS)])
            or [x.get("v") for x in f.iterfind("m:sharedItems/*", _NS)]
            or [x.get("v") for x in f.iterfind("m:fieldGroup/m:groupItems/*", _NS)]
            for f in cache.iterfind(".//m:cacheField", _NS)
        ]
        names = [f.get("name") for f in cache.iterfind(".//m:cacheField", _NS)]
        for k, field in enumerate(table.iterfind("m:pivotFields/m:pivotField", _NS)):
            attrs = {
                a: v
                for a, v in field.attrib.items()
                if a.endswith("Subtotal") or a in ("sortType", "axis", "subtotalTop")
            }
            scope = field.find("m:autoSortScope", _NS)
            if scope is not None:
                refs = [
                    (r.get("field"), [x.get("v") for x in r.iterfind("m:x", _NS)])
                    for r in scope.iterfind(".//m:reference", _NS)
                ]
                attrs["autoSortScope"] = json.dumps(refs, separators=(",", ":"))
            items = []
            for item in field.iterfind("m:items/m:item", _NS):
                x = item.get("x")
                flags = {a: v for a, v in sorted(item.attrib.items()) if a != "x"}
                items.append((shared[k][int(x)] if x is not None else None, flags))
            text = json.dumps(dict(sorted(attrs.items())), separators=(",", ":"))
            out.append(f"{case}\tfield\t{names[k]}\t{text}\t{items!r}")
        for d, data in enumerate(table.iterfind("m:dataFields/m:dataField", _NS)):
            attrs = dict(sorted(data.attrib.items()))
            x14 = data.find(f".//{_X14}")
            if x14 is not None:
                attrs["pivotShowAs"] = x14.get("pivotShowAs") or ""
            out.append(f"{case}\tdata\t{d}\t{json.dumps(attrs, separators=(',', ':'))}\t")
        for axis in ("rowItems", "colItems"):
            for k, i in enumerate(table.iterfind(f"m:{axis}/m:i", _NS)):
                attrs = dict(sorted(i.attrib.items()))
                xs = [int(x.get("v") or 0) for x in i.iterfind("m:x", _NS)]
                out.append(
                    f"{case}\t{axis}\t{k}\t{json.dumps(attrs, separators=(',', ':'))}\t{xs!r}"
                )
    return out


# Excel for Windows --------------------------------------------------------------------------


def job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Each case's workbook (``only`` those named) opened, its pivot table refreshed, a copy
    saved."""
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
    """``tests/captures/windows/pivot_options.tsv`` and its manifest."""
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
        "# generator: capture/pivot_options_probe.py",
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


# Excel for Mac ------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's refresh of each case: ``pivot_options_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src = CONTAINER / f"xlrecalc_po_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_po_{case}_saved.xlsx"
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
        "# generator: capture/pivot_options_probe.py (mac), capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_options_probe", __doc__)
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
