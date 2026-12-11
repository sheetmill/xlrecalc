"""Slicers and timelines on grouped fields: which records they keep, the fields off the table too.

    uv run python -m capture.pivot_group_slicers_probe bases JOB_ID OUT_DIR [BASE...]  # Windows
    uv run python -m capture.pivot_group_slicers_probe templates RESULT_DIR  # its copies, stripped
    uv run python -m capture.pivot_group_slicers_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_group_slicers_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_group_slicers_probe mac                    # drives Excel for Mac

The source (``Data!A1:F13``, ``RECORDS``) holds 12 records of Region, Item, Num, Date, When (dates
and blanks) and Amount, each record's a power of two, so that a sum tells which records it holds.
Excel for Windows builds each table of ``BASES`` (``PT`` at ``Pivot!A3``, Sum of Amount), groups a
field through the dialog a person uses (``press_keys``: Alt+Shift+Right; dates by months, or by
months, quarters and years, numbers by 10, items by hand), hides an item of some by its menu
(``HIDDEN``), moves the fields to the axes named or off the table (``pivot_settings``), and adds a
slicer on each field named and, where the base has one, a timeline (``slicer``, ``timeline``). The
copies, stripped, are in ``tests/captures/pivot_group_slicers_templates/``.

Each case of ``CASES`` changes a template in file form: the items a slicer chooses (its cache's
``s`` and the pivot field's hidden items, as Excel writes both; without a slicer, the items alone),
the one item a report filter shows, records of ``Data``, label and value filters, a field's "Include
new items in manual filter". Excel opens each, refreshes its pivot table twice and saves a copy
after each (``refresh_pivot``; Mac: ``capture/pivot_refresh_only.applescript`` over the file, then
over its copy). ``rows`` reads what ``pivot_filter``'s does; a row ``again`` says the second copy
gives the same, but for the id of a timeline's filter. ``pivot_settings``, ``timeline`` and
``refresh_pivot`` are steps of the job format's version after the one ``capture/job.py`` cites.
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
from capture.pivot_filter_probe import _TABLE, HEADER, F, _add_filters, _records, filter_xml
from capture.pivot_filter_probe import rows as filter_rows
from capture.pivot_slicer_probe import _CACHE, _Book, shared_values

NAME = "pivot_group_slicers"
TEMPLATES = CAPTURES / "pivot_group_slicers_templates"
FIELDS = ("Region", "Item", "Num", "Date", "When", "Amount")
D = dt.datetime
RECORDS: list[tuple[Any, ...]] = [
    ("East", "ant", 3, D(2023, 11, 20), D(2023, 11, 20), 1),
    ("West", "bee", 12, D(2024, 1, 5), None, 2),
    ("East", "cat", 25, D(2024, 3, 9), D(2024, 3, 9), 4),
    ("North", "ant", 31, D(2024, 3, 31, 18, 30), D(2024, 3, 31, 18, 30), 8),
    ("West", "dog", 7, D(2024, 8, 14), D(2024, 8, 14), 16),
    ("South", "bee", 44, D(2024, 11, 2), None, 32),
    ("East", "dog", 18, D(2025, 1, 5), D(2025, 1, 5), 64),
    ("North", "cat", 22, D(2025, 3, 17), D(2025, 3, 17), 128),
    ("West", "ant", 39, D(2025, 6, 30), D(2025, 6, 30), 256),
    ("South", "dog", 3, D(2025, 11, 2), D(2025, 11, 2), 512),
    ("East", "bee", 50, D(2024, 3, 9), D(2024, 3, 9), 1024),
    ("North", "dog", 12, D(2025, 12, 31), None, 2048),
]
SOURCE = f"Data!A1:F{len(RECORDS) + 1}"
SUM = [{"field": "Amount", "function": "sum"}]
Step = dict[str, Any]


def _keys(cell: str, *keys: object) -> Step:
    return {"op": "press_keys", "sheet": "Pivot", "select": cell, "keys": list(keys)}


_OPEN = ({"chord": ["alt", "shift", "right"]}, {"wait": 3})
_MONTHS = _keys("A4", *_OPEN, {"key": "enter"}, {"wait": 2})  # the dialog's choice: Months
_PERIODS = _keys(  # Months chosen already, then Quarters and Years
    "A4", *_OPEN, {"chord": ["alt", "b"]}, {"wait": 1}, {"key": "down"}, {"key": "space"},
    {"key": "down"}, {"key": "space"}, {"wait": 1}, {"key": "enter"}, {"wait": 2},
)  # fmt: skip
_BY_10 = _keys("A4", *_OPEN, {"chord": ["alt", "b"]}, {"wait": 1}, "10", {"key": "enter"},
               {"wait": 2})  # fmt: skip
_BY_HAND = _keys("A4:A5", {"chord": ["alt", "shift", "right"]}, {"wait": 2})  # ant and bee
PERIODS = ("Years", "Quarters", "Months")


def _hide(cell: str) -> Step:
    """The cell's item hidden by hand: its menu's Filter > Hide Selected Items."""
    return _keys(cell, {"key": "shift_f10"}, {"wait": 1}, "t", {"wait": 1}, "h", {"wait": 2})


def _moved(to: dict[str, str]) -> Step:
    """Fields put on ``rows``, ``columns``, ``filters`` or taken off the table (``hidden``)."""
    # what comes goes first: the table keeps a row field throughout
    order = sorted(to.items(), key=lambda kv: kv[1] == "hidden")
    settings = [{"field": f, "orientation": axis} for f, axis in order]
    if not settings:
        return {}
    return {"op": "pivot_settings", "pivot": "PT", "settings": settings}


def _off(field: str, **to: str) -> Step:
    """Region on the rows, the groups of ``field`` off the table but for those ``to`` places.

    The field itself leaves the table when it is grouped; Excel refuses to take it off again.
    """
    out = {"Region": to.pop("Region", "rows")}
    for period in PERIODS:
        out[f"{period} ({field})"] = to.pop(period, "hidden")
    return _moved({f: axis for f, axis in (out | to).items() if (f, axis) != ("Region", "hidden")})


TIMELINE = (D(2024, 3, 1), D(2025, 3, 31))
# base: (the field grouped, how, where the fields go, the fields with slicers, a timeline on it)
Base = tuple[str, Step, Step, list[str], bool]
BASES: dict[str, Base] = {
    "p": ("Date", _PERIODS, _off("Date"), [*PERIODS, "Date"], False),
    "pc": ("Date", _PERIODS, _off("Date", Item="columns"), ["Years", "Months"], False),
    "py": ("Date", _PERIODS, _off("Date", Region="hidden", Years="rows"),
           ["Years", "Months", "Date"], False),
    "pm": ("Date", _PERIODS, _off("Date", Region="hidden", Months="rows"), ["Years"], False),
    "pd": ("Date", _PERIODS, _off("Date", Region="hidden", Date="rows"), ["Years", "Months"],
           False),
    "pf": ("Date", _PERIODS, _off("Date", Years="filters"), ["Years", "Months", "Date"], False),
    "pt": ("Date", _PERIODS, _off("Date"), ["Years"], True),
    "pft": ("Date", _PERIODS, _off("Date", Years="filters"), [], True),
    "pyt": ("Date", _PERIODS, _off("Date", Region="hidden", Years="rows"), ["Months"], True),
    "m": ("Date", _MONTHS, _moved({"Region": "rows", "Months (Date)": "hidden"}),
          ["Months", "Date"], False),
    "mt": ("Date", _MONTHS, _moved({"Region": "rows", "Months (Date)": "hidden"}),
           ["Months"], True),
    "n": ("Num", _BY_10, _moved({"Region": "rows", "Num": "hidden"}), ["Num"], False),
    "nf": ("Num", _BY_10, _moved({"Region": "rows", "Num": "filters"}), ["Num"], False),
    "h": ("Item", _BY_HAND, _moved({"Region": "rows", "Item": "hidden", "Item2": "hidden"}),
          ["Item", "Item2"], False),
    "hf": ("Item", _BY_HAND, _moved({"Region": "rows", "Item2": "filters", "Item": "hidden"}),
           ["Item", "Item2"], False),
    "hg": ("Item", _BY_HAND, _moved({"Item": "hidden"}), ["Item"], False),
    "hi": ("Item", _BY_HAND, _moved({"Item2": "hidden"}), ["Item2"], False),
    "w": ("When", _PERIODS, _off("When"), ["Years", "Months", "When"], False),
    "nr": ("Num", _BY_10, _moved({}), ["Num"], False),
    "d": ("Date", {}, _moved({"Region": "rows", "Date": "hidden"}), ["Date"], False),
    "dr": ("Date", {}, _moved({}), ["Date"], False),
    "x": ("Num", {}, _moved({"Region": "rows", "Num": "hidden"}), ["Num"], False),
    # the fields by themselves: with a slicer, and (``m``) with items hidden by hand alone
    "i": ("Item", {}, _moved({}), ["Item"], False),
    "im": ("Item", {}, _moved({}), [], False),
    "if": ("Item", {}, _moved({"Region": "rows", "Item": "filters"}), ["Item"], False),
    "ifm": ("Item", {}, _moved({"Region": "rows", "Item": "filters"}), [], False),
    "io": ("Item", {}, _moved({"Region": "rows", "Item": "hidden"}), ["Item"], False),
    "df": ("Date", {}, _moved({"Region": "rows", "Date": "filters"}), ["Date"], False),
    "dfm": ("Date", {}, _moved({"Region": "rows", "Date": "filters"}), [], False),
    "drm": ("Date", {}, _moved({}), [], False),
    "pym": ("Date", _PERIODS, _off("Date", Region="hidden", Years="rows"), [], False),
    "pfm": ("Date", _PERIODS, _off("Date", Years="filters"), [], False),
    "nrm": ("Num", _BY_10, _moved({}), [], False),
    "nfm": ("Num", _BY_10, _moved({"Region": "rows", "Num": "filters"}), [], False),
    "om": ("Item", {}, _moved({"Region": "rows", "Item": "hidden"}), [], False),
    "odm": ("Date", {}, _moved({"Region": "rows", "Date": "hidden"}), [], False),
    "oym": ("Date", _PERIODS, _off("Date"), [], False),
    "onm": ("Num", _BY_10, _moved({"Region": "rows", "Num": "hidden"}), [], False),
    "wt": ("When", _PERIODS, _off("When"), ["Years"], True),
}  # fmt: skip

HIDDEN: dict[str, Step] = {
    "om": _hide("A5"),  # bee
    "odm": _hide("A6"),  # 2024-03-09
    "oym": _hide("A5"),  # Qtr4, below 2023
    "onm": _hide("A5"),  # 13-22
}
"""Bases whose item is hidden by hand before the fields move: off the table, with no slicer."""

BEFORE: dict[str, dict[str, object]] = {"x": {"C4": "many"}}
"""A base's records changed before it is built: a text among the numbers of ``x``."""

# Records rewritten before the refresh: cells of Data; dates as serials.
_2026 = 46082.0  # 2026-03-01
EDITS: dict[str, dict[str, object]] = {
    "new_year": {"D3": _2026, "E4": _2026, "F5": 4096.0},
    "year_2027": {"D3": 46447.0},  # 2027-03-01, a year without a group before
    "no_2023": {"D2": 45414.0, "E2": 45414.0},  # 2024-05-02
    "late_2023": {"D2": 45291.0},  # 2023-12-31: the groups' start moves within its year
    "nums": {"C2": 1.0, "C11": 64.0},  # the start 1, the end 64: groups with other texts
    "nums_in": {"C3": 13.0},  # the bounds as they were
    "items": {"B3": "elk", "B7": "elk"},  # an item of its own; a bee left
    "no_group": {"B2": "cat", "B3": "cat", "B5": "cat", "B7": "cat", "B10": "cat", "B12": "cat"},
    "no_ant": {"B2": "cat", "B5": "cat", "B10": "cat"},
    "no_bee": {"B3": "cat", "B7": "cat", "B12": "cat"},
    "no_31": {"D5": 45518.0},  # 2024-08-14, a date there is
    "no_2025": {f"D{r}": 45518.0 for r in (8, 9, 10, 11, 13)},
    "all_dates": {f"D{r}": 46000.0 + r for r in range(2, 14)},  # no date that was there
    "no_text": {"C4": 25.0},
    "before": {"B3": "aardvark"},  # an item before every other
    "text": {"D4": "soon"},  # a text among the dates
    "text_num": {"C4": "many"},
}
# case: (base, changes). ("choose", field, values): its slicer chooses those alone; ("records",
# edit); ("filter", F(...)): on Region or Years; ("include", field): its "Include new items in
# manual filter"; ("ascending" or "descending", field): sorted so; ("page", field, value): the one
# item a report filter shows; ("from", field, value): values shown as the difference from that item.
Case = tuple[str, list[tuple[Any, ...]]]


def _choose(field: str, *values: object) -> tuple[Any, ...]:
    return ("choose", field, values)


_TOP = ("filter", F("Region", "count", 1, None, measure=0, top=True))
_OVER = ("filter", F("Region", "valueGreaterThan", 1000, None, measure=0))
_LABEL = ("filter", F("Region", "captionContains", "st"))
CASES: dict[str, Case] = {
    # each level of dates grouped by periods, off the table
    "p_years": ("p", [_choose("Years", "2024")]),
    "p_years_two": ("p", [_choose("Years", "2023", "2025")]),
    "p_quarters": ("p", [_choose("Quarters", "Qtr1")]),
    "p_months": ("p", [_choose("Months", "Mar", "Nov")]),
    "p_date": ("p", [_choose("Date", D(2024, 3, 9), D(2025, 6, 30), D(2024, 3, 31, 18, 30))]),
    "p_years_months": ("p", [_choose("Years", "2024"), _choose("Months", "Mar", "Nov")]),
    "p_years_quarters": ("p", [_choose("Years", "2025"), _choose("Quarters", "Qtr4")]),
    "p_years_date": ("p", [_choose("Years", "2024"), _choose("Date", D(2024, 3, 9),
                                                             D(2025, 1, 5))]),
    "p_apart": ("p", [_choose("Years", "2023"), _choose("Months", "Mar")]),  # no record in both
    "p_no_records": ("p", [_choose("Years", ("last",))]),  # past the end: ">..."
    "p_none_and_2023": ("p", [_choose("Years", ("first",), "2023")]),
    "p_empty_month": ("p", [_choose("Months", "Feb")]),
    # with other records
    "p_years_new": ("p", [_choose("Years", "2024"), ("records", "new_year")]),
    "p_years_2027": ("p", [_choose("Years", "2024", "2025"), ("records", "year_2027")]),
    "p_include_2027": (
        "p",
        [_choose("Years", "2024", "2025"), ("records", "year_2027"), ("include", "Years")],
    ),
    "p_months_new": ("p", [_choose("Months", "Mar"), ("records", "new_year")]),
    "p_date_new": ("p", [_choose("Date", D(2024, 3, 9), D(2025, 6, 30)), ("records", "new_year")]),
    "p_years_gone": ("p", [_choose("Years", "2023"), ("records", "no_2023")]),
    "p_years_gone_two": ("p", [_choose("Years", "2023", "2024"), ("records", "no_2023")]),
    "p_date_gone": ("p", [_choose("Date", D(2023, 11, 20)), ("records", "no_2023")]),
    "p_years_start": ("p", [_choose("Years", "2023"), ("records", "late_2023")]),
    "p_all_new": ("p", [("records", "new_year")]),
    "p_text": ("p", [_choose("Years", "2024"), ("records", "text")]),
    # beside filters, and column fields
    "p_top": ("p", [_choose("Years", "2024"), _TOP]),
    "p_over": ("p", [_choose("Months", "Mar", "Nov"), _OVER]),
    "p_label": ("p", [_choose("Years", "2024"), _LABEL]),
    "p_date_top": ("p", [_choose("Date", D(2024, 3, 9), D(2025, 11, 2)), _TOP]),
    "pc_years": ("pc", [_choose("Years", "2025")]),
    "pc_months": ("pc", [_choose("Months", "Mar"), _TOP]),
    # one level on an axis, another off it
    "py_months": ("py", [_choose("Months", "Mar")]),
    "py_months_top": ("py", [_choose("Months", "Mar", "Nov"),
                             ("filter", F("Years", "count", 1, None, measure=0, top=True))]),
    "py_both": ("py", [_choose("Years", "2024", "2025"), _choose("Months", "Jan")]),
    "py_date": ("py", [_choose("Date", D(2024, 3, 9), D(2025, 11, 2))]),
    "py_months_new": ("py", [_choose("Months", "Mar"), ("records", "new_year")]),
    "pm_years": ("pm", [_choose("Years", "2025")]),
    "pd_years": ("pd", [_choose("Years", "2024")]),
    "pd_months": ("pd", [_choose("Months", "Mar"), ("records", "new_year")]),
    # a level among the report filters
    "pf_years": ("pf", [_choose("Years", "2023", "2025")]),
    "pf_months": ("pf", [_choose("Months", "Mar")]),
    "pf_both": ("pf", [_choose("Years", "2024"), _choose("Months", "Mar", "Nov")]),
    "pf_date": ("pf", [_choose("Date", D(2024, 3, 9))]),
    "pf_years_new": ("pf", [_choose("Years", "2023", "2025"), ("records", "new_year")]),
    # timelines: 2024-03-01 to 2025-03-31, whole days
    "pt_span": ("pt", []),
    "pt_years": ("pt", [_choose("Years", "2024")]),
    "pt_new": ("pt", [("records", "new_year")]),
    "pt_top": ("pt", [_TOP]),
    "pft_span": ("pft", []),
    "pyt_span": ("pyt", []),
    "pyt_months": ("pyt", [_choose("Months", "Mar")]),
    "mt_span": ("mt", []),
    "mt_months": ("mt", [_choose("Months", "Mar")]),
    # months alone
    "m_months": ("m", [_choose("Months", "Mar", "Nov")]),
    "m_date": ("m", [_choose("Date", D(2024, 3, 9))]),
    "m_both": ("m", [_choose("Months", "Mar"), _choose("Date", D(2024, 3, 9), D(2025, 1, 5))]),
    # numbers grouped in their own field
    "n_one": ("n", [_choose("Num", "13-22")]),
    "n_two": ("n", [_choose("Num", "3-12", "43-52")]),
    "n_no_records": ("n", [_choose("Num", ("last",))]),
    "n_in": ("n", [_choose("Num", "13-22"), ("records", "nums_in")]),
    "n_bounds": ("n", [_choose("Num", "13-22"), ("records", "nums")]),
    "n_top": ("n", [_choose("Num", "3-12", "43-52"), _TOP]),
    "n_text": ("n", [_choose("Num", "13-22"), ("records", "text_num")]),
    "nf_one": ("nf", [_choose("Num", "3-12", "13-22")]),
    "nf_bounds": ("nf", [_choose("Num", "3-12", "13-22"), ("records", "nums")]),
    # items grouped by hand: Group1 is ant and bee
    "h_group": ("h", [_choose("Item2", "Group1")]),
    "h_single": ("h", [_choose("Item2", "cat")]),
    "h_item": ("h", [_choose("Item", "ant", "dog")]),
    "h_both": ("h", [_choose("Item2", "Group1"), _choose("Item", "ant", "dog")]),
    "h_group_new": ("h", [_choose("Item2", "Group1"), ("records", "items")]),
    "h_item_new": ("h", [_choose("Item", "ant", "dog"), ("records", "items")]),
    "h_group_gone": ("h", [_choose("Item2", "Group1"), ("records", "no_group")]),
    "h_over": ("h", [_choose("Item2", "Group1"), _OVER]),
    "hf_group": ("hf", [_choose("Item2", "Group1", "dog")]),
    "hf_item": ("hf", [_choose("Item", "ant", "dog")]),
    "hg_item": ("hg", [_choose("Item", "ant", "dog")]),
    "hi_group": ("hi", [_choose("Item2", "Group1")]),
    # dates with blanks
    "w_years": ("w", [_choose("Years", "2024")]),
    "w_blank": ("w", [_choose("Years", ("first",))]),
    "w_blank_months": ("w", [_choose("Months", ("first",), "Mar")]),
    "w_date_blank": ("w", [_choose("When", None, D(2024, 3, 9))]),
    "w_years_new": ("w", [_choose("Years", "2024"), ("records", "new_year")]),
    "wt_span": ("wt", []),
    "wt_years": ("wt", [_choose("Years", "2024", ("first",))]),
    # everything chosen gone from the field
    "p_gone_include": (
        "p", [_choose("Years", "2023"), ("records", "no_2023"), ("include", "Years")]
    ),
    "p_gone_months": (
        "p", [_choose("Years", "2023"), _choose("Months", "Mar"), ("records", "no_2023")]
    ),
    "p_gone_top": ("p", [_choose("Years", "2023"), ("records", "no_2023"), _TOP]),
    "py_gone": ("py", [_choose("Years", "2023"), ("records", "no_2023")]),
    "pf_gone": ("pf", [_choose("Years", "2023"), ("records", "no_2023")]),
    "nr_bounds": ("nr", [_choose("Num", "13-22"), ("records", "nums")]),
    "nr_one": ("nr", [_choose("Num", "13-22"), ("records", "nums_in")]),
    "h_item_gone": ("h", [_choose("Item", "ant"), ("records", "no_ant")]),
    "d_one": ("d", [_choose("Date", D(2024, 3, 9)), ("records", "new_year")]),
    "d_gone": ("d", [_choose("Date", D(2023, 11, 20)), ("records", "no_2023")]),
    "dr_gone": ("dr", [_choose("Date", D(2023, 11, 20)), ("records", "no_2023")]),
    "p_text_date": ("p", [_choose("Date", D(2024, 3, 9), D(2025, 6, 30)), ("records", "text")]),
    "x_gone": ("x", [_choose("Num", "many"), ("records", "no_text")]),
    "pf_gone_last": ("pf", [_choose("Years", "2025"), ("records", "no_2025")]),
    "pf_gone_months": (
        "pf", [_choose("Years", "2023"), _choose("Months", "Mar"), ("records", "no_2023")]
    ),
    "py_gone_last": ("py", [_choose("Years", "2025"), ("records", "no_2025")]),
    "nrm_one": ("nrm", [_choose("Num", "13-22"), ("records", "nums_in")]),
    "nrm_bounds": ("nrm", [_choose("Num", "13-22"), ("records", "nums")]),
    "nfm_bounds": ("nfm", [_choose("Num", "13-22"), ("records", "nums")]),
    "dr_all_gone": ("dr", [_choose("Date", D(2024, 3, 9)), ("records", "all_dates")]),
    "drm_all_gone": ("drm", [_choose("Date", D(2024, 3, 9)), ("records", "all_dates")]),
    "d_all_gone": ("d", [_choose("Date", D(2024, 3, 9)), ("records", "all_dates")]),
    "pym_gone_include": (
        "pym", [_choose("Years", "2023"), ("records", "no_2023"), ("include", "Years")]
    ),
    "pym_gone_last": ("pym", [_choose("Years", "2025"), ("records", "no_2025")]),
    "drm_gone_descending": (
        "drm",
        [_choose("Date", D(2024, 3, 31, 18, 30)), ("records", "no_31"), ("descending", "Date")],
    ),
    **{
        f"{base}_gone{case}": (base, [_choose(field, *values), ("records", edit)])
        for field, values, edit, case, bases in (
            ("Item", ("bee",), "no_bee", "", ("i", "im", "if", "ifm", "io")),
            ("Item", ("ant", "bee"), "no_bee", "_one", ("i", "im", "if", "ifm", "io")),
            ("Date", (D(2024, 3, 31, 18, 30),), "no_31", "", ("df", "dfm", "drm")),
            ("Date", (D(2024, 3, 31, 18, 30), D(2024, 11, 2)), "no_31", "_one", ("df", "dfm")),
            ("Years", ("2023",), "no_2023", "", ("pym", "pfm")),
        )
        for base in bases
    },
    # a report filter showing one item, beside a slicer that chooses it or with none
    **{
        f"{base}_page{case}": (base, [("page", field, value), *edits])
        for field, value, edit, bases in (
            ("Item", "bee", "no_bee", ("if", "ifm")),
            ("Date", D(2024, 3, 31, 18, 30), "no_31", ("df", "dfm")),
            ("Years", "2023", "no_2023", ("pf", "pfm")),
            ("Num", "13-22", "nums", ("nf", "nfm")),
        )
        for base in bases
        for case, edits in (("", []), ("_gone", [("records", edit)]))
    },
    # an item hidden by hand, its field then taken off the table, which has no slicer
    **{base: (base, []) for base in HIDDEN},
    **{f"{base}_new": (base, [("records", "new_year")]) for base in HIDDEN},
    # an item pointed at, with others before it: sorted, or its end groups named anew
    "if_page_before": (
        "if", [("page", "Item", "bee"), ("records", "before"), ("ascending", "Item")]
    ),
    "ifm_page_before": (
        "ifm", [("page", "Item", "bee"), ("records", "before"), ("ascending", "Item")]
    ),
    "pfm_page_2024": ("pfm", [("page", "Years", "2024"), ("records", "no_2023")]),
    "pf_page_2024": ("pf", [("page", "Years", "2024"), ("records", "no_2023")]),
    "im_from": ("im", [("from", "Item", "bee")]),
    "im_from_before": (
        "im", [("from", "Item", "bee"), ("records", "before"), ("ascending", "Item")]
    ),
    "pym_from": ("pym", [("from", "Years", "2024")]),
    "pym_from_2024": ("pym", [("from", "Years", "2024"), ("records", "no_2023")]),
    "pym_from_gone": ("pym", [("from", "Years", "2023"), ("records", "no_2023")]),
    "pm_from": ("pm", [("from", "Months", "Mar"), ("records", "no_2023")]),
    "nrm_from_gone": ("nrm", [("from", "Num", "13-22"), ("records", "nums")]),
}  # fmt: skip


def build(path: Path, base: str) -> None:
    """The source workbook: a base's records on ``Data`` (dates shown so), an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(FIELDS))
    for record in RECORDS:
        data.append(list(record))
    for r, c in itertools.product(range(2, len(RECORDS) + 2), (4, 5)):
        data.cell(r, c).number_format = "yyyy-mm-dd"
    for ref, value in BEFORE.get(base, {}).items():
        data[ref] = value
    wb.create_sheet("Pivot")
    wb.save(path)


def field_name(base: str, field: str) -> str:
    """A field's name in the cache: ``Years`` is ``Years (Date)``."""
    return f"{field} ({BASES[base][0]})" if field in PERIODS else field


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds, groups and moves each base, adds its slicers and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for base in only or BASES:
            field, grouped, moved, slicers, timeline = BASES[base]
            name = f"{base}.xlsx"
            files[name] = Path(tmp) / name
            build(files[name], base)
            steps: list[Step] = [
                {"op": "open"},
                {"op": "pivot_table", "source": SOURCE, "destination": "Pivot!A3", "name": "PT",
                 "values": SUM, "rows": [field]},
                *(step for step in (grouped, HIDDEN.get(base), moved) if step),
                *({"op": "slicer", "id": f"slicer_{f.lower()}", "pivot": "PT",
                   "field": field_name(base, f), "sheet": "Pivot"} for f in slicers),
            ]  # fmt: skip
            if timeline:
                start, end = (d.date().isoformat() for d in TIMELINE)
                steps.append({"op": "timeline", "pivot": "PT", "field": field, "sheet": "Pivot",
                              "start": start, "end": end})  # fmt: skip
            steps += [
                {"op": "save_as", "name": f"{base}.built.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(
            job_id, f"probe {NAME}: tables with grouped fields and slicers", workbooks
        )
        return _write_job(out / job_id, manifest, files)


def templates(result: Path) -> None:
    """The bases job's copies, stripped, as the templates."""
    from capture.strip import strip

    TEMPLATES.mkdir(parents=True, exist_ok=True)
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    for copy in sorted((result / "artifacts").glob("*.built.xlsx")):
        strip(copy, TEMPLATES / copy.name.replace(".built", ""))
        print(copy.name)


# The cases ----------------------------------------------------------------------------------


def cache_names(cache_xml: str) -> list[str]:
    """The cache's field names, the groups' last."""
    return re.findall(r'<cacheField name="([^"]*)"', cache_xml)


def field_items(cache_xml: str, name: str) -> list[object]:
    """A field's values as its items index them: its groups' texts, or its shared items."""
    m = re.search(rf'<cacheField name="{re.escape(name)}".*?</cacheField>', cache_xml, re.S)
    assert m is not None, name
    grouped = re.search(r"<groupItems\b[^>]*>(.*?)</groupItems>", m[0], re.S)
    if grouped is None:
        return shared_values(cache_xml, name)
    return shared_values(f'<cacheField name="g">{grouped[1]}</cacheField>', "g")


def _pick(values: Sequence[object], wanted: Sequence[object]) -> set[int]:
    """The indexes chosen; ``("first",)`` and ``("last",)``, the groups before and past the rest."""
    ends = {("first",): 0, ("last",): len(values) - 1}
    return {ends[w] if isinstance(w, tuple) else values.index(w) for w in wanted}


def _apply(book: _Book, base: str, field: str, wanted: Sequence[object]) -> None:
    """A slicer's choice: its cache's items and the pivot field's hidden ones."""
    name = field_name(base, field)
    cache = book.get(_CACHE)
    chosen = _pick(field_items(cache, name), wanted)

    def item(m: re.Match[str]) -> str:
        rest = re.sub(r'\s+s="1"', "", m[2])
        return f'<i x="{m[1]}"' + (' s="1"' if int(m[1]) in chosen else "") + rest + "/>"

    if field in BASES[base][3]:
        book.sub(book.slicer_cache(name), r'<i x="(\d+)"([^/]*)/>', item, count=0)
    text = book.get(_TABLE)
    found = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S))
    m = found[cache_names(cache).index(name)]
    hidden = re.sub(
        r'<item x="(\d+)"/>',
        lambda i: i[0] if int(i[1]) in chosen else f'<item h="1" x="{i[1]}"/>',
        m[0],
    )
    assert hidden != m[0], (base, field)
    if 'axis="axisPage"' in hidden:  # several items of a report filter, as Excel marks them
        hidden = hidden.replace("<pivotField ", '<pivotField multipleItemSelectionAllowed="1" ', 1)
    book.put(_TABLE, text[: m.start()] + hidden + text[m.end() :])


def _show_one(book: _Book, base: str, field: str, value: object) -> None:
    """A report filter showing one item, as Excel writes it: the page field's item, none hidden."""
    name = field_name(base, field)
    cache, text = book.get(_CACHE), book.get(_TABLE)
    x = _pick(field_items(cache, name), [value]).pop()
    found = re.findall(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S)
    own = re.findall(r'<item x="(\d+)"/>', found[cache_names(cache).index(name)])
    book.sub(_TABLE, r"<pageField ", f'<pageField item="{own.index(str(x))}" ')
    if field in BASES[base][3]:
        book.sub(
            book.slicer_cache(name),
            r'<i x="(\d+)"([^/]*)/>',
            lambda m: f'<i x="{m[1]}"' + (' s="1"' if int(m[1]) == x else "")
            + re.sub(r'\s+s="1"', "", m[2]) + "/>",
            count=0,
        )  # fmt: skip


def case_file(case: str, path: Path) -> None:
    """The template of ``case``'s base with its changes."""
    base, changes = CASES[case]
    book = _Book(TEMPLATES / f"{base}.xlsx")
    names = cache_names(book.get(_CACHE))
    for change in changes:
        if change[0] == "choose":
            _apply(book, base, change[1], change[2])
        elif change[0] == "records":
            _records(book, EDITS[change[1]])
        elif change[0] == "page":
            _show_one(book, base, change[1], change[2])
        elif change[0] == "from":  # Show Values As > Difference From the item
            x = _pick(field_items(book.get(_CACHE), field_name(base, change[1])), [change[2]]).pop()
            at = names.index(field_name(base, change[1]))
            own = re.findall(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", book.get(_TABLE), re.S)
            place = re.findall(r'<item x="(\d+)"/>', own[at]).index(str(x))
            book.sub(
                _TABLE,
                r'baseField="\d+" baseItem="\d+"',
                f'showDataAs="difference" baseField="{at}" baseItem="{place}"',
            )
        elif change[0] in ("include", "ascending", "descending"):
            added = {"include": 'includeNewItemsInFilter="1" '} | {
                order: f'sortType="{order}" ' for order in ("ascending", "descending")
            }
            text = book.get(_TABLE)
            found = list(re.finditer(r"<pivotField ", text))
            end = found[names.index(field_name(base, change[1]))].end()
            book.put(_TABLE, text[:end] + added[change[0]] + text[end:])
        else:
            field, *rest = change[1]
            xml = filter_xml("name", ("Name", *rest), 9)  # type: ignore[arg-type]
            index = names.index(field_name(base, field))
            xml = re.sub(r'fld="\d+"', f'fld="{index}"', xml, count=1)
            if "</filters>" in book.get(_TABLE):  # after the timeline's
                book.sub(_TABLE, r'<filters count="1">', '<filters count="2">')
                book.sub(_TABLE, "</filters>", xml + "</filters>")
            else:
                _add_filters(book, _TABLE, [xml], None)
    book.save(path)


def records(case: str) -> list[tuple[object, ...]]:
    """The records a case's refresh reads, dates as ``datetime``."""
    out = [list(r) for r in RECORDS]
    for ref, value in BEFORE.get(CASES[case][0], {}).items():
        out[int(ref[1:]) - 2]["ABCDEF".index(ref[0])] = value
    for change in CASES[case][1]:
        if change[0] == "records":
            for ref, value in EDITS[change[1]].items():
                if ref[0] in "DE" and isinstance(value, float):
                    value = D(1899, 12, 30) + dt.timedelta(days=value)
                out[int(ref[1:]) - 2]["ABCDEF".index(ref[0])] = value
    return [tuple(r) for r in out]


def rows(case: str, copy: Path, again: Path) -> list[str]:
    """``pivot_filter``'s rows of a refresh's copy; whether the second refresh's are the same."""
    out = filter_rows(case, copy, groups_first=True)
    second = filter_rows(case, again, groups_first=True)
    # a refresh under a timeline gives its filter the next id, and changes nothing else
    same = [[re.sub(r' id="\d+"', "", r) for r in found] for found in (out, second)]
    out.append(f"{case}\tagain\t\t\t{'same' if same[0] == same[1] else second!r}")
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
            steps: list[Step] = [{"op": "open"}]
            for copy in ("saved", "again"):
                steps += [
                    {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                    {"op": "save_as", "name": f"{case}.{copy}.xlsx", "format": "xlsx"},
                ]
            workbooks.append({"file": file, "steps": [*steps, {"op": "close", "save": False}]})
        manifest = _manifest(job_id, f"probe {NAME}: each case refreshed twice", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_group_slicers.tsv`` and its manifest."""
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
        f"# generator: capture/{NAME}_probe.py",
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
    """Excel for Mac's refreshes of each case: ``pivot_group_slicers_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        paths = [CONTAINER / f"xlrecalc_gs_{case}{end}.xlsx" for end in ("", "_saved", "_again")]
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
        f"# generator: capture/{NAME}_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   opened and refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command(f"capture.{NAME}_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refreshes of each case")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the tables")
    jobbing = _cli.action(actions, "job", "write the Windows job that refreshes each case")
    for action, what in ((basing, "BASE"), (jobbing, "CASE")):
        action.add_argument("job", metavar="JOB")
        action.add_argument("out", type=Path, metavar="OUT")
        action.add_argument("only", nargs="*", metavar=what)
    templating = _cli.action(actions, "templates", "the bases job's copies as the templates")
    templating.add_argument("result", type=Path, metavar="RESULT")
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
