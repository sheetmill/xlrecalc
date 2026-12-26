"""Label filters on fields of formatted numbers and dates, and on renamed items.

    uv run python -m capture.pivot_number_format_probe bases JOB_ID OUT_DIR    # Windows
    uv run python -m capture.pivot_number_format_probe templates RESULT_DIR   # its copies, stripped
    uv run python -m capture.pivot_number_format_probe made JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_number_format_probe made_templates RESULT_DIR
    uv run python -m capture.pivot_number_format_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_number_format_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_number_format_probe mac           # drives Excel for Mac

A label filter that matches texts tests a number or a date by its text in some number format. Excel
for Windows builds the tables of ``BASES`` (rows Item, Sum of Amount, each Amount a power of two;
``pivot_table``) over ``SOURCES``: ``num`` (numbers, General), ``pct`` (the same, the column as
``0%``), ``mix`` (numbers, dates with and without times, texts, a logical, a blank) and ``dated``
(dates shown ``yyyy-mm-dd``, a text, a blank) and ``txt`` (numbers, texts that read as numbers,
logicals, the text ``TRUE``, an error, texts, a blank). The copies, stripped, are in
``tests/captures/pivot_number_format_templates/``.

A case of ``CASES`` changes one in file form: the number format of the pivot field
(``pivotField@numFmtId``), of the cache field (``cacheField@numFmtId``), of the source's cells and
of the table's own formatting of the labels (``formats``, a ``dxf``), each apart or, over numbers,
the first three together (a source cell's style decides whether Excel reads a date); items renamed
(``item@n``); and a label filter (``capture/pivot_filter_probe.py``'s form). ``c_*`` use
``pivot_citem_dates``' table ``d``, dates beside a calculated item. ``MADE``: what Excel writes
itself (the ``made`` job), filters typed in the dialogs (``press_keys``) or given to
``PivotFilters.Add2`` (``pivot_filter``): the dialogs write the criterion as typed
(``stringValue1``) and, read as a number, in ``customFilter@val``, ``v_*`` the two unlike; the
copies are in ``tests/captures/pivot_number_format_made/``, and cases too.

Excel opens each case, refreshes the table twice and saves a copy after each (``refresh_pivot``;
Mac: ``capture/pivot_refresh_only.applescript`` over the file, then over its copy). ``rows`` reads
what ``pivot_filter``'s does, and the formats left: the pivot field's, the cache field's and the row
labels' cells'. A row ``again`` says the second copy gives the same. ``press_keys``,
``pivot_filter`` and ``refresh_pivot`` are steps of the job format's version ``capture/job.py``
cites.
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
from capture.pivot_citem_dates_probe import TEMPLATES as CITEM_TEMPLATES
from capture.pivot_filter_probe import _TABLE, HEADER, F, _add_filters, filter_xml
from capture.pivot_filter_probe import rows as filter_rows
from capture.pivot_slicer_probe import _Book

NAME = "pivot_number_format"
TEMPLATES = CAPTURES / "pivot_number_format_templates"
MADE_DIR = CAPTURES / "pivot_number_format_made"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_STYLES = "xl/styles.xml"
_DATA = "xl/worksheets/sheet1.xml"
D = dt.datetime
FIELDS = ("Item", "Amount")
_NUMBERS: list[object] = [
    0.5, 0.25, 0.1234, 1, 5, 12.345, 1234.5, -1234.5, 1000000, 1 / 3, 0, 123456789012.5,
]  # fmt: skip
_MIXED: list[object] = [
    "pear", 3.5, 45700.25, True, D(2024, 5, 1), D(2024, 11, 20), D(2026, 12, 9, 10, 5),
    D(2026, 12, 9, 22, 5, 30), None, "apple",
]  # fmt: skip
_DATED: list[object] = [D(2024, 5, 1), D(2024, 11, 20), D(2026, 12, 9), "n/a", None]
_TEXTS: list[object] = [
    7, "7", "7.0", "700%", "1/7/1900", "7x", 0, 1, True, False, "TRUE", "#N/A", "a", "p", None,
]  # fmt: skip
SOURCES: dict[str, list[object]] = {
    "num": _NUMBERS, "pct": _NUMBERS, "mix": _MIXED, "dated": _DATED,
    "txt": _TEXTS,
}  # fmt: skip
_ISO, _ISO_TIME = "yyyy\\-mm\\-dd", "yyyy\\-mm\\-dd\\ hh:mm"
_BUILTIN = {
    "General": 0, "0.00": 2, "#,##0": 3, "#,##0.00": 4, "($": 7, "0%": 9, "0.00%": 10,
    "0.00E+00": 11, "# ?/?": 12, "short date": 14, "d-mmm-yy": 15, "h:mm": 20,
    "short date time": 22, "accounting": 44, "@": 49,
}  # fmt: skip
"""Number formats named by their ids; any other is written by its code."""

# What a case changes: the formats (all: pivot, cache and source alike), the renamed items.
Spec = tuple[str, dict[str, str], dict[object, str], Any]


def _l(kind: str, v1: str, v2: str | None = None) -> Any:
    return F("Name", "caption" + kind, v1, v2)


def _listed(text: str) -> Any:
    return F("Name", "captionEqual", text, listed=True)


def _num(code: str | None, spec: Any, **renamed: str) -> Spec:
    return ("num", {} if code is None else {"all": code}, {}, spec)


def _mix(code: str | None, spec: Any) -> Spec:
    return ("mix", {} if code is None else {"pivot": code}, {}, spec)


_P, _C, _S, _X = '"p"0.00', '"c"0.00', '"s"0.00', '"x"0.00'
_USD = '"$"#,##0.00'
_TEN: dict[object, str] = {5: "ten", 1234.5: "7"}
_NAMES: dict[object, str] = {"pear": "Zebra", D(2024, 5, 1): "Mayday", None: "none", 3.5: "45"}
_PCT, _TH, _FX = "0%", "#,##0.00", "0.00"

CASES: dict[str, Spec | str] = {
    # which format: the pivot field's (p), the cache field's (c), the source cells' (s), the
    # table's own formatting's (x)
    **{f"w_pcs_{k}": ("num", {"pivot": _P, "cache": _C, "source": _S}, {}, _l("BeginsWith", k))
       for k in "pcs"},
    **{f"w_cs_{k}": ("num", {"cache": _C, "source": _S}, {}, _l("BeginsWith", k)) for k in "cs"},
    "w_s_s": ("num", {"source": _S}, {}, _l("BeginsWith", "s")),
    "w_c_c": ("num", {"cache": _C}, {}, _l("BeginsWith", "c")),
    "w_p_p": ("num", {"pivot": _P}, {}, _l("BeginsWith", "p")),
    **{f"w_px_{k}": ("num", {"pivot": _P, "dxf": _X}, {}, _l("BeginsWith", k)) for k in "px"},
    "w_x_x": ("num", {"dxf": _X}, {}, _l("BeginsWith", "x")),
    "w_x_none": ("num", {"dxf": _X}, {}, _l("Equal", "5")),
    "w_pct_built": ("pct", {}, {}, _l("Contains", "%")),
    "w_pct_source": ("pct", {"source": "General"}, {}, _l("Contains", "%")),
    # General
    "n_third_9": _num(None, _l("Contains", "333333333")),
    "n_third_10": _num(None, _l("Contains", "3333333333")),
    "n_third_15": _num(None, _l("Contains", "333333333333333")),
    "n_wide_dot": _num(None, _l("EndsWith", "12.5")),
    "n_wide_exp": _num(None, _l("Contains", "E+")),
    # percent: typed as shown, as the number
    "pct_eq_shown": _num(_PCT, _l("Equal", "50%")),
    "pct_eq_bare": _num(_PCT, _l("Equal", "0.5")),
    "pct_eq_50": _num(_PCT, _l("Equal", "50")),
    "pct_ne_shown": _num(_PCT, _l("NotEqual", "50%")),
    "pct_contains": _num(_PCT, _l("Contains", "%")),
    "pct_begins_1": _num(_PCT, _l("BeginsWith", "1")),
    "pct_gt_shown": _num(_PCT, _l("GreaterThan", "30%")),
    "pct_gt_bare": _num(_PCT, _l("GreaterThan", "0.3")),
    "pct_gt_30": _num(_PCT, _l("GreaterThan", "30")),
    "pct_ge_round": _num(_PCT, _l("GreaterThanOrEqual", "0.12")),
    "pct_le_shown": _num(_PCT, _l("LessThanOrEqual", "12%")),
    "pct_between_shown": _num(_PCT, _l("Between", "20%", "60%")),
    "pct_between_bare": _num(_PCT, _l("Between", "0.2", "0.6")),
    "pct_notbetween": _num(_PCT, _l("NotBetween", "0.2", "0.6")),
    # thousands
    "th_contains": _num(_TH, _l("Contains", ",")),
    "th_eq_shown": _num(_TH, _l("Equal", "1,234.50")),
    "th_eq_bare": _num(_TH, _l("Equal", "1234.5")),
    "th_gt_shown": _num(_TH, _l("GreaterThan", "1,000")),
    "th_gt_bare": _num(_TH, _l("GreaterThan", "1000")),
    "th_between_shown": _num(_TH, _l("Between", "1,000", "2,000")),
    "th_begins_minus": _num(_TH, _l("BeginsWith", "-")),
    # fixed decimals: 0.1234 and 12.345 rounded
    "fx_eq_shown": _num(_FX, _l("Equal", "0.50")),
    "fx_eq_bare": _num(_FX, _l("Equal", "0.5")),
    "fx_eq_round": _num(_FX, _l("Equal", "0.12")),
    "fx_gt_round": _num(_FX, _l("GreaterThan", "0.12")),
    "fx_le_round": _num(_FX, _l("LessThanOrEqual", "0.12")),
    "fx_ends": _num(_FX, _l("EndsWith", "00")),
    # currency and accounting
    "cu_begins": _num(_USD, _l("BeginsWith", "$")),
    "cu_begins_minus": _num(_USD, _l("BeginsWith", "-$")),
    "cu_eq_shown": _num(_USD, _l("Equal", "$5.00")),
    "cu_eq_bare": _num(_USD, _l("Equal", "5")),
    "cu_gt_shown": _num(_USD, _l("GreaterThan", "$5.00")),
    "cu_gt_bare": _num(_USD, _l("GreaterThan", "5")),
    "cu_between_shown": _num(_USD, _l("Between", "$1.00", "$20.00")),
    "pa_begins": _num("($", _l("BeginsWith", "(")),
    "pa_eq": _num("($", _l("Equal", "$5.00")),
    "pa_eq_space": _num("($", _l("Equal", "$5.00 ")),
    "ac_eq": _num("accounting", _l("Equal", "$5.00")),
    "ac_begins": _num("accounting", _l("BeginsWith", "$")),
    "ac_begins_space": _num("accounting", _l("BeginsWith", " $")),
    "ac_ends": _num("accounting", _l("EndsWith", "0")),
    "ac_dash": _num("accounting", _l("Contains", "-")),
    # other formats
    "sci_eq": _num("0.00E+00", _l("Equal", "5.00E-01")),
    "fr_eq": _num("# ?/?", _l("Equal", "1/2")),
    "fr_ends": _num("# ?/?", _l("EndsWith", "1/2")),
    "tx_third": _num("@", _l("Contains", "3333333333")),
    "hi_contains": _num(";;;", _l("Contains", "5")),
    "hi_eq_shown": _num(";;;", _l("NotContains", "5")),
    "zero_eq": _num('0.00;-0.00;"none"', _l("Equal", "none")),
    "red_begins": _num("0.00;[Red]\\(0.00\\)", _l("BeginsWith", "(")),
    "cond_begins": _num('[>=1000]"k"0.0;0.0', _l("BeginsWith", "k")),
    # a criterion other than a plain number, under General
    "g_gt_pct": _num(None, _l("GreaterThan", "30%")),
    "g_gt_comma": _num(None, _l("GreaterThan", "1,000")),
    "g_gt_usd": _num(None, _l("GreaterThan", "$5")),
    "g_gt_paren": _num(None, _l("GreaterThan", "(5)")),
    "g_gt_space": _num(None, _l("GreaterThan", " 5 ")),
    "g_gt_fraction": _num(None, _l("GreaterThan", "1 1/2")),
    "g_gt_exp": _num(None, _l("GreaterThan", "1e3")),
    "g_gt_date": _num(None, _l("GreaterThan", "1/1/2000")),
    "g_gt_time": _num(None, _l("GreaterThan", "6:00")),
    "g_gt_true": _num(None, _l("GreaterThan", "TRUE")),
    "g_lt_true": _num(None, _l("LessThan", "TRUE")),
    "g_eq_exp": _num(None, _l("Equal", "5E0")),
    # dates, the default format
    "d_slash": _mix(None, _l("Contains", "/")),
    "d_begins": _mix(None, _l("BeginsWith", "5/1")),
    "d_year": _mix(None, _l("Contains", "2024")),
    "d_eq_four": _mix(None, _l("Equal", "5/1/2024")),
    "d_eq_two": _mix(None, _l("Equal", "5/1/24")),
    "d_time": _mix(None, _l("EndsWith", "10:05")),
    "d_time_22": _mix(None, _l("Contains", "22:05")),
    "d_seconds": _mix(None, _l("EndsWith", ":30")),
    "d_pm": _mix(None, _l("Contains", "M")),
    "d_colon": _mix(None, _l("Contains", ":")),
    "d_not_slash": _mix(None, _l("NotContains", "/")),
    "d_serial": _mix(None, _l("BeginsWith", "45")),
    # dates, a format
    "d14_eq": _mix("short date", _l("Equal", "5/1/2024")),
    "d14_eq_two": _mix("short date", _l("Equal", "5/1/24")),
    "d14_colon": _mix("short date", _l("Contains", ":")),
    "d14_slash": _mix("short date", _l("Contains", "/")),
    "d22_ends": _mix("short date time", _l("EndsWith", "0:00")),
    "d22_number": _mix("short date time", _l("Contains", "1900")),
    "d15_may": _mix("d-mmm-yy", _l("Contains", "may")),
    "d15_jan": _mix("d-mmm-yy", _l("Contains", "Jan")),
    "diso_begins": _mix(_ISO, _l("BeginsWith", "2024-")),
    "diso_slash": _mix(_ISO, _l("Contains", "/")),
    "diso_colon": _mix(_ISO, _l("Contains", ":")),
    "dlong_day": _mix("[$-F800]dddd\\,\\ mmmm\\ dd\\,\\ yyyy", _l("BeginsWith", "Wed")),
    "dde_mai": _mix("[$-407]d\\.\\ mmmm\\ yyyy", _l("Contains", "Mai")),
    "dtime_eq": _mix("h:mm", _l("Equal", "10:05")),
    "dfx_contains": _mix("#,##0.00", _l("Contains", ",")),
    "dtext_section": _mix('0.00;-0.00;0.00;"<"@">"', _l("BeginsWith", "<")),
    "dtext_at": _mix('0.00;-0.00;0.00;"<"@">"', _l("Equal", "pear")),
    # dates, the comparing kinds
    "o_gt_date": _mix(None, _l("GreaterThan", "1/1/2025")),
    "o_gt_iso": _mix(None, _l("GreaterThan", "2025-01-01")),
    "o_gt_serial": _mix(None, _l("GreaterThan", "45658")),
    "o_lt_date": _mix(None, _l("LessThan", "1/1/2025")),
    "o_between": _mix(None, _l("Between", "1/1/2025", "1/1/2027")),
    "o_ge_shown": _mix(_ISO, _l("GreaterThanOrEqual", "2024-11-20")),
    "o_gt_14": _mix("short date", _l("GreaterThan", "1/1/2025")),
    "o_lt_text": _mix(None, _l("LessThan", "m")),
    # dates shown alike in the source
    "u_begins": ("dated", {}, {}, _l("BeginsWith", "2024-")),
    "u_slash": ("dated", {}, {}, _l("Contains", "/")),
    "u_source": ("dated", {"source": "short date"}, {}, _l("Contains", "-")),
    "u_source_slash": ("dated", {"source": "short date"}, {}, _l("Contains", "/")),
    "u_pivot": ("dated", {"pivot": "d-mmm-yy"}, {}, _l("Contains", "May")),
    "u_none": ("dated", {"pivot": "General", "cache": "General"}, {}, _l("Contains", "/")),
    # dates beside a calculated item
    "c_slash": ("citem", {"pivot": "General"}, {}, _l("Contains", "/")),
    "c_colon": ("citem", {"pivot": "General"}, {}, _l("Contains", ":")),
    "c_year": ("citem", {"pivot": "General"}, {}, _l("Contains", "2026")),
    "c_14": ("citem", {"pivot": "short date"}, {}, _l("Contains", ":")),
    "c_fixed": ("citem", {"pivot": "#,##0.00"}, {}, _l("Contains", ",")),
    # renamed items: 5 "ten", 1234.5 "7"; pear "Zebra", a date "Mayday", the blank "none", 3.5 "45"
    "r_contains_ten": ("num", {}, _TEN, _l("Contains", "ten")),
    "r_eq_5": ("num", {}, _TEN, _l("Equal", "5")),
    "r_eq_7": ("num", {}, _TEN, _l("Equal", "7")),
    "r_gt_2": ("num", {}, _TEN, _l("GreaterThan", "2")),
    "r_gt_100": ("num", {}, _TEN, _l("GreaterThan", "100")),
    "r_lt_10": ("num", {}, _TEN, _l("LessThan", "10")),
    "r_between_6_8": ("num", {}, _TEN, _l("Between", "6", "8")),
    "r_gt_s": ("num", {}, _TEN, _l("GreaterThan", "s")),
    "r_lt_s": ("num", {}, _TEN, _l("LessThan", "s")),
    "r_fmt_comma": ("num", {"all": _TH}, _TEN, _l("Contains", ",")),
    "r_fmt_ten": ("num", {"all": _TH}, _TEN, _l("Equal", "ten")),
    "r_fmt_7": ("num", {"all": _TH}, _TEN, _l("Equal", "7")),
    "r_fmt_7_00": ("num", {"all": _TH}, _TEN, _l("Equal", "7.00")),
    "r_zeb": ("mix", {}, _NAMES, _l("BeginsWith", "zeb")),
    "r_pear": ("mix", {}, _NAMES, _l("BeginsWith", "pe")),
    "r_gt_q": ("mix", {}, _NAMES, _l("GreaterThan", "q")),
    "r_lt_n": ("mix", {}, _NAMES, _l("LessThan", "n")),
    "r_mayday": ("mix", {}, _NAMES, _l("Contains", "mayd")),
    "r_date_slash": ("mix", {}, _NAMES, _l("Contains", "/")),
    "r_date_gt": ("mix", {}, _NAMES, _l("GreaterThan", "45000")),
    "r_none": ("mix", {}, _NAMES, _l("Equal", "none")),
    "r_blank": ("mix", {}, _NAMES, _l("Equal", "(blank)")),
    # a second set: a fraction read by the field's format, equality by value
    "fr_gt_half": _num("# ?/?", _l("GreaterThan", "1/2")),
    "fr_eq_eighth": _num("# ?/?", _l("Equal", "1/8")),
    "fr_eq_third": _num("# ?/?", _l("Equal", "1/3")),
    "fr_ne_half": _num("# ?/?", _l("NotEqual", "1/2")),
    "g_eq_half": _num(None, _l("Equal", "1/2")),
    "g_gt_half": _num(None, _l("GreaterThan", "1/2")),
    "th_gt_half": _num(_TH, _l("GreaterThan", "1/2")),
    "pct_gt_half": _num(_PCT, _l("GreaterThan", "1/2")),
    "pct_ne_bare": _num(_PCT, _l("NotEqual", "0.5")),
    "fx_ne_round": _num(_FX, _l("NotEqual", "0.12")),
    "g_eq_third_15": _num(None, _l("Equal", "0.333333333333333")),
    "g_eq_third_9": _num(None, _l("Equal", "0.333333333")),
    "g_eq_star": _num(None, _l("Equal", "5*")),
    # numbers, logicals, errors and texts reading as numbers
    **{f"t_{name}": ("txt", {}, {}, spec) for name, spec in {
        "eq_7": _l("Equal", "7"), "eq_7_0": _l("Equal", "7.0"), "ne_7": _l("NotEqual", "7"),
        "eq_700": _l("Equal", "700%"), "eq_space": _l("Equal", " 7"),
        "begins_7": _l("BeginsWith", "7"), "eq_star": _l("Equal", "7*"),
        "eq_true": _l("Equal", "TRUE"), "ne_true": _l("NotEqual", "true"),
        "begins_true": _l("BeginsWith", "TRUE"), "gt_false": _l("GreaterThan", "FALSE"),
        "ge_false": _l("GreaterThanOrEqual", "FALSE"), "lt_true": _l("LessThan", "TRUE"),
        "le_true": _l("LessThanOrEqual", "TRUE"), "between_fl_tr": _l("Between", "FALSE", "TRUE"),
        "eq_na": _l("Equal", "#N/A"), "ne_na": _l("NotEqual", "#N/A"),
        "gt_na": _l("GreaterThan", "#N/A"), "ge_na": _l("GreaterThanOrEqual", "#N/A"),
        "lt_na": _l("LessThan", "#N/A"), "ge_7": _l("GreaterThanOrEqual", "7"),
        "le_7": _l("LessThanOrEqual", "7"), "notbetween_2_8": _l("NotBetween", "2", "8"),
        "notbetween_b_q": _l("NotBetween", "b", "q"), "between_5_m": _l("Between", "5", "m"),
        "between_b_5": _l("Between", "b", "5"), "notbetween_5_m": _l("NotBetween", "5", "m"),
        "notbetween_b_5": _l("NotBetween", "b", "5"), "eq_op": _l("Equal", ">5"),
        "gt_op": _l("GreaterThan", "=5"),
    }.items()},
    "r_ne_7": ("num", {}, _TEN, _l("NotEqual", "7")),
    "r_notbetween": ("num", {}, _TEN, _l("NotBetween", "6", "8")),
    # dates equal by value; not between over every kind
    "d_eq_time": _mix(None, _l("Equal", "12/9/2026 10:05")),
    "d_eq_serial": _mix(None, _l("Equal", "45413")),
    "d_eq_day": _mix(None, _l("Equal", "12/9/2026")),
    "d14_eq_day": _mix("short date", _l("Equal", "12/9/2026")),
    "d_eq_month": _mix(None, _l("Equal", "1-May-24")),
    "d_eq_words": _mix(None, _l("Equal", "May 1, 2024")),
    "d_ne": _mix(None, _l("NotEqual", "5/1/2024")),
    "o_notbetween": _mix(None, _l("NotBetween", "1/1/2025", "1/1/2027")),
    # the criterion's two places in the file unlike: customFilter's val, then stringValue1
    "v_gt": ("num", {}, {}, F("Name", "captionGreaterThan", "0.3", val="100")),
    "v_eq": ("num", {}, {}, F("Name", "captionEqual", "5", val="1")),
    "v_begins": ("num", {}, {}, F("Name", "captionBeginsWith", "5", val="1*")),
    # filters made by Excel
    **{f"made_{name}": f"made:{name}" for name in (
        "model_pct_eq", "model_pct_gt", "model_pct_between", "model_date_gt", "model_comma_gt",
        "menu_pct_eq", "menu_pct_gt", "menu_pct_between", "menu_date_gt", "menu_date_eq",
        "menu_comma_gt", "menu_5_eq", "menu_comma_eq", "menu_date_ne", "menu_time_eq",
        "menu_true_eq", "menu_7_0_eq", "model_5_eq", "model_date_eq", "model_date_ne",
        "model_true_eq",
    )},
    # a criterion of two numbers and a slash; 15 digits; an order against a text, by the text shown
    "g_eq_5_1": _num(None, _l("Equal", "5/1")),
    "g_eq_10_2": _num(None, _l("Equal", "10/2")),
    "g_eq_100_20": _num(None, _l("Equal", "100/20")),
    "g_gt_12_9": _num(None, _l("GreaterThan", "12/9")),
    "g_gt_5_2024": _num(None, _l("GreaterThan", "5/2024")),
    "g_le_third_15": _num(None, _l("LessThanOrEqual", "0.333333333333333")),
    "g_gt_5x": _num(None, _l("GreaterThan", "5x")),
    "g_lt_5x": _num(None, _l("LessThan", "5x")),
    "pct_gt_5x": _num(_PCT, _l("GreaterThan", "5x")),
    "p_gt_m": _num(_P, _l("GreaterThan", "m")),
    "p_lt_m": _num(_P, _l("LessThan", "m")),
    "r_gt_6x": ("num", {}, _TEN, _l("GreaterThan", "6x")),
    "d_gt_5x": _mix(None, _l("GreaterThan", "5x")),
    "diso_gt_2025x": _mix(_ISO, _l("GreaterThan", "2025x")),
    "t_gt_5x": ("txt", {}, {}, _l("GreaterThan", "5x")),
    "t_gt_paren": ("txt", {}, {}, _l("GreaterThan", "(a")),
    "t_lt_paren": ("txt", {}, {}, _l("LessThan", "(c")),
    "t_between_5x_m": ("txt", {}, {}, _l("Between", "5x", "m")),
    "t_notbetween_5x_m": ("txt", {}, {}, _l("NotBetween", "5x", "m")),
    "t_notbetween_true_m": ("txt", {}, {}, _l("NotBetween", "TRUE", "m")),
    "t_notbetween_m_true": ("txt", {}, {}, _l("NotBetween", "m", "TRUE")),
    "c_gt_5x": ("citem", {"pivot": "General"}, {}, _l("GreaterThan", "5x")),
    # equals as a list of one text (``filters``, ``filter@val``)
    **{f"f_{name}": ("num", {} if code is None else {"all": code}, renamed, _listed(text))
       for name, code, renamed, text in (
           ("fx_round", _FX, {}, "0.12"), ("fx_bare", _FX, {}, "0.5"),
           ("fx_shown", _FX, {}, "0.50"),
           ("pct_shown", _PCT, {}, "50%"), ("pct_bare", _PCT, {}, "0.5"),
           ("th_shown", _TH, {}, "1,234.50"), ("cu_shown", _USD, {}, "$5.00"),
           ("ac_bare", "accounting", {}, "$5.00"), ("ac_spaces", "accounting", {}, " $5.00 "),
           ("pa_bare", "($", {}, "$5.00"), ("pa_space", "($", {}, "$5.00 "),
           ("g_5", None, {}, "5"), ("g_exp", None, {}, "5E0"), ("g_star", None, {}, "5*"),
           ("g_third_9", None, {}, "0.333333333"), ("g_third_15", None, {}, "0.333333333333333"),
           ("r_ten", None, _TEN, "Ten"), ("r_5", None, _TEN, "5"), ("r_7", None, _TEN, "7"),
           ("r_7_00", _TH, _TEN, "7.00"),
       )},
    **{f"f_t_{name}": ("txt", {}, {}, _listed(text)) for name, text in (
        ("7", "7"), ("7_0", "7.0"), ("700", "700%"), ("true", "TRUE"), ("na", "#N/A"), ("a", "A"),
        ("star", "7*"), ("blank", "(blank)"),
    )},
    **{f"f_d_{name}": ("mix", {} if code is None else {"pivot": code}, {}, _listed(text))
       for name, code, text in (
           ("four", None, "5/1/2024"), ("two", None, "5/1/24"), ("time", None, "12/9/2026 10:05"),
           ("time_two", None, "12/9/26 10:05"), ("serial", None, "45413"),
           ("iso", _ISO, "2024-05-01"),
           ("iso_bare", _ISO, "5/1/2024"), ("hour", "h:mm", "10:05"),
           ("day", "short date", "12/9/2026"),
       )},
    # dates beside a calculated item, General
    "c_serial": ("citem", {"pivot": "General"}, {}, _l("BeginsWith", "46")),
    "c_dot": ("citem", {"pivot": "General"}, {}, _l("Contains", ".")),
    "c_eq": ("citem", {"pivot": "General"}, {}, _l("Equal", "12/8/2026")),
    "c_gt": ("citem", {"pivot": "General"}, {}, _l("GreaterThan", "12/8/2026")),
    "c_not": ("citem", {"pivot": "General"}, {}, _l("NotContains", "T")),
}  # fmt: skip


# What Excel makes itself: (how, base, the kind, the texts typed).
_WAIT = {"wait": 1}
_MENU = {"Equal": "E", "NotEqual": "N", "GreaterThan": "G", "Between": "W"}
_MODEL = {
    "Equal": "equals",
    "NotEqual": "does_not_equal",
    "GreaterThan": "is_greater_than",
    "Between": "is_between",
}
MADE: dict[str, tuple[Any, ...]] = {
    "model_pct_eq": ("model", "pct", "Equal", "50%"),
    "model_pct_gt": ("model", "pct", "GreaterThan", "30%"),
    "model_pct_between": ("model", "pct", "Between", "20%", "60%"),
    "model_date_gt": ("model", "mix", "GreaterThan", "1/1/2025"),
    "model_comma_gt": ("model", "num", "GreaterThan", "1,000"),
    "menu_pct_eq": ("menu", "pct", "Equal", "50%"),
    "menu_pct_gt": ("menu", "pct", "GreaterThan", "30%"),
    "menu_pct_between": ("menu", "pct", "Between", "20%", "60%"),
    "menu_date_gt": ("menu", "mix", "GreaterThan", "1/1/2025"),
    "menu_date_eq": ("menu", "mix", "Equal", "5/1/2024"),
    "menu_comma_gt": ("menu", "num", "GreaterThan", "1,000"),
    "menu_5_eq": ("menu", "num", "Equal", "5"),
    "menu_comma_eq": ("menu", "num", "Equal", "1,234.5"),
    "menu_date_ne": ("menu", "mix", "NotEqual", "5/1/2024"),
    "menu_time_eq": ("menu", "mix", "Equal", "12/9/2026 10:05"),
    "menu_true_eq": ("menu", "txt", "Equal", "TRUE"),
    "menu_7_0_eq": ("menu", "txt", "Equal", "7.0"),
    "model_5_eq": ("model", "num", "Equal", "5"),
    "model_date_eq": ("model", "mix", "Equal", "5/1/2024"),
    "model_date_ne": ("model", "mix", "NotEqual", "5/1/2024"),
    "model_true_eq": ("model", "txt", "Equal", "TRUE"),
}


def build(path: Path, base: str) -> None:
    """The source workbook: the base's records on ``Data``, shown as its format; a ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data.append(list(FIELDS))
    for k, value in enumerate(SOURCES[base]):
        data.append([value, 2**k])
        cell = data.cell(k + 2, 1)
        if base == "pct":
            cell.number_format = "0%"
        elif base == "dated":
            cell.number_format = "yyyy-mm-dd"
        elif isinstance(value, dt.datetime):
            cell.number_format = "yyyy-mm-dd hh:mm" if value.hour else "yyyy-mm-dd"
    wb.create_sheet("Pivot")
    wb.save(path)


# The cases in file form -------------------------------------------------------------------------


def _format_id(book: _Book, code: str) -> int:
    """A number format's id in the workbook's styles, added when it is not a built-in one."""
    if code in _BUILTIN:
        return _BUILTIN[code]
    written = code.replace("&", "&amp;").replace('"', "&quot;").replace("<", "&lt;")
    styles = book.get(_STYLES)
    known = re.search(rf'<numFmt numFmtId="(\d+)" formatCode="{re.escape(written)}"/>', styles)
    if known:
        return int(known[1])
    n = 200 + styles.count('<numFmt numFmtId="2')
    one = f'<numFmt numFmtId="{n}" formatCode="{written}"/>'
    if "</numFmts>" in styles:
        book.sub(_STYLES, "</numFmts>", lambda m: one + m[0])
    else:
        book.sub(_STYLES, "<fonts", lambda m: f"<numFmts>{one}</numFmts>{m[0]}")
    book.sub(_STYLES, r'(<numFmts) count="\d+"', r"\1") if 'numFmts count="' in styles else None
    return n


def _field_of(text: str, tag: str, at: int) -> re.Match[str]:
    return list(re.finditer(rf"<{tag}\b[^>]*?(?:/>|>.*?</{tag}>)", text, re.S))[at]


def _set_format(book: _Book, part: str, tag: str, at: int, n: int) -> None:
    text = book.get(part)
    m = _field_of(text, tag, at)
    element = re.sub(r'\s+numFmtId="\d+"', "", m[0], count=1)
    if n or tag == "cacheField":
        element = element.replace(f"<{tag}", f'<{tag} numFmtId="{n}"', 1)
    book.put(part, text[: m.start()] + element + text[m.end() :])


def _source_format(book: _Book, column: str, n: int) -> None:
    """Every record's cell of ``column`` given a style of number format ``n``."""
    styles = book.get(_STYLES)
    m = re.search(r"<cellXfs[^>]*>.*?</cellXfs>", styles, re.S)
    assert m is not None
    index = len(re.findall(r"<xf\b", m[0]))
    xf = f'<xf numFmtId="{n}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
    cells = re.sub(r'(<cellXfs) count="\d+"', rf'\1 count="{index + 1}"', m[0])
    book.put(_STYLES, styles.replace(m[0], cells.replace("</cellXfs>", xf + "</cellXfs>")))

    def cell(c: re.Match[str]) -> str:
        return f'<c r="{c[1]}" s="{index}"' + re.sub(r'\s+s="\d+"', "", c[2])

    book.sub(_DATA, rf'<c r="({column}(?!1")\d+)"([^>]*)', cell, count=0)


def _own_format(book: _Book, code: str) -> None:
    """The row labels formatted on the table itself: a ``format`` with a ``dxf``."""
    n = _format_id(book, code)
    written = code.replace('"', "&quot;")
    dxf = f'<dxf><numFmt numFmtId="{n}" formatCode="{written}"/></dxf>'
    styles = book.get(_STYLES)
    found = re.search(r'<dxfs count="(\d+)"(?:/>|>(.*?)</dxfs>)', styles, re.S)
    assert found is not None
    at = int(found[1])
    dxfs = f'<dxfs count="{at + 1}">{found[2] or ""}{dxf}</dxfs>'
    book.put(_STYLES, styles.replace(found[0], dxfs, 1))
    own = (
        f'<formats count="1"><format dxfId="{at}"><pivotArea dataOnly="0" labelOnly="1" '
        'fieldPosition="0"><references count="1"><reference field="0" count="0"/></references>'
        "</pivotArea></format></formats>"
    )
    book.sub(_TABLE, "<pivotTableStyleInfo", lambda m: own + m[0])


def _rename(book: _Book, names: dict[object, str]) -> None:
    """``n`` on the items of those values."""
    from capture.pivot_slicer_probe import shared_values

    shared = shared_values(book.get(_CACHE), "Item")
    text = book.get(_TABLE)
    m = _field_of(text, "pivotField", 0)
    element = m[0]
    for value, name in names.items():
        x = next(
            k for k, v in enumerate(shared) if v == value and isinstance(v, bool) is (value is True)
        )
        assert f'<item x="{x}"' in element
        element = element.replace(f'<item x="{x}"', f'<item n="{name}" x="{x}"', 1)
    book.put(_TABLE, text[: m.start()] + element + text[m.end() :])


def case_file(case: str, path: Path) -> None:
    """A case's workbook before the refresh."""
    spec = CASES[case]
    if isinstance(spec, str):
        shutil.copyfile(MADE_DIR / f"{spec.removeprefix('made:')}.xlsx", path)
        return
    write(spec, path)


def write(spec: Spec, path: Path) -> None:
    """The workbook of one table changed as ``spec`` says."""
    base, formats, renamed, rule = spec
    citem = base == "citem"
    book = _Book(CITEM_TEMPLATES / "d.xlsx" if citem else TEMPLATES / f"{base}.xlsx")
    at = 1 if citem else 0  # the field's place
    codes = dict.fromkeys(("pivot", "cache", "source"), formats["all"]) if "all" in formats else {}
    codes |= {k: v for k, v in formats.items() if k != "all"}
    if renamed:
        _rename(book, renamed)
    if "pivot" in codes:
        _set_format(book, _TABLE, "pivotField", at, _format_id(book, codes["pivot"]))
    if "cache" in codes:
        _set_format(book, _CACHE, "cacheField", at, _format_id(book, codes["cache"]))
    if "source" in codes:
        _source_format(book, "AB"[at], _format_id(book, codes["source"]))
    if "dxf" in codes:
        _own_format(book, codes["dxf"])
    xml = filter_xml("name", rule, 1).replace('fld="1"', f'fld="{at}"', 1)
    if "listed" in rule[4]:
        listed = f'<filters><filter val="{rule[2]}"/></filters>'
        xml = re.sub(r"<customFilters>.*</customFilters>", listed, xml)
    if "val" in rule[4]:
        xml = re.sub(r'(<customFilter[^>]* val=)"[^"]*"', rf'\1"{rule[4]["val"]}"', xml)
    _add_filters(book, _TABLE, [xml], None)
    book.save(path)


def source_of(case: str) -> dict[str, list[Any]]:
    """The records a case's refresh reads, by field."""
    spec = CASES[case]
    base = MADE[spec.removeprefix("made:")][1] if isinstance(spec, str) else spec[0]
    if base == "citem":
        from capture import pivot_citem_dates_probe as dates

        columns = zip(*dates.RECORDS, strict=True)
        return {f: list(c) for f, c in zip(dates.FIELDS, columns, strict=True)}
    values = SOURCES[base]
    return {"Item": list(values), "Amount": [2**k for k in range(len(values))]}


# The copies read --------------------------------------------------------------------------------


def _formats(copy: Path, at: int) -> list[str]:
    """The pivot field's, the cache field's and the row labels' cells' number formats, as ids
    (a built-in one's) or codes."""
    book = _Book(copy)
    styles = book.get(_STYLES)
    codes = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/>', styles))

    def shown(n: str | None) -> str | None:
        return n if n is None or n not in codes else codes[n].replace("&quot;", '"')

    out = []
    for tag, part in (("pivotField", _TABLE), ("cacheField", _CACHE)):
        head = _field_of(book.get(part), tag, at)[0].split(">")[0]
        n = re.search(r'\snumFmtId="(\d+)"', head)
        out.append(f"{tag}\t{shown(n[1] if n else None)!r}")
    xfs = re.search(r"<cellXfs[^>]*>.*?</cellXfs>", styles, re.S)
    assert xfs is not None
    ids = re.findall(r'<xf numFmtId="(\d+)"', xfs[0])
    cells = re.findall(r'<c r="(A\d+)"([^>]*)', book.get("xl/worksheets/sheet2.xml"))
    styled = {r: re.search(r'\ss="(\d+)"', a) for r, a in cells}
    labels = {r: shown(ids[int(s[1])] if s else "0") for r, s in styled.items()}
    return [*out, f"labels\t{labels!r}"]


def rows(case: str, copy: Path, again: Path) -> list[str]:
    """``pivot_filter``'s rows of a refresh's copy, the formats it holds, and whether the second
    refresh's are the same."""
    at = 1 if CASES[case][0] == "citem" else 0

    def read(path: Path) -> list[str]:
        found = [line.split("\t") for line in _formats(path, at)]
        return filter_rows(case, path) + [f"{case}\tformat\t{w}\t\t{v}" for w, v in found]

    out, second = read(copy), read(again)
    return [*out, f"{case}\tagain\t\t\t{'same' if second == out else second!r}"]


# Excel for Windows --------------------------------------------------------------------------


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each base's table and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for base in only or SOURCES:
            values = SOURCES[base]
            file = f"{base}.xlsx"
            files[file] = Path(tmp) / file
            build(files[file], base)
            steps = [
                {"op": "open"},
                {"op": "pivot_table", "source": f"Data!A1:B{len(values) + 1}",
                 "destination": "Pivot!A3", "name": "PT", "rows": ["Item"],
                 "values": [{"field": "Amount", "function": "sum"}]},
                {"op": "save_as", "name": f"{base}.built.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]  # fmt: skip
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: the bases built", workbooks)
        return _write_job(out / job_id, manifest, files)


def _made_step(case: str) -> dict[str, object]:
    spec = MADE[case]
    how, _, kind, *texts = spec
    if how == "menu":  # the Row Labels cell's menu, Label Filters, the kind's dialog
        keys = [{"chord": ["alt", "down"]}, _WAIT, "L", _WAIT, _MENU[kind], _WAIT, _WAIT, texts[0]]
        if len(texts) > 1:
            keys += [{"key": "tab"}, texts[1]]
        return {"op": "press_keys", "id": case, "sheet": "Pivot", "select": "A3",
                "keys": [*keys, _WAIT, {"key": "enter"}, _WAIT]}  # fmt: skip
    values = {f"value{k}": text for k, text in enumerate(texts, 1)}
    return {"op": "pivot_filter", "id": case, "pivot": "PT", "field": "Item",
            "type": f"caption_{_MODEL[kind]}", **values}  # fmt: skip


def made_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows sets each filter or format of ``MADE`` itself and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    files = {f"{case}.xlsx": TEMPLATES / f"{MADE[case][1]}.xlsx" for case in only or MADE}
    workbooks = [
        {
            "file": f"{case}.xlsx",
            "steps": [
                {"op": "open"},
                _made_step(case),
                {"op": "save_as", "name": f"{case}.made.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ],
        }
        for case in only or MADE
    ]
    manifest = _manifest(job_id, f"probe {NAME}: filters made by Excel", workbooks)
    return _write_job(out / job_id, manifest, files)


def templates(result: Path, names: Sequence[str], end: str, folder: Path) -> None:
    """A job's copies, stripped, into ``folder``."""
    from capture.strip import strip

    folder.mkdir(parents=True, exist_ok=True)
    for name in names:
        copy = result / "artifacts" / f"{name}.{end}.xlsx"
        if copy.exists():
            strip(copy, folder / f"{name}.xlsx")
            print(folder / f"{name}.xlsx")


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
    """``tests/captures/windows/pivot_number_format.tsv`` and its manifest."""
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
        "# generator: capture/pivot_number_format_probe.py",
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
    """Excel for Mac's refreshes of each case: ``pivot_number_format_mac.tsv``."""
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
        "# generator: capture/pivot_number_format_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; the copy",
        "#   opened and refreshed the same way",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_number_format_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refreshes of each case")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the bases")
    basing.add_argument("job", metavar="JOB")
    basing.add_argument("out", type=Path, metavar="OUT")
    basing.add_argument("only", nargs="*", metavar="BASE")
    for name in ("templates", "made_templates"):
        copying = _cli.action(actions, name, "a job's copies, stripped, as the templates")
        copying.add_argument("result", type=Path, metavar="RESULT")
    for name in ("made", "job"):
        jobbing = _cli.action(actions, name, "write the Windows job of the cases")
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
        templates(args.result, list(SOURCES), "built", TEMPLATES)
    elif args.action == "made_templates":
        templates(args.result, list(MADE), "made", MADE_DIR)
    elif args.action == "made":
        print(made_job(args.job, args.out, args.only))
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
