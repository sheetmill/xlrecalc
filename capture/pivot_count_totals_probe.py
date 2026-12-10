"""The grand totals of counts beside other functions, over fields of numbers, texts and blanks.

    uv run python -m capture.pivot_count_totals_probe bases JOB_ID OUT_DIR [BASE...]  # Windows
    uv run python -m capture.pivot_count_totals_probe templates RESULT_DIR  # its copies, stripped
    uv run python -m capture.pivot_count_totals_probe job JOB_ID OUT_DIR [CASE...]  # Windows
    uv run python -m capture.pivot_count_totals_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_count_totals_probe mac                   # drives Excel for Mac

Excel for Windows builds the tables of ``BASES`` (``pivot_table``) over ``RECORDS``; the copies,
stripped, are in ``tests/captures/pivot_count_totals_templates/``. Four fields hold the values: N
numbers alone, T texts alone, M by region and K by product numbers, texts, blanks, or numbers and
texts mixed, so that each pair of them meets in one innermost row; those rows have 2, 3, 6 and 12
records, so that a count tells which of them it took in. A case of ``CASES`` puts other data fields
on a table in file form, with a change of its settings or of its source where it names one. Excel
opens each, refreshes the table and saves a copy (``refresh_pivot``, a step of the job format's
version after the one ``capture/job.py`` cites; Mac: ``capture/pivot_refresh_only.applescript``).
``rows`` reads what ``pivot_options``' does.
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
from capture.pivot_citem_probe import _calculated
from capture.pivot_filter_probe import _TABLE, HEADER
from capture.pivot_options_probe import patch, rows
from capture.pivot_slicer_probe import _Book

NAME = "pivot_count_totals"
TEMPLATES = CAPTURES / "pivot_count_totals_templates"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_DATA = "xl/worksheets/sheet1.xml"
FIELDS = ("Region", "Product", "Year", "N", "T", "M", "K")
KINDS = ("number", "text", "blank", "mixed")
REGIONS = ("Rnum", "Rtext", "Rblank", "Rmix")  # M's kind in each
PRODUCTS = ("Pnum", "Ptext", "Pblank", "Pmix")  # K's
SIZES = (2, 3, 6, 12)  # a product's records in each region


def _of(kind: str, k: int) -> object:
    """The ``k``-th value of an innermost row's field."""
    number = kind == "number" or (kind == "mixed" and k % 2 == 0)
    return float(k + 1) if number else None if kind == "blank" else f"t{k}"


RECORDS: list[tuple[Any, ...]] = [
    (region, product, 2023 + k % 2, float(2 * k + 1), f"x{k}", _of(m, k), _of(p, k))
    for region, m in zip(REGIONS, KINDS, strict=True)
    for product, p, size in zip(PRODUCTS, KINDS, SIZES, strict=True)
    for k in range(size)
]
SOURCE = f"Data!A1:G{len(RECORDS) + 1}"
_VALUES = [{"field": "N", "function": "sum"}, {"field": "T", "function": "count"}]
BASES: dict[str, dict[str, Any]] = {
    "two": {"rows": ["Region", "Product"], "columns": ["Year"], "values": _VALUES},
    "one": {"rows": ["Product"], "columns": ["Year"], "values": _VALUES},
    "nest": {"rows": ["Product"], "columns": ["Region", "Year"], "values": _VALUES},
    "flat": {"rows": ["Region", "Product"], "values": _VALUES},
    "wide": {"columns": ["Region"], "values": _VALUES},
    "single": {"rows": ["Region", "Product"], "columns": ["Year"], "values": _VALUES[:1]},
    "bare": {"rows": ["Region", "Product"], "values": _VALUES[:1]},
}
# a case: its table, its data fields (function, field) and the changes: ``pivot_options``', an item
# hidden or collapsed, a filter by value, or the source's values of a field replaced (``source``)
Data = tuple[tuple[str, str], ...]
Change = tuple[Any, ...]


def _data(text: str) -> Data:
    """``"sum M, count K"`` as pairs."""
    return tuple((f, n) for f, n in (x.split() for x in text.split(", ")))


CASES: dict[str, tuple[str, Data, tuple[Change, ...]]] = {
    name: (base, _data(data), changes)
    for name, base, data, *changes in [
        ("sum_n_count_t", "two", "sum N, count T"),
        ("count_t_sum_n", "two", "count T, sum N"),
        ("sum_n_count_m", "two", "sum N, count M"),
        ("sum_m_count_n", "two", "sum M, count N"),
        ("sum_m_count_t", "two", "sum M, count T"),
        ("sum_m_count_k", "two", "sum M, count K"),
        ("sum_k_count_m", "two", "sum K, count M"),
        ("sum_m_count_m", "two", "sum M, count M"),
        ("sum_t_count_n", "two", "sum T, count N"),
        ("sum_t_count_t", "two", "sum T, count T"),
        ("max_m_count_k", "two", "max M, count K"),
        ("min_k_count_n", "two", "min K, count N"),
        ("average_m_count_k", "two", "average M, count K"),
        ("product_m_count_k", "two", "product M, count K"),
        ("stdev_m_count_k", "two", "stdDev M, count K"),
        ("sum_m_numbers_k", "two", "sum M, countNums K"),
        ("sum_n_numbers_t", "two", "sum N, countNums T"),
        ("sum_m_numbers_n", "two", "sum M, countNums N"),
        ("sum_m_sum_k_count_n", "two", "sum M, sum K, count N"),
        ("sum_m_max_k_count_t", "two", "sum M, max K, count T"),
        ("sum_n_sum_m_count_k", "two", "sum N, sum M, count K"),
        ("count_m_count_k_sum_n", "two", "count M, count K, sum N"),
        ("count_m_count_k_sum_t", "two", "count M, count K, sum T"),
        ("count_m_sum_m_count_k", "two", "count M, sum M, count K"),
        ("count_n_numbers_k_max_m", "two", "count N, countNums K, max M"),
        ("count_m_count_k", "two", "count M, count K"),
        ("count_m_numbers_k", "two", "count M, countNums K"),
        ("sum_m_max_k", "two", "sum M, max K"),
        ("sum_n_count_region", "two", "sum N, count Region"),
        ("sum_n_count_product", "two", "sum N, count Product"),
        ("sum_n_count_year", "two", "sum N, count Year"),
        ("sum_m_count_region", "two", "sum M, count Region"),
        ("sum_m_count_product", "two", "sum M, count Product"),
        ("sum_m_count_year", "two", "sum M, count Year"),
        ("calc_m_count_k", "two", "sum C, count K", ("calculated", "M*2")),
        ("calc_n_count_t", "two", "sum C, count T", ("calculated", "N*2")),
        ("calc_m_count_k_sum_m", "two", "sum C, count K, sum M", ("calculated", "M*2")),
        ("calc_k_count_n_sum_m", "two", "sum C, count N, sum M", ("calculated", "K*2")),
        ("collapsed", "two", "sum M, count N", ("collapsed", "Region", 1)),
        ("collapsed_mixed", "two", "sum K, count N", ("collapsed", "Region", 0)),
        ("hidden", "two", "sum K, count N", ("hidden", "Product", 0)),
        ("by_function", "two", "sum M, count N", ("subtotals", "Region", ["sum", "countA"])),
        ("shown", "two", "sum M, count N", ("show", 1, "percentOfTotal", None, None)),
        ("sorted", "two", "sum M, count N", ("sort", "Region", "descending", 1, None)),
        ("sorted_inner", "two", "sum K, count N", ("sort", "Product", "descending", 1, None)),
        ("filtered", "two", "sum M, count N", ("filter", "Region", 1, 1)),
        ("filtered_inner", "two", "sum K, count N", ("filter", "Product", 1, 1)),
        ("on_rows", "two", "sum M, count N", ("values_at", "rows", 2)),
        ("on_rows_first", "two", "sum M, count N", ("values_at", "rows", 0)),
        ("values_outside", "two", "sum M, count N", ("values_at", "columns", 0)),
        ("errors_m", "two", "sum M, count N", ("source", "M", "Rtext", "#N/A")),
        ("errors_k", "two", "sum M, count K", ("source", "K", "Ptext", "#N/A")),
        ("errors_numbers", "two", "sum M, countNums K", ("source", "K", "Ptext", "#N/A")),
        ("logical_m", "two", "sum M, count N", ("source", "M", "Rtext", True)),
        ("logical_t", "two", "sum N, count T", ("source", "T", None, True)),
        ("dates_m", "two", "sum M, count T", ("source", "M", "Rtext", dt.datetime(2024, 5, 6))),
        ("zero_m", "two", "sum M, count T", ("source", "M", "Rtext", 0.0)),
        ("one_sum_m_count_k", "one", "sum M, count K"),
        ("one_sum_k_count_m", "one", "sum K, count M"),
        ("one_sum_n_count_t", "one", "sum N, count T"),
        ("one_sum_t_count_n", "one", "sum T, count N"),
        ("nest_sum_k_count_n", "nest", "sum K, count N"),
        ("nest_sum_n_count_t", "nest", "sum N, count T"),
        ("nest_sum_m_count_k", "nest", "sum M, count K"),
        ("flat_sum_m_count_k", "flat", "sum M, count K"),
        ("flat_sum_n_count_t", "flat", "sum N, count T"),
        ("flat_sum_t_count_n", "flat", "sum T, count N"),
        ("wide_sum_m_count_n", "wide", "sum M, count N"),
        ("wide_sum_t_count_n", "wide", "sum T, count N"),
        ("sum_m", "single", "sum M"),
        ("average_m", "single", "average M"),
        ("max_m", "single", "max M"),
        ("min_m", "single", "min M"),
        ("product_m", "single", "product M"),
        ("max_n_count_t", "two", "max N, count T"),
        ("min_n_count_m", "two", "min N, count M"),
        ("product_n_count_m", "two", "product N, count M"),
        ("max_n_sum_m", "two", "max N, sum M"),
        ("max_n_average_m", "two", "max N, average M"),
        ("max_n_stdev_m", "two", "max N, stdDev M"),
        ("max_n_numbers_m", "two", "max N, countNums M"),
        ("max_n_count_region", "two", "max N, count Region"),
        ("max_n_count_year", "two", "max N, count Year"),
        ("region_max", "two", "sum N, count M", ("subtotals", "Region", ["max"])),
        ("region_product", "two", "sum N, count M", ("subtotals", "Region", ["product"])),
        ("region_average", "two", "sum N, count M", ("subtotals", "Region", ["avg"])),
        ("region_deviation", "two", "sum N, count M", ("subtotals", "Region", ["stdDev"])),
        ("region_count_min", "two", "sum N, count M", ("subtotals", "Region", ["countA", "min"])),
        ("product_min", "two", "sum N, count M", ("subtotals", "Product", ["min"])),
        ("year_max", "two", "sum N, count M", ("subtotals", "Year", ["max"])),
        ("region_max_alone", "single", "count M", ("subtotals", "Region", ["max"])),
        ("calc_max_count_t", "two", "max C, count T", ("calculated", "N*2")),
        ("calc_sum_max_n_count_m", "two", "sum C, max N, count M", ("calculated", "K*2")),
        ("max_collapsed", "two", "max N, count K", ("collapsed", "Region", 0)),
        ("max_collapsed_text", "two", "max N, count M", ("collapsed", "Region", 3)),
        ("max_hidden", "two", "max N, count K", ("hidden", "Product", 0)),
        ("max_shown", "two", "max N, count M", ("show", 1, "percentOfTotal", None, None)),
        ("max_shown_row", "two", "max N, count K", ("show", 1, "percentOfRow", None, None)),
        (
            "max_shown_parent",
            "two",
            "max N, count K",
            ("show", 1, "percentOfParentRow", None, None),
        ),
        ("max_sorted", "two", "max N, count M", ("sort", "Region", "descending", 1, None)),
        ("max_sorted_inner", "two", "max N, count K", ("sort", "Product", "descending", 1, None)),
        ("max_sorted_k", "two", "max N, count K", ("sort", "Region", "ascending", 1, None)),
        ("max_filtered", "two", "max N, count M", ("filter", "Region", 1, 1)),
        ("max_filtered_inner", "two", "max N, count K", ("filter", "Product", 1, 2)),
        ("max_filtered_outer", "two", "max N, count K", ("filter", "Region", 1, 15)),
        ("max_on_rows", "two", "max N, count M", ("values_at", "rows", 2)),
        ("max_on_rows_first", "two", "max N, count K", ("values_at", "rows", 0)),
        ("max_values_outside", "two", "max N, count K", ("values_at", "columns", 0)),
        ("max_errors_m", "two", "max N, count M", ("source", "M", "Rtext", "#N/A")),
        ("max_errors_k", "two", "max N, count K", ("source", "K", "Ptext", "#N/A")),
        ("max_logical_m", "two", "max N, count M", ("source", "M", "Rtext", True)),
        ("max_dates_m", "two", "max N, count M", ("source", "M", "Rtext", dt.datetime(2024, 5, 6))),
        ("max_zero_m", "two", "max N, count M", ("source", "M", "Rtext", 0.0)),
        ("one_max_n_count_k", "one", "max N, count K"),
        ("one_max_n_count_t", "one", "max N, count T"),
        ("nest_max_n_count_k", "nest", "max N, count K"),
        ("nest_max_n_count_m", "nest", "max N, count M"),
        ("nest_max_n_count_t", "nest", "max N, count T"),
        ("flat_max_n_count_k", "flat", "max N, count K"),
        ("bare_max_m", "bare", "max M"),
        ("wide_max_n_count_m", "wide", "max N, count M"),
        ("errors_beside_average", "two", "average N, count K", ("source", "K", "Ptext", "#N/A")),
        ("errors_beside_stddev", "two", "stdDev N, count K", ("source", "K", "Ptext", "#N/A")),
        ("errors_beside_min", "two", "min N, count K", ("source", "K", "Ptext", "#N/A")),
        ("errors_beside_product", "two", "product N, count K", ("source", "K", "Ptext", "#N/A")),
        (
            "errors_beside_countnums",
            "two",
            "countNums N, count K",
            ("source", "K", "Ptext", "#N/A"),
        ),
        ("errors_beside_count", "two", "count N, count K", ("source", "K", "Ptext", "#N/A")),
        ("errors_count_alone", "single", "count K", ("source", "K", "Ptext", "#N/A")),
        (
            "errors_beside_calc",
            "two",
            "sum C, count K",
            ("calculated", "N*2"),
            ("source", "K", "Ptext", "#N/A"),
        ),
        ("errors_numbers_max", "two", "max N, countNums K", ("source", "K", "Ptext", "#N/A")),
        ("calc_min_count_t", "two", "min C, count T", ("calculated", "N*2")),
        ("calc_product_count_t", "two", "product C, count T", ("calculated", "N*2")),
        ("calc_average_count_t", "two", "average C, count T", ("calculated", "N*2")),
        ("filter_less", "two", "max N, count M", ("filter", "Region", 1, 5, "LessThan")),
        ("filter_equal", "two", "max N, count M", ("filter", "Region", 1, 0, "Equal")),
        ("filter_not_equal", "two", "max N, count M", ("filter", "Region", 1, 23, "NotEqual")),
        ("filter_not_zero", "two", "max N, count M", ("filter", "Region", 1, 0, "NotEqual")),
        ("filter_least", "two", "max N, count M", ("filter", "Region", 1, 0, "GreaterThanOrEqual")),
        ("filter_blank_less", "two", "sum M, count N", ("filter", "Region", 0, 5, "LessThan")),
        ("filter_blank_equal", "two", "sum M, count N", ("filter", "Region", 0, 0, "Equal")),
        ("filter_inner_less", "two", "max N, count K", ("filter", "Product", 1, 3, "LessThan")),
        ("filter_year_less", "two", "sum M, count K", ("filter", "Year", 0, 60, "LessThan")),
        ("top_3", "two", "max N, count M", ("top", "Region", 1, 3, True)),
        ("bottom_1", "two", "max N, count M", ("top", "Region", 1, 1, False)),
        ("bottom_3", "two", "max N, count M", ("top", "Region", 1, 3, False)),
        ("nest_product_n_count_t", "nest", "product N, count T"),
        ("flat_product_n_count_t", "flat", "product N, count T"),
        ("item_min_m", "two", "min M, count K", ("item", "Product", "Pnew", "Pnum+Pmix")),
        ("item_product_m", "two", "product M, count K", ("item", "Product", "Pnew", "Pnum+Pmix")),
        ("item_sum_m", "two", "sum M, count T", ("item", "Product", "Pnew", "Pnum+Pmix")),
        ("item_max_region", "two", "max N, count M", ("item", "Region", "Rnew", "Rmix+Rtext")),
    ]
}


def fields_of(case: str) -> tuple[str, ...]:
    """The cache's fields, a calculated one (``C``) last."""
    return (*FIELDS, "C") if any(c[0] == "calculated" for c in CASES[case][2]) else FIELDS


def records(case: str) -> list[tuple[Any, ...]]:
    """The records a case's refresh reads (an error as its text)."""
    out = [list(r) for r in RECORDS]
    for _, name, where, value in (c for c in CASES[case][2] if c[0] == "source"):
        at = FIELDS.index(name)
        for record in out:
            if where is None or where in record[:2]:
                record[at] = value
    return [tuple(r) for r in out]


def build(path: Path) -> None:
    """The source workbook: ``RECORDS`` on ``Data``, an empty ``Pivot``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    for record in (FIELDS, *RECORDS):
        data.append(list(record))
    wb.create_sheet("Pivot")
    wb.save(path)


def _cell(ref: str, value: object) -> str:
    if isinstance(value, bool):
        return f'<c r="{ref}" t="b"><v>{int(value)}</v></c>'
    if isinstance(value, dt.datetime):  # a style of dates: ``case_file`` adds it last
        return f'<c r="{ref}" s="DATE"><v>{(value - dt.datetime(1899, 12, 30)).days}</v></c>'
    if isinstance(value, str):
        return f'<c r="{ref}" t="e"><v>{value}</v></c>'
    return f'<c r="{ref}"><v>{value!r}</v></c>'


def _field(book: _Book, name: str, edit: Any) -> None:
    text = book.get(_TABLE)
    found = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text, re.S))
    m = found[FIELDS.index(name)]
    element = edit(m[0])
    assert element != m[0]
    book.put(_TABLE, text[: m.start()] + element + text[m.end() :])


def _put_data(book: _Book, data: Data, names: tuple[str, ...]) -> None:
    """The table's data fields replaced, its column lines one until the refresh lays them out."""
    for name in FIELDS:
        shown = any(n == name for _, n in data)
        text = book.get(_TABLE)
        found = list(re.finditer(r"<pivotField\b[^>]*>", text))
        m = found[FIELDS.index(name)]
        head = m[0].replace(' dataField="1"', "")
        if shown:
            head = head.replace("<pivotField", '<pivotField dataField="1"', 1)
        book.put(_TABLE, text[: m.start()] + head + text[m.end() :])
    fields = "".join(
        f'<dataField name="{f} of {n} {k}" fld="{names.index(n)}"'
        + ("" if f == "sum" else f' subtotal="{f}"')
        + ' baseField="0" baseItem="0"/>'
        for k, (f, n) in enumerate(data)
    )
    count = f'<dataFields count="{len(data)}">'
    book.sub(_TABLE, r"<dataFields\b.*?</dataFields>", f"{count}{fields}</dataFields>")
    book.sub(_TABLE, r"<colItems\b.*?</colItems>", '<colItems count="1"><i/></colItems>')


def _change(book: _Book, case: str, change: Change) -> None:
    kind, *args = change
    if kind == "calculated":
        added = f'<cacheField name="C" numFmtId="0" formula="{args[0]}" databaseField="0"/>'
        book.sub(_CACHE, r'<cacheFields count="7">(.*?)</cacheFields>',
                 rf'<cacheFields count="8">\1{added}</cacheFields>')  # fmt: skip
        field = '<pivotField dataField="1" dragToRow="0" dragToCol="0" dragToPage="0" showAll="0"/>'
        book.sub(_TABLE, r'<pivotFields count="7">(.*?)</pivotFields>',
                 rf'<pivotFields count="8">\1{field}</pivotFields>')  # fmt: skip
    elif kind in ("hidden", "collapsed"):  # args: the field, the item's place
        flag = 'h="1"' if kind == "hidden" else 'sd="0"'

        def edit(e: str) -> str:
            items = list(re.finditer(r"<item x=", e))
            at = items[args[1]].start()
            return f"{e[:at]}<item {flag} {e[at + 6 :]}"

        _field(book, args[0], edit)
    elif kind == "filter":  # the field's items whose total of a data field is over a value
        name, d, value, kind = (*args, "GreaterThan")[:4]
        operator = "" if kind == "Equal" else f' operator="{kind[0].lower()}{kind[1:]}"'
        _field(book, name, lambda e: e.replace("<pivotField", '<pivotField measureFilter="1"', 1))
        test = f'<customFilter{operator} val="{value}"/>'
        book.sub(
            _TABLE,
            r"(<pivotTableStyleInfo [^>]*/>)",
            rf'\1<filters count="1"><filter fld="{FIELDS.index(name)}" type="value{kind}" '
            rf'evalOrder="-1" id="1" iMeasureFld="{d}"><autoFilter ref="A1"><filterColumn '
            rf'colId="0"><customFilters>{test}</customFilters></filterColumn></autoFilter>'
            r"</filter></filters>",
        )
    elif kind == "top":  # the field's items with the largest or smallest totals of a data field
        name, d, value, largest = args
        side = "" if largest else ' top="0"'
        _field(book, name, lambda e: e.replace("<pivotField", '<pivotField measureFilter="1"', 1))
        book.sub(
            _TABLE,
            r"(<pivotTableStyleInfo [^>]*/>)",
            rf'\1<filters count="1"><filter fld="{FIELDS.index(name)}" type="count" '
            rf'evalOrder="-1" id="1" iMeasureFld="{d}"><autoFilter ref="A1"><filterColumn '
            rf'colId="0"><top10{side} val="{value}" filterVal="{value}"/></filterColumn>'
            r"</autoFilter></filter></filters>",
        )
    elif kind == "item":
        cache, table = _calculated(book.get(_CACHE), book.get(_TABLE), [tuple(args)], FIELDS)
        book.put(_CACHE, cache)
        book.put(_TABLE, table)
    elif kind == "source":
        at = FIELDS.index(args[0])
        column = "ABCDEFG"[at]
        for r, (old, new) in enumerate(zip(RECORDS, records(case), strict=True), 2):
            if old[at] != new[at] or type(old[at]) is not type(new[at]):
                cell = _cell(f"{column}{r}", new[at])
                if old[at] is None:
                    book.sub(_DATA, rf'(<row r="{r}"[^>]*>.*?)(</row>)', rf"\1{cell}\2")
                else:
                    book.sub(_DATA, rf'<c r="{column}{r}"[^>]*>.*?</c>', cell)
        if 's="DATE"' in book.get(_DATA):
            styles = book.get("xl/styles.xml")
            m = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', styles, re.S)
            assert m is not None
            style = '<xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" '
            style += 'applyNumberFormat="1"/>'
            new_xfs = f'<cellXfs count="{int(m[1]) + 1}">{m[2]}{style}</cellXfs>'
            book.put("xl/styles.xml", styles[: m.start()] + new_xfs + styles[m.end() :])
            book.put(_DATA, book.get(_DATA).replace('s="DATE"', f's="{m[1]}"'))
    else:
        book.put(_TABLE, patch(book.get(_TABLE), [change], fields_of(case)))


def case_file(case: str, path: Path) -> None:
    """A case's workbook before the refresh."""
    base, data, changes = CASES[case]
    book = _Book(TEMPLATES / f"{base}.xlsx")
    for change in sorted(changes, key=lambda c: c[0] != "calculated"):
        if change[0] == "calculated":
            _change(book, case, change)
    _put_data(book, data, fields_of(case))
    for change in changes:
        if change[0] != "calculated":
            _change(book, case, change)
    book.save(path)


# Excel for Windows --------------------------------------------------------------------------


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each table and saves a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for base in only or BASES:
            file = f"{base}.xlsx"
            files[file] = Path(tmp) / file
            build(files[file])
            steps = [
                {"op": "open"},
                {"op": "pivot_table", "source": SOURCE, "destination": "Pivot!A3", "name": "PT",
                 **BASES[base]},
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
    """Each case's workbook opened, its table refreshed, a copy saved."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files, workbooks = {}, []
        for case in only or CASES:
            file = f"{case}.xlsx"
            files[file] = Path(tmp) / file
            case_file(case, files[file])
            steps = [
                {"op": "open"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": file, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each case refreshed", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_count_totals.tsv`` and its manifest."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    body = [r for case in CASES for r in rows(case, result / "artifacts" / f"{case}.saved.xlsx")]
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_count_totals_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy",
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
    """Excel for Mac's refresh of each case: ``pivot_count_totals_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        source, copy = (CONTAINER / f"xlrecalc_pc_{case}{end}.xlsx" for end in ("", "_saved"))
        for p in (source, copy):
            p.unlink(missing_ok=True)
        case_file(case, source)
        got = osascript(str(script), str(source), str(copy))
        if not got.startswith("ok"):
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += rows(case, copy)
        for p in (source, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_count_totals_probe.py (mac),",
        "#   capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_count_totals_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of each case")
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
