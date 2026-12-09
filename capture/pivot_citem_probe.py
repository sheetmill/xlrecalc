"""Calculated items: pivot tables refreshed with items a formula over other items computes.

    uv run python -m capture.pivot_citem_probe made JOB_ID OUT_DIR       # Windows: Excel-made
    uv run python -m capture.pivot_citem_probe made_templates RESULT_DIR  # their copies, stripped
    uv run python -m capture.pivot_citem_probe job JOB_ID OUT_DIR [CASE...]  # Windows: cases
    uv run python -m capture.pivot_citem_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_citem_probe mac                        # drives Excel for Mac

The templates are ``capture/pivot_calc_probe.py``'s, built by Excel for Windows over its 12
records (Sum of Qty: ``r``, rows Region; ``ri``, rows Region and Item; ``rc``, rows Region and
columns Item; ``rp``, Item a page field). Each case of ``CASES`` writes calculated items into one in
Excel's own form (``case_file``: the field's shared item ``f="1"`` last, a ``calculatedItem`` with
its formula and a ``pivotArea`` naming that shared item after the cache's fields, the pivot field's
``<item f="1">`` before its default item), in the order the case lists them, which is the order of
``calculatedItems``; and optionally changes the table (data fields added or replacing Sum of Qty,
an item hidden, the page item, a field sorted descending) or the source (a cell edited, a text
renamed). Excel opens each, refreshes its pivot table (Windows: the job format's
``refresh_pivot``, a field of its version after the one ``capture/job.py`` cites; Mac:
``capture/pivot_refresh_only.applescript``) and saves a copy, from which ``rows`` reads every cell
of ``Pivot``, each field's items, the data fields, the lines and each calculated item's formula.
Cases in ``REFUSED`` are ones Excel refuses to refresh: their row records the refusal (Windows: the
refresh step's error; Mac: its error).

The cases of ``MADE`` are workbooks Excel for Windows makes itself (the ``made`` job, through the
job format's ``press_keys``): calculated items added through the Insert Calculated Item dialog in
either order, the Calculated Item Solve Order dialog's Move Up, and two Region items grouped
(Alt+Shift+Right) before or after a calculated item is added. Their copies, stripped, are in
``tests/captures/pivot_citem_made/``; a case ``made:<name>`` refreshes one as it is.
"""

from __future__ import annotations

import datetime as dt
import hashlib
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
from xml.sax.saxutils import escape

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_calc_probe import FIELDS, RECORDS, TEMPLATES

NAME = "pivot_citem"
HEADER = "# columns: case, kind, where, attributes or type, value (Python repr)"
_CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
_TABLE = "xl/pivotTables/pivotTable1.xml"
_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}

EW = ("Region", "EW", "Region[East]+Region[West]")
EM = ("Region", "EM", "Region[East]*Region[West]")
D_AB = ("Item", "D", "Item[A]-Item[B]")
# A case: (base, calculated items [(field, item, formula)] in calculatedItems order, changes).
# Changes: ("data", [(name, field, file function or None, attributes)]) data fields added;
# ("only", (name, field, function)) the data field replacing Sum of Qty; ("hide", field, value);
# ("page", k) the page field's item; ("descending", field); ("qty", record, value) a Qty of the
# source edited; ("rename", old, new) a Region text of the source renamed; ("off_axis", field,
# values) the field taken off the rows, its items in that order; ("item", record, value) a
# record's Item rewritten; ("show", form, base field, base item) Sum of Qty shown as another
# value (the file's names); ("sort_values", field, direction) the field sorted by Sum of Qty;
# ("values_rows",) the values field on the rows, last; ("collapse", field, value) an item's
# ``sd="0"``; ("calc_field", name, formula, data field name) a calculated field and a data field
# summing it; ("subtotals_fn",) Region's subtotals by sum, count and max (base ri);
# ("show_all", field) its "Show items with no data" on (``showAll="0"`` removed).
CASES: dict[str, tuple[str, list[tuple[str, str, str]], list[tuple[Any, ...]]]] = {
    "u_rc": ("rc", [("Region", "EW", "=East+West")], []),
    "u_rci": ("rc", [("Item", "D", "=A-B")], []),
    "u_q": ("r", [("Region", "Q2", "='North'*2")], []),
    "u_p1": ("r", [("Region", "P1", "=Region[1]*2")], []),
    "u_pm": ("r", [("Region", "PM", "=Region[-1]*2")], []),
    "u_ops": ("r", [("Region", "N", "=East*2+North/2-West")], []),
    "a_fn": (
        "r",
        [EW, EM],
        [
            (
                "data",
                [
                    ("Sum of Price", "Price", None, ""),
                    ("Count of Qty", "Qty", "count", ""),
                    ("Max of Qty", "Qty", "max", ""),
                ],
            )
        ],
    ),
    "a_corner": ("rc", [EW, ("Item", "D", "Item[A]*Item[B]")], []),
    "a_corner2": ("rc", [("Item", "D", "Item[A]*Item[B]"), EW], []),
    "a_chain": (
        "r",
        [
            EW,
            ("Region", "EW2", "EW*2"),
            ("Region", "N0", "Region[North]/(Region[East]-Region[East])"),
        ],
        [],
    ),
    "a_hide": ("r", [EW], [("hide", "Region", "East")]),
    "a_page": ("rp", [EW], [("page", 0)]),
    "a_ri": ("ri", [D_AB], []),
    "a_show": (
        "r",
        [EW, EM],
        [("data", [("Pct of Qty", "Qty", None, 'showDataAs="percentOfTotal"')])],
    ),
    "a_qnorm": ("r", [("Region", "EW", "East + 'West'")], []),
    "a_pos": ("r", [("Region", "PP", "Region[+1]"), ("Region", "PM2", "Region[-2]")], []),
    "a_edit": ("r", [EW], [("qty", 0, 40)]),
    "a_ren": ("r", [EW], [("rename", "East", "Eastern")]),
    "a_axpage": ("rp", [D_AB], []),
    "a_avg": ("r", [EW], [("data", [("Average of Qty", "Qty", "average", "")])]),
    "b_fn": (
        "r",
        [EW, EM],
        [
            (
                "data",
                [("Count of Price", "Price", "count", ""), ("Max of Sales", "Sales", "max", "")],
            )
        ],
    ),
    "b_show": (
        "r",
        [EW, EM],
        [("data", [("Pct of Sales", "Sales", None, 'showDataAs="percentOfTotal"')])],
    ),
    "b_rc": ("rc", [EM], []),
    "b_ri2": ("ri", [EW, D_AB], []),
    "b_hidecalc": ("r", [EW, EM], [("hide", "Region", "EM")]),
    "b_hideW": ("r", [EW], [("hide", "Region", "West")]),
    "b_sort": ("r", [EW], [("descending", "Region")]),
    "b_ren2": ("r", [EW], [("rename", "West", "Westward")]),
    "b_fx": (
        "r",
        [
            ("Region", "N2", "ROUND(Region[North]/7,2)"),
            ("Region", "IFX", "IF(Region[East]>Region[West],1,2)"),
            ("Region", "MX", "MAX(Region[East],Region[West])"),
        ],
        [],
    ),
    "b_err": ("r", [EW], [("data", [("Sum of QtyE", "QtyE", None, "")])]),
    "b_avg": ("r", [EW], [("only", ("Average of Qty", "Qty", "average"))]),
    "b_cnt": ("r", [EW, EM], [("only", ("Count of Qty", "Qty", "count"))]),
    "z_offaxis": ("ri", [], [("off_axis", "Item", ["B", "A"]), ("item", 0, "C")]),
    "s_row": ("rc", [EW], [("show", "percentOfRow", None, 0)]),
    "s_col": ("rc", [EW], [("show", "percentOfCol", None, 0)]),
    "s_item": ("r", [EW], [("show", "percent", "Region", 0)]),
    "s_diff": ("r", [EW], [("show", "difference", "Region", 0)]),
    "s_run": ("r", [EW], [("show", "runTotal", "Region", 0)]),
    "s_rank": ("r", [EW, EM], [("show", "rankDescending", "Region", 0)]),
    "s_parent": ("ri", [D_AB], [("show", "percentOfParentRow", None, 0)]),
    "s_index": ("rc", [EW], [("show", "index", None, 0)]),
    "v_sort": ("r", [EW, EM], [("sort_values", "Region", "descending")]),
    "v_sort_rc": ("rc", [EW], [("sort_values", "Region", "ascending")]),
    "v_rows": ("r", [EW], [("data", [("Sum of Sales", "Sales", None, "")]), ("values_rows",)]),
    "c_outer": ("ri", [EW], [("collapse", "Region", "East")]),
    "c_calc": ("ri", [EW, D_AB], [("collapse", "Region", "EW")]),
    # Min, Product and Count Numbers data fields; positions off the list; subtotals by function
    "c_min": ("r", [EW, EM], [("only", ("Min of Qty", "Qty", "min"))]),
    "c_prod": ("r", [EW, EM], [("only", ("Product of Qty", "Qty", "product"))]),
    "c_cnum": ("r", [EW, EM], [("data", [("CountNums of QtyT", "QtyT", "countNums", "")])]),
    "c_off_plus": ("r", [("Region", "PX", "Region[+5]")], []),
    "c_off_abs": ("r", [("Region", "PA", "Region[10]")], []),
    "c_off_minus": ("r", [("Region", "PN", "Region[-9]")], []),
    "c_subfn": ("ri", [D_AB], [("subtotals_fn",)]),
    # calculated fields beside calculated items
    "c_cf": ("r", [EW], [("calc_field", "Rev", "Qty*Price", "Sum of Rev")]),
    "c_cf_em": ("r", [EM], [("calc_field", "Tot", "Qty+Price", "Sum of Tot")]),
    "c_cf_rc": ("rc", [EW], [("calc_field", "Rev", "Qty*Price", "Sum of Rev")]),
    # made by Excel (MADE), refreshed as they are
    "u_order1": ("made:u_order1", [], []),
    "u_order2": ("made:u_order2", [], []),
    "u_so1": ("made:u_so1", [], []),
    "u_so2": ("made:u_so2", [], []),
    "u_grp_after": ("made:u_grp_after", [], []),
    "u_grp_before": ("made:u_grp_before", [], []),
    # "Show items with no data" on Item, a record's Item rewritten so that some regions lack it
    "n_show_all": ("ri", [D_AB], [("item", 0, "C"), ("show_all", "Item")]),
    "n_show_all_ew": ("ri", [EW], [("item", 0, "C"), ("show_all", "Item")]),
}
REFUSED = frozenset({"a_fn", "a_show", "a_avg", "a_axpage", "b_avg", "c_subfn"})
"""Cases Excel refuses to refresh: an Average data field, two data fields on one source field,
the field with calculated items on the page axis, subtotals by function ("Calculated items do not
work with custom subtotals")."""

MADE_DIR = CAPTURES / "pivot_citem_made"
_SEARCH = [{"chord": ["alt", "q"]}, {"wait": 2}, "Calculated Item", {"wait": 4}]
_GROUP = [{"chord": ["alt", "shift", "right"]}, {"wait": 3}, {"key": "enter"}, {"wait": 2}]
_SOLVE = [
    {"chord": ["alt", "q"]}, {"wait": 2}, "Solve Order", {"wait": 4}, {"key": "down"},
    {"key": "enter"}, {"wait": 3}, {"key": "down"}, {"wait": 1}, {"key": "tab"}, {"wait": 1},
    {"key": "space"}, {"wait": 2}, {"key": "escape"}, {"wait": 2},
]  # fmt: skip
"""The Calculated Item Solve Order dialog: the second formula selected, Move Up, closed."""


def _insert(cell: str, name: str, formula: str) -> dict[str, object]:
    """The Insert Calculated Item dialog from a cell of the field: the name and formula, Add, OK."""
    keys = [*_SEARCH, {"key": "down"}, {"key": "down"}, {"key": "enter"}, {"wait": 3}, name,
            {"key": "tab"}, formula, {"wait": 1}, {"key": "enter"}, {"wait": 2},
            {"key": "enter"}, {"wait": 3}]  # fmt: skip
    return {"op": "press_keys", "sheet": "Pivot", "select": cell, "keys": keys}


def _keys(cell: str, keys: list[Any]) -> dict[str, object]:
    return {"op": "press_keys", "sheet": "Pivot", "select": cell, "keys": keys}


_REFRESH: dict[str, object] = {"op": "refresh_pivot", "pivot": "PT", "how": "table"}
_EW_UI, _D_UI = ("A5", "EW", "=East+West"), ("B4", "D", "=A*B")
# A made case: (template base, calculated items written first, the steps Excel takes).
MADE: dict[str, tuple[str, list[tuple[str, str, str]], list[dict[str, object]]]] = {
    "u_order1": ("rc", [], [_insert(*_EW_UI), _insert(*_D_UI)]),
    "u_order2": ("rc", [], [_insert(*_D_UI), _insert(*_EW_UI)]),
    "u_so1": ("rc", [], [_insert(*_EW_UI), _insert(*_D_UI), _REFRESH, _keys("A5", _SOLVE)]),
    "u_so2": ("rc", [], [_insert(*_D_UI), _insert(*_EW_UI), _REFRESH, _keys("A5", _SOLVE)]),
    "u_grp_after": ("r", [EW], [_REFRESH, _keys("A4:A5", _GROUP)]),
    "u_grp_before": ("r", [], [_keys("A4:A5", _GROUP), _insert("A5", "EW", "=East+West")]),
}


def source(case: str) -> dict[str, list[object]]:
    """The source a case's refresh reads, by header: ``RECORDS`` with its edits."""
    columns = [list(c) for c in zip(*RECORDS, strict=True)]
    for change in CASES[case][2]:
        if change[0] == "qty":
            columns[FIELDS.index("Qty")][change[1]] = change[2]
        elif change[0] == "item":
            columns[FIELDS.index("Item")][change[1]] = change[2]
        elif change[0] == "rename":
            region = columns[FIELDS.index("Region")]
            columns[FIELDS.index("Region")] = [change[2] if v == change[1] else v for v in region]
    return dict(zip(FIELDS, columns, strict=True))


def _spans(xml: str, tag: str) -> list[tuple[int, int]]:
    return [m.span() for m in re.finditer(rf"<{tag}\b[^>]*?(?:/>|>.*?</{tag}>)", xml, re.S)]


def _shared(xml: str, k: int) -> list[str | None]:
    """Cache field ``k``'s shared items' texts (``None`` for a blank)."""
    a, b = _spans(xml, "cacheField")[k]
    return [
        None if tag == "m" else (re.search(r'\bv="([^"]*)"', attrs) or [None, ""])[1]
        for tag, attrs in re.findall(r"<(s|n|m|b|e|d)\b([^>]*?)/>", xml[a:b])
    ]


def _calculated(
    cache: str, table: str, items: list[tuple[str, str, str]], fields: Sequence[str] = FIELDS
) -> tuple[str, str]:
    """``items`` written in Excel's form into the cache definition and the table."""
    areas = []
    for field, name, formula in items:
        k = fields.index(field)
        a, b = _spans(cache, "cacheField")[k]
        element = cache[a:b]
        m = re.search(
            r'<sharedItems([^>]*?)count="(\d+)"([^>]*)>(.*?)</sharedItems>', element, re.S
        )
        assert m is not None, field
        x = int(m[2])
        shared = (
            f'<sharedItems{m[1]}count="{x + 1}"{m[3]}>{m[4]}'
            f'<s v="{escape(name, {chr(34): "&quot;"})}" f="1"/></sharedItems>'
        )
        cache = cache[:a] + element[: m.start()] + shared + element[m.end() :] + cache[b:]
        a, b = _spans(table, "pivotField")[k]
        element = table[a:b]
        m = re.search(r'<items count="(\d+)">(.*?)</items>', element, re.S)
        assert m is not None, field
        body = m[2].replace('<item t="default"/>', f'<item f="1" x="{x}"/><item t="default"/>')
        if body == m[2]:
            body += f'<item f="1" x="{x}"/>'
        listed = f'<items count="{int(m[1]) + 1}">{body}</items>'
        table = table[:a] + element[: m.start()] + listed + element[m.end() :] + table[b:]
        areas.append(
            f'<calculatedItem formula="{escape(formula, {chr(34): "&quot;"})}"><pivotArea'
            ' cacheIndex="1" outline="0" fieldPosition="0"><references count="1"><reference'
            f' field="{k}" count="1"><x v="{x}"/></reference></references></pivotArea>'
            "</calculatedItem>"
        )
    if not areas:
        return cache, table
    block = f'<calculatedItems count="{len(areas)}">{"".join(areas)}</calculatedItems>'
    return cache.replace("</cacheFields>", "</cacheFields>" + block, 1), table


def _index(field: str) -> int:
    """A source field's cache index, or ``#k`` a calculated field's."""
    return int(field[1:]) if field.startswith("#") else FIELDS.index(field)


def _data(table: str, fields: Sequence[tuple[str, str, str | None, str]]) -> str:
    """Data fields appended, each source field flagged, Σ Values last on the columns."""
    spans = _spans(table, "pivotField")
    for k in sorted({_index(f) for _, f, _, _ in fields}, reverse=True):
        a, b = spans[k]
        element = table[a:b]
        if 'dataField="1"' not in element:
            table = (
                table[:a]
                + element.replace("<pivotField", '<pivotField dataField="1"', 1)
                + table[b:]
            )
    added = "".join(
        f'<dataField name="{escape(n)}" fld="{_index(f)}"'
        + (f' subtotal="{s}"' if s else "")
        + ' baseField="0" baseItem="0"'
        + (f" {e}" if e else "")
        + "/>"
        for n, f, s, e in fields
    )
    m = re.search(r'<dataFields count="(\d+)">(.*?)</dataFields>', table, re.S)
    assert m is not None
    n = int(m[1]) + len(fields)
    table = (
        table[: m.start()]
        + f'<dataFields count="{n}">{m[2]}{added}</dataFields>'
        + table[m.end() :]
    )
    if n > 1 and '<field x="-2"/>' not in table:
        m = re.search(r'<colFields count="(\d+)">(.*?)</colFields>', table, re.S)
        if m is not None:
            body = f'<colFields count="{int(m[1]) + 1}">{m[2]}<field x="-2"/></colFields>'
            table = table[: m.start()] + body + table[m.end() :]
        else:
            columns = '</rowItems><colFields count="1"><field x="-2"/></colFields>'
            table = table.replace("</rowItems>", columns, 1)
    return table


def _one(xml: str, old: str, new: str) -> str:
    assert xml.count(old) >= 1, old
    return xml.replace(old, new, 1)


def case_file(case: str, path: Path) -> None:
    """The template of ``case``'s base with its calculated items and its changes."""
    base, items, changes = CASES[case]
    if base.startswith("made:"):
        shutil.copyfile(MADE_DIR / f"{base[5:]}.xlsx", path)
        return
    _write(base, items, changes, path)


def _write(
    base: str, items: list[tuple[str, str, str]], changes: list[tuple[Any, ...]], path: Path
) -> None:
    with zipfile.ZipFile(TEMPLATES / f"{base}.xlsx") as src:
        cache = src.read(_CACHE).decode("utf-8")
        table = src.read(_TABLE).decode("utf-8")
        sheet = src.read("xl/worksheets/sheet1.xml").decode("utf-8")
        strings = src.read("xl/sharedStrings.xml").decode("utf-8")
        for change in changes:  # the table's own items, before calculated ones are added
            if change[0] == "hide" and change[2] not in {n for _, n, _ in items}:
                x = _shared(cache, FIELDS.index(change[1])).index(change[2])
                a, b = _spans(table, "pivotField")[FIELDS.index(change[1])]
                element = _one(table[a:b], f'<item x="{x}"/>', f'<item h="1" x="{x}"/>')
                table = table[:a] + element + table[b:]
        for change in changes:  # calculated fields: cache fields before calculatedItems
            if change[0] == "calc_field":
                cache, table = _calc_field(cache, table, change[1], change[2], change[3])
        cache, table = _calculated(cache, table, items)
        for change in changes:
            kind = change[0]
            if kind == "show_all":
                a, b = _spans(table, "pivotField")[FIELDS.index(change[1])]
                element = re.sub(r'\s+showAll="0"', "", table[a:b], count=1)
                assert element != table[a:b]
                table = table[:a] + element + table[b:]
            if kind == "subtotals_fn":
                table = _one(
                    table,
                    '<item t="default"/></items></pivotField><pivotField axis="axisRow"',
                    '<item t="sum"/><item t="count"/><item t="max"/></items></pivotField>'
                    '<pivotField axis="axisRow"',
                )
                table = _one(
                    table,
                    '<pivotField axis="axisRow" showAll="0"><items count="4">',
                    '<pivotField axis="axisRow" showAll="0" defaultSubtotal="0" sumSubtotal="1"'
                    ' countSubtotal="1" maxSubtotal="1"><items count="6">',
                )
            if kind == "data":
                table = _data(table, change[1])
            elif kind == "only":
                name, field, function = change[1]
                table = _one(
                    table,
                    '<dataField name="Sum of Qty" fld="3" baseField="0" baseItem="0"/>',
                    f'<dataField name="{name}" fld="{FIELDS.index(field)}" subtotal="{function}"'
                    ' baseField="0" baseItem="0"/>',
                )
            elif kind == "hide" and change[2] in {n for _, n, _ in items}:
                x = _shared(cache, FIELDS.index(change[1])).index(change[2])
                table = _one(table, f'<item f="1" x="{x}"/>', f'<item h="1" f="1" x="{x}"/>')
            elif kind == "page":
                table = _one(
                    table,
                    '<pageField fld="1" hier="-1"/>',
                    f'<pageField fld="1" item="{change[1]}" hier="-1"/>',
                )
            elif kind == "descending":
                table = _one(
                    table,
                    '<pivotField axis="axisRow" showAll="0">',
                    '<pivotField axis="axisRow" showAll="0" sortType="descending">',
                )
            elif kind == "qty":
                ref = f"D{change[1] + 2}"
                sheet = re.sub(
                    rf'(<c r="{ref}"[^>]*><v>)[^<]*(</v>)', rf"\g<1>{change[2]}\2", sheet, count=1
                )
            elif kind == "rename":
                strings = _one(strings, f"<t>{change[1]}</t>", f"<t>{change[2]}</t>")
            elif kind == "show":
                from capture.pivot_options_probe import X14

                form, base, item = change[1], change[2], change[3]
                attrs = (
                    "" if form in X14 else f' showDataAs="{form}"'
                ) + f' baseField="{FIELDS.index(base) if base else 0}" baseItem="{item}"'
                ext = (
                    '><extLst><ext uri="{E15A36E0-9728-4e99-A89B-3F7291B0FE68}" xmlns:x14='
                    '"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:dataField'
                    f' pivotShowAs="{form}"/></ext></extLst></dataField>'
                    if form in X14
                    else "/>"
                )
                table = _one(
                    table,
                    '<dataField name="Sum of Qty" fld="3" baseField="0" baseItem="0"/>',
                    f'<dataField name="Sum of Qty" fld="3"{attrs}{ext}',
                )
            elif kind == "sort_values":
                from capture.pivot_options_probe import _sort

                k = FIELDS.index(change[1])
                a, b = _spans(table, "pivotField")[k]
                table = table[:a] + _sort(table[a:b], change[2], 0, None) + table[b:]
            elif kind == "values_rows":
                from capture.pivot_options_probe import _values_at

                table = _values_at(table, "rows", 1)
            elif kind == "collapse":
                k = FIELDS.index(change[1])
                x = _shared(cache, k).index(change[2])
                a, b = _spans(table, "pivotField")[k]
                element = re.sub(
                    rf'<item((?: f="1")?) x="{x}"/>',
                    rf'<item sd="0"\1 x="{x}"/>',
                    table[a:b],
                    count=1,
                )
                assert element != table[a:b]
                table = table[:a] + element + table[b:]
            elif kind == "off_axis":
                k = FIELDS.index(change[1])
                values = _shared(cache, k)
                order = "".join(f'<item x="{values.index(v)}"/>' for v in change[2])
                a, b = _spans(table, "pivotField")[k]
                element = re.sub(r' axis="axisRow"', "", table[a:b], count=1)
                element = re.sub(
                    r'<items count="\d+">.*?</items>',
                    f'<items count="{len(change[2]) + 1}">{order}<item t="default"/></items>',
                    element,
                    count=1,
                    flags=re.S,
                )
                table = table[:a] + element + table[b:]
                table = _one(
                    table,
                    f'<rowFields count="2"><field x="0"/><field x="{k}"/></rowFields>',
                    '<rowFields count="1"><field x="0"/></rowFields>',
                )
                table = re.sub(
                    r"<rowItems\b.*?</rowItems>",
                    '<rowItems count="1"><i/></rowItems>',
                    table,
                    count=1,
                    flags=re.S,
                )
            elif kind == "item":
                ref = f"B{change[1] + 2}"
                sheet = re.sub(
                    rf'<c r="{ref}"([^>]*?) t="s"><v>\d+</v></c>',
                    rf'<c r="{ref}"\1 t="inlineStr"><is><t>{change[2]}</t></is></c>',
                    sheet,
                    count=1,
                )
        parts = {
            _CACHE: cache,
            _TABLE: table,
            "xl/worksheets/sheet1.xml": sheet,
            "xl/sharedStrings.xml": strings,
        }
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
            for info in src.infolist():
                body = src.read(info)
                if info.filename in parts:
                    body = parts[info.filename].encode("utf-8")
                out.writestr(info, body)


def _calc_field(cache: str, table: str, name: str, formula: str, data: str) -> tuple[str, str]:
    """A calculated field after the source's fields, and a data field summing it."""
    from capture.pivot_calc_probe import _append, _attr

    k = len(re.findall(r"<cacheField\b", cache))
    cache = _append(
        cache,
        "cacheFields",
        [f'<cacheField name="{_attr(name)}" numFmtId="0" formula="{_attr(formula)}"'
         ' databaseField="0"/>'],
    )  # fmt: skip
    table = _append(
        table,
        "pivotFields",
        ['<pivotField dataField="1" dragToRow="0" dragToCol="0" dragToPage="0" showAll="0"'
         ' defaultSubtotal="0"/>'],
    )  # fmt: skip
    table = _data(table, [(data, f"#{k}", None, "")])
    return cache, table


def rows(case: str, copy: Path) -> list[str]:
    """``pivot_options``' rows of a copy, and each calculated item's formula as Excel keeps it."""
    from capture.pivot_options_probe import rows as option_rows

    out = option_rows(case, copy)
    with zipfile.ZipFile(copy) as z:
        cache = ET.fromstring(z.read(_CACHE))
    for item in cache.iterfind(".//m:calculatedItem", _NS):
        out.append(f"{case}\tformula\t\t\t{item.get('formula')!r}")
    return out


def refused(case: str) -> list[str]:
    return [f"{case}\trefused\t\t\t"]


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
                {"op": "refresh_pivot", "id": "refresh", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each case refreshed", workbooks)
        return _write_job(out / job_id, manifest, files)


def made_job(job_id: str, out: Path) -> Path:
    """Each ``MADE`` workbook: its base (with calculated items written), Excel's steps, a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for case, (base, items, steps) in MADE.items():
            name = f"{case}.xlsx"
            files[name] = Path(tmp) / name
            if items:
                _write(base, items, [], files[name])
            else:
                shutil.copyfile(TEMPLATES / f"{base}.xlsx", files[name])
            numbered = [
                {**step, "id": f"{step['op']}_{k}"} for k, step in enumerate(steps, 1)
            ]  # fmt: skip
            workbooks.append({
                "file": name,
                "steps": [
                    {"op": "open"},
                    *numbered,
                    {"op": "save_as", "name": f"{case}.made.xlsx", "format": "xlsx"},
                    {"op": "close", "save": False},
                ],
            })  # fmt: skip
        manifest = _manifest(job_id, f"probe {NAME}: calculated items made by Excel", workbooks)
        return _write_job(out / job_id, manifest, files)


def made_templates(result: Path) -> None:
    """The made job's copies, stripped, into ``MADE_DIR``."""
    from capture.strip import strip

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    MADE_DIR.mkdir(parents=True, exist_ok=True)
    for case in MADE:
        strip(result / "artifacts" / f"{case}.made.xlsx", MADE_DIR / f"{case}.xlsx")
        print(MADE_DIR / f"{case}.xlsx")


def _windows_refusals(outcome: dict[str, Any]) -> set[str]:
    """The cases whose refresh step ended in an error."""
    out = set()
    for workbook in outcome.get("workbooks", []):
        for step in workbook.get("steps", []):
            if step.get("id") == "refresh" and step.get("status") != "ok":
                out.add(str(workbook.get("file", "")).removesuffix(".xlsx"))
    return out


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_citem.tsv`` and its manifest."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    failed = _windows_refusals(outcome)
    if failed != set(REFUSED):
        print(f"refused: {sorted(failed)}; REFUSED lists {sorted(REFUSED)}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/pivot_citem_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   refreshes its pivot table and saves a copy; a refused refresh is a refused row",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    body = _all_rows(failed, lambda case: result / "artifacts" / f"{case}.saved.xlsx")
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def _all_rows(failed: set[str], path: Callable[[str], Path]) -> list[str]:
    return [
        r for case in CASES for r in (refused(case) if case in failed else rows(case, path(case)))
    ]


# Excel for Mac ------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's refresh of each case: ``pivot_citem_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    body = []
    for case in CASES:
        src = CONTAINER / f"xlrecalc_pi_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_pi_{case}_saved.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        case_file(case, src)
        got = osascript(str(script), str(src), str(copy))
        if got.startswith("error at refresh"):
            body += refused(case)
        elif not got.startswith("ok"):
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        else:
            body += rows(case, copy)
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_citem_probe.py (mac), capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, its pivot table refreshed, a copy saved; a refused",
        "#   refresh is a refused row",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_citem_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's refresh of each case")
    making = _cli.action(actions, "made", "write the Windows job in which Excel makes items")
    making.add_argument("job", metavar="JOB")
    making.add_argument("out", type=Path, metavar="OUT")
    templating = _cli.action(actions, "made_templates", "the made job's copies, stripped")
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
    elif args.action == "made":
        print(made_job(args.job, args.out))
    elif args.action == "made_templates":
        made_templates(args.result)
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
