"""Items grouped by hand: which group each record falls in, the groups' items and their order.

    uv run python -m capture.pivot_discrete_probe bases JOB_ID OUT_DIR [BASE...]  # Windows: bases
    uv run python -m capture.pivot_discrete_probe templates RESULT_DIR   # its copies, stripped
    uv run python -m capture.pivot_discrete_probe job JOB_ID OUT_DIR     # Windows: the cases
    uv run python -m capture.pivot_discrete_probe read JOB_DIR RESULT_DIR
    uv run python -m capture.pivot_discrete_probe mac                    # drives Excel for Mac

The source (``Data!A1:D13``, ``RECORDS``) holds Item, Num, Region and Amount: seven texts, one
in two spellings (``apple``, ``APPLE``), a blank, eight numbers with a negative and fractions,
two regions, each record's Amount a power of two of its own, so a sum names the records it
holds. Sheet ``Next`` holds the records a refresh reads (``NEXT``): a text gone (``Elder``), two
new ones (``grape``, ``kiwi``), a spelling changed (``Apple`` first, ``BANANA`` beside
``Banana``), a number gone (10) and three new ones. Other bases hold other records in Item
(``SOURCES``): dates alone (``RECORDS_D``; refreshed over ``NEXT_D``, two dates gone, one of
them grouped; ``NEXT_D2``, an ungrouped date gone; ``NEXT_D3``, none gone) and every kind
(``RECORDS_K``: a number, a text, both logicals, two errors, a date and a blank; ``NEXT_K``, a
logical and an error gone, an error and a number new). Excel for Windows builds seven pivot
tables (``PT`` at ``Pivot!A3``, Sum of Amount) through the job format's ``pivot_table``
operation (the ``bases`` job): ``t``, rows Item; ``n``, rows Num; ``tc``, rows Region and
columns Item; ``d``, ``d2``, ``d3`` and ``k``, rows Item. Its copies, stripped
(``capture/strip.py``), are the templates in ``tests/captures/pivot_discrete_templates/``.

Each case of ``CASES`` opens a template, optionally sorts its field descending in file form and
refreshes it first, then groups a range of the field's item cells by hand (Group Selection:
Windows, the job format's ``press_keys`` with the cells selected and Alt+Shift+Right; Mac,
``capture/pivot_group_items.applescript``'s ``group``), optionally types a new name into the
group's cell (``RENAMES``: Windows, ``write``), saves a copy, copies ``Next`` over ``Data``,
refreshes the pivot table (Windows: the job format's ``refresh_pivot``, a field of its version
after the one ``capture/job.py`` cites) and saves another. Each case of ``REFRESHES`` opens one
of Windows' grouped copies (the templates ``g_<case>``, ``grouped``) changed in file form, its
records rewritten, and refreshes it. ``rows`` reads from each copy every cell of ``Pivot``, each
cache field's shared items and grouping (``fieldGroup``, ``discretePr``, ``groupItems``), each
pivot field's items, the axes' fields and the lines.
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

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.pivot_probe import _sheet_part, _strings, _value

NAME = "pivot_discrete"
TEMPLATES = CAPTURES / "pivot_discrete_templates"
HEADER = "# columns: case, copy, kind, where, attributes or type, value (Python repr)"
FIELDS = ("Item", "Num", "Region", "Amount")
RECORDS: list[tuple[object, ...]] = [
    ("apple", -7.0, "East", 1.0),
    ("Banana", -0.5, "West", 2.0),
    ("cherry", 0.0, "East", 4.0),
    ("date", 3.0, "West", 8.0),
    ("Elder", 10.0, "East", 16.0),
    ("fig", 12.5, "West", 32.0),
    (None, 20.0, "East", 64.0),
    ("APPLE", 99.0, "West", 128.0),
    ("cherry", 3.0, "West", 256.0),
    ("Banana", 10.0, "East", 512.0),
    ("date", -7.0, "East", 1024.0),
    ("fig", 0.0, "East", 2048.0),
]
NEXT: list[tuple[object, ...]] = [
    ("grape", 5.0, "East", 1.0),
    ("Apple", -7.0, "West", 2.0),
    ("Banana", -0.5, "East", 4.0),
    ("cherry", 0.0, "West", 8.0),
    ("date", 3.0, "East", 16.0),
    ("fig", 12.5, "West", 32.0),
    ("BANANA", 7.0, "East", 64.0),
    (None, 20.0, "West", 128.0),
    ("kiwi", 99.0, "East", 256.0),
    ("cherry", 3.0, "East", 512.0),
    ("grape", -2.0, "West", 1024.0),
    ("fig", 0.0, "East", 2048.0),
]
D = dt.datetime
RECORDS_D: list[tuple[object, ...]] = [  # Item: dates alone
    (D(2024, 1, 5), -7.0, "East", 1.0),
    (D(2024, 2, 29), -0.5, "West", 2.0),
    (D(2024, 3, 1), 0.0, "East", 4.0),
    (D(2024, 7, 4), 3.0, "West", 8.0),
    (D(2024, 12, 31), 10.0, "East", 16.0),
    (D(2025, 1, 1), 12.5, "West", 32.0),
    (D(2024, 1, 5), 20.0, "East", 64.0),
    (D(2024, 2, 29), 99.0, "West", 128.0),
    (D(2024, 3, 1), 3.0, "West", 256.0),
    (D(2024, 7, 4), 10.0, "East", 512.0),
    (D(2024, 12, 31), -7.0, "East", 1024.0),
    (D(2025, 1, 1), 0.0, "East", 2048.0),
]
NEXT_D: list[tuple[object, ...]] = [  # 2024-03-01 (grouped in d_mid) and 2024-07-04 gone; two new
    (D(2025, 6, 30), -7.0, "East", 1.0),
    (D(2024, 1, 5), -0.5, "West", 2.0),
    (D(2024, 2, 29), 0.0, "East", 4.0),
    (D(2023, 12, 25), 3.0, "West", 8.0),
    (D(2024, 12, 31), 10.0, "East", 16.0),
    (D(2025, 1, 1), 12.5, "West", 32.0),
    (D(2024, 1, 5), 20.0, "East", 64.0),
    (D(2024, 2, 29), 99.0, "West", 128.0),
    (D(2025, 6, 30), 3.0, "West", 256.0),
    (D(2023, 12, 25), 10.0, "East", 512.0),
    (D(2024, 12, 31), -7.0, "East", 1024.0),
    (D(2025, 1, 1), 0.0, "East", 2048.0),
]
RECORDS_K: list[tuple[object, ...]] = [  # Item: a number, a text, logicals, errors, a date, a blank
    (3.5, -7.0, "East", 1.0),
    ("pear", -0.5, "West", 2.0),
    (True, 0.0, "East", 4.0),
    (False, 3.0, "West", 8.0),
    ("#N/A", 10.0, "East", 16.0),
    ("#DIV/0!", 12.5, "West", 32.0),
    (D(2024, 5, 1), 20.0, "East", 64.0),
    (None, 99.0, "West", 128.0),
    (True, 3.0, "West", 256.0),
    (False, 10.0, "East", 512.0),
    ("#N/A", -7.0, "East", 1024.0),
    ("#DIV/0!", 0.0, "East", 2048.0),
]
NEXT_K: list[tuple[object, ...]] = [  # FALSE and #DIV/0! gone; #VALUE! and 2 new
    (3.5, -7.0, "East", 1.0),
    ("pear", -0.5, "West", 2.0),
    (True, 0.0, "East", 4.0),
    ("#VALUE!", 3.0, "West", 8.0),
    ("#N/A", 10.0, "East", 16.0),
    (2.0, 12.5, "West", 32.0),
    (D(2024, 5, 1), 20.0, "East", 64.0),
    (None, 99.0, "West", 128.0),
    (True, 3.0, "West", 256.0),
    ("#VALUE!", 10.0, "East", 512.0),
    ("#N/A", -7.0, "East", 1024.0),
    (2.0, 0.0, "East", 2048.0),
]
"""Texts starting with ``#`` in these records are the errors of that name (``build``)."""
NEXT_D2 = [  # as RECORDS_D but 2024-07-04 (not grouped in d_keep) gone and 2025-06-30 new
    (D(2025, 6, 30) if r[0] == D(2024, 7, 4) else r[0], *r[1:]) for r in RECORDS_D
]
NEXT_D3 = [  # as RECORDS_D, none gone, the second 2024-01-05 now 2025-06-30
    (D(2025, 6, 30) if k == 6 else r[0], *r[1:]) for k, r in enumerate(RECORDS_D)
]
SOURCES = {
    "d": (RECORDS_D, NEXT_D),
    "d2": (RECORDS_D, NEXT_D2),
    "d3": (RECORDS_D, NEXT_D3),
    "k": (RECORDS_K, NEXT_K),
}  # the others: RECORDS, NEXT
SOURCE = f"Data!A1:D{len(RECORDS) + 1}"
NEXT_RANGE = f"A1:D{len(NEXT) + 1}"
SUM = [{"field": "Amount", "function": "sum"}]
BASES: dict[str, dict[str, object]] = {
    "t": {"rows": ["Item"], "values": SUM},
    "n": {"rows": ["Num"], "values": SUM},
    "tc": {"rows": ["Region"], "columns": ["Item"], "values": SUM},
    "d": {"rows": ["Item"], "values": SUM},
    "k": {"rows": ["Item"], "values": SUM},
    "d2": {"rows": ["Item"], "values": SUM},
    "d3": {"rows": ["Item"], "values": SUM},
}
# case: (base, the item cells grouped, the field sorted descending first, or None)
CASES: dict[str, tuple[str, str, str | None]] = {
    "t_top": ("t", "A4:A5", None),  # apple, Banana
    "t_mid": ("t", "A6:A8", None),  # cherry, date, Elder (Elder gone at the refresh)
    "t_end": ("t", "A9:A10", None),  # fig and the blank
    "t_desc": ("t", "A5:A6", "Item"),  # sorted descending: fig, Elder
    "n_mid": ("n", "A6:A8", None),  # 0, 3, 10 (10 gone at the refresh)
    "n_end": ("n", "A10:A11", None),  # 20, 99
    "tc_cols": ("tc", "C4:D4", None),  # Banana, cherry on the columns
    "t_rename": ("t", "A6:A8", None),  # as t_mid, then Group1 renamed (RENAMES)
    "d_mid": ("d", "A5:A6", None),  # 2024-02-29, 2024-03-01 (gone at the refresh)
    "k_bool": ("k", "A6:A7", None),  # FALSE (gone at the refresh), TRUE
    "k_err": ("k", "A8:A9", None),  # #DIV/0! (gone at the refresh), #N/A
    "d_keep": ("d2", "A5:A6", None),  # as d_mid, no grouped date gone
    "d_add": ("d3", "A5:A6", None),  # as d_mid, no date gone
}
RENAMES = {"t_rename": ("A8", "Stone")}  # case: the group's cell, its new name typed
COPIES = ("grouped", "refreshed")
GROUPED = (
    "t_mid",
    "n_mid",
    "tc_cols",
    "t_rename",
)  # Windows' grouped copies kept as templates (``g_``)
NEXT2: list[tuple[object, ...]] = [  # Group1 of t_mid (cherry, date, Elder) gone whole
    ("grape", 5.0, "East", 1.0),
    ("Apple", -7.0, "West", 2.0),
    ("Banana", -0.5, "East", 4.0),
    ("fig", 0.0, "West", 8.0),
    ("kiwi", 3.0, "East", 16.0),
    ("fig", 12.5, "West", 32.0),
    ("BANANA", 7.0, "East", 64.0),
    (None, 20.0, "West", 128.0),
    ("kiwi", 99.0, "East", 256.0),
    ("apple", 3.0, "East", 512.0),
    ("grape", -2.0, "West", 1024.0),
    ("fig", 0.0, "East", 2048.0),
]
# A refresh of a grouped copy changed in file form, over NEXT (or NEXT2) written into Data:
# ("group", field, values, name): those values of the base made a new group, its item where the
# first one's was; ("rename", field, old, new): a group item's text; ("off_axis", field): the
# field off its axis; ("sort", field, direction); ("hide" | "collapse", field, value): an item's
# ``h="1"`` or ``sd="0"``; ("caption", field, value, text): an item's caption (``n``);
# ("records", NEXT2): the records written.
REFRESHES: dict[str, tuple[str, list[tuple[Any, ...]]]] = {
    "r_two": ("g_t_mid", [("group", "Item2", ["apple", "Banana"], "Group2")]),
    "r_rename": ("g_t_mid", [("rename", "Item2", "Group1", "Stone")]),
    "r_off": ("g_t_mid", [("off_axis", "Item")]),
    "r_off_two": (
        "g_t_mid",
        [("group", "Item2", ["apple", "Banana"], "Group2"), ("off_axis", "Item")],
    ),
    "r_asc": ("g_n_mid", [("sort", "Num2", "ascending")]),
    "r_desc": ("g_n_mid", [("sort", "Num2", "descending")]),
    "r_t_asc": ("g_t_mid", [("sort", "Item2", "ascending")]),
    "r_hide": ("g_t_mid", [("hide", "Item2", "Group1")]),
    "r_hide_value": ("g_t_mid", [("hide", "Item2", "fig")]),
    "r_collapse": ("g_t_mid", [("collapse", "Item2", "Group1")]),
    "r_gone": ("g_t_mid", [("records", "NEXT2")]),
    "r_gone_off": ("g_t_mid", [("records", "NEXT2"), ("off_axis", "Item")]),
    "r_cols_off": ("g_tc_cols", [("off_axis", "Item")]),
    "r_rename_asc": ("g_t_rename", [("sort", "Item2", "ascending")]),  # Group1 shown as Stone
    "r_rename_desc": ("g_t_rename", [("sort", "Item2", "descending")]),
    "r_caption_value": (
        "g_t_mid",
        [("caption", "Item2", "fig", "Zebra"), ("sort", "Item2", "ascending")],
    ),
    "r_caption_base": (
        "g_t_mid",
        [("caption", "Item", "date", "aaa"), ("sort", "Item", "ascending")],
    ),
}


def sources(base: str) -> tuple[list[tuple[object, ...]], list[tuple[object, ...]]]:
    """A base's (or a prepared template's) records and the records its refresh reads."""
    return SOURCES.get(base, (RECORDS, NEXT))


def next_records(case: str) -> list[tuple[object, ...]]:
    """The records a case's refresh reads."""
    if case in REFRESHES:
        return NEXT2 if ("records", "NEXT2") in REFRESHES[case][1] else NEXT
    return sources(CASES[case][0])[1]


def build(path: Path, base: str = "t") -> None:
    """The source workbook: the base's records on ``Data``, an empty ``Pivot``, the records its
    refresh reads on ``Next`` (a text starting with ``#``: openpyxl writes the error)."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    wb.create_sheet("Pivot")
    following = wb.create_sheet("Next")
    for sheet, records in zip((data, following), sources(base), strict=True):
        sheet.append(list(FIELDS))
        for record in records:
            sheet.append(list(record))
    wb.save(path)


def bases_job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Excel for Windows builds each base's pivot table (``only`` those named) and saves a
    copy."""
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
            pivot = {"source": SOURCE, "destination": "Pivot!A3", "name": "PT", **spec}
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


def case_file(case: str, path: Path) -> None:
    """The template of ``case``'s base, its field sorted descending where the case says so."""
    base, _, descending = CASES[case]
    with zipfile.ZipFile(TEMPLATES / f"{base}.xlsx") as src:
        part = next(
            n for n in src.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
            for info in src.infolist():
                body = src.read(info)
                if info.filename == part and descending is not None:
                    body = _descending(body.decode("utf-8"), FIELDS.index(descending)).encode()
                out.writestr(info, body)


def _descending(xml: str, k: int) -> str:
    """The ``k``-th pivot field sorted descending (``sortType``)."""
    fields = list(re.finditer(r"<pivotField\b[^>]*?(/?)>", xml))
    m = fields[k]
    tag = m[0].replace("<pivotField", '<pivotField sortType="descending"', 1)
    return xml[: m.start()] + tag + xml[m.end() :]


def grouped_templates(result: Path, only: Sequence[str] = ()) -> None:
    """Windows' grouped copies of ``GROUPED`` (``only`` those named), stripped, as the templates
    ``g_<case>`` (``t_rename``'s from the second round's job, the others from the first's)."""
    from capture.strip import strip

    for case in GROUPED:
        if only and case not in only:
            continue
        target = TEMPLATES / f"g_{case}.xlsx"
        strip(result / "artifacts" / f"{case}.grouped.xlsx", target)
        print(target)


def refresh_file(case: str, path: Path) -> None:
    """The grouped template of refresh case ``case`` with its changes, ``NEXT`` (or ``NEXT2``)
    written into ``Data``."""
    from capture.pivot_options_probe import _records

    template, changes = REFRESHES[case]
    records = next_records(case)
    with zipfile.ZipFile(TEMPLATES / f"{template}.xlsx") as src:
        names = src.namelist()
        table = next(n for n in names if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n))
        cache = next(
            n for n in names if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)
        )
        data = _sheet_part(src, "Data")
        parts = {n: src.read(n).decode("utf-8") for n in (table, cache)}
        parts[cache], parts[table] = _changed(parts[cache], parts[table], changes)
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
            for info in src.infolist():
                body = src.read(info)
                if info.filename in parts:
                    body = parts[info.filename].encode("utf-8")
                elif info.filename == data:
                    body = _records(body.decode("utf-8"), records).encode("utf-8")  # type: ignore[arg-type]
                out.writestr(info, body)


_ITEM = re.compile(r"<(s|n|m|b|e|d)\b([^>]*?)/>")


def _item_value(m: re.Match[str]) -> object:
    v = re.search(r'\bv="([^"]*)"', m[2])
    if m[1] == "m":
        return None
    text = v[1] if v else ""
    return float(text) if m[1] == "n" else text


def _cache_field(cache: str, name: str) -> re.Match[str]:
    m = re.search(rf'<cacheField name="{re.escape(name)}"[^>]*>.*?</cacheField>', cache, re.S)
    assert m is not None, name
    return m


def _changed(cache: str, table: str, changes: list[tuple[Any, ...]]) -> tuple[str, str]:
    """The cache definition and the table with ``changes`` made (``REFRESHES``)."""
    fields = re.findall(r'<cacheField name="([^"]*)"', cache)
    for change in changes:
        kind = change[0]
        if kind == "records":
            continue
        k = fields.index(change[1])
        pivot_fields = list(
            re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", table, re.S)
        )
        pf = pivot_fields[k]
        element = pf[0]
        if kind == "group":
            _, name, values, group = change
            cache, element = _group(cache, element, name, values, group)
        elif kind == "rename":
            field = _cache_field(cache, change[1])
            text = field[0].replace(f'<s v="{change[2]}"/>', f'<s v="{change[3]}"/>', 1)
            cache = cache[: field.start()] + text + cache[field.end() :]
        elif kind == "off_axis":
            element = re.sub(r' axis="axis(Row|Col)"', "", element, count=1)
            for tag in ("rowFields", "colFields"):
                m = re.search(rf'<{tag} count="\d+">(.*?)</{tag}>', table, re.S)
                if m is None:
                    continue
                xs = [x for x in re.findall(r'<field x="(-?\d+)"/>', m[1]) if x != str(k)]
                body = "".join(f'<field x="{x}"/>' for x in xs)
                text = f'<{tag} count="{len(xs)}">{body}</{tag}>' if xs else ""
                table = table[: m.start()] + text + table[m.end() :]
            pivot_fields = list(
                re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", table, re.S)
            )
            pf = pivot_fields[k]
        elif kind == "sort":
            element = element.replace("<pivotField", f'<pivotField sortType="{change[2]}"', 1)
        elif kind in ("hide", "collapse"):
            groups = [_item_value(m) for m in _ITEM.finditer(_group_items(cache, change[1]))]
            x = groups.index(change[2])
            flag = 'h="1"' if kind == "hide" else 'sd="0"'
            element = element.replace(f'<item x="{x}"/>', f'<item {flag} x="{x}"/>', 1)
        elif kind == "caption":  # a group field's item, or a source field's shared item
            body = _cache_field(cache, change[1])[0]
            listed = _group_items(cache, change[1]) if "<groupItems" in body else body
            values = [_item_value(m) for m in _ITEM.finditer(listed)]
            x = values.index(change[2])
            element = element.replace(f'<item x="{x}"/>', f'<item n="{change[3]}" x="{x}"/>', 1)
        else:
            raise ValueError(kind)
        table = table[: pf.start()] + element + table[pf.end() :]
    for tag in ("rowItems", "colItems"):  # one line each: the refresh lays them out anew
        table = re.sub(rf"<{tag}\b.*?</{tag}>", f'<{tag} count="1"><i/></{tag}>', table, flags=re.S)
    return cache, table


def _group_items(cache: str, name: str) -> str:
    m = re.search(r"<groupItems\b[^>]*>(.*?)</groupItems>", _cache_field(cache, name)[0], re.S)
    assert m is not None
    return m[1]


def _group(
    cache: str, element: str, name: str, values: Sequence[object], group: str
) -> tuple[str, str]:
    """``values`` of ``name``'s base, each a group of its own now, made one group ``group``."""
    field = _cache_field(cache, name)
    text = field[0]
    base = int(re.search(r'<fieldGroup base="(\d+)"', text)[1])  # type: ignore[index]
    base_field = list(re.finditer(r"<cacheField\b.*?</cacheField>", cache, re.S))[base][0]
    shared = [_item_value(m) for m in _ITEM.finditer(base_field.split("<fieldGroup")[0])]
    disc = [int(x) for x in re.findall(r'<x v="(\d+)"/>', text)]
    items = list(_ITEM.finditer(_group_items(cache, name)))
    members = [k for k, v in enumerate(shared) if v in values]
    removed = sorted({disc[k] for k in members})
    kept = [i for i in range(len(items)) if i not in removed]
    new_index = {old: new for new, old in enumerate(kept)}
    made = len(kept)
    disc = [made if k in members else new_index[d] for k, d in enumerate(disc)]
    body = "".join(items[i][0] for i in kept) + f'<s v="{group}"/>'
    xs = "".join(f'<x v="{d}"/>' for d in disc)
    pr = f'<discretePr count="{len(disc)}">{xs}</discretePr>'
    text = re.sub(r"<discretePr\b.*?</discretePr>", lambda _: pr, text, flags=re.S)
    listed = f'<groupItems count="{made + 1}">{body}</groupItems>'
    text = re.sub(r"<groupItems\b.*?</groupItems>", lambda _: listed, text, flags=re.S)
    cache = cache[: field.start()] + text + cache[field.end() :]
    out, placed = [], False
    for m in re.finditer(r'<item x="(\d+)"/>|<item t="default"/>', element):
        if m[1] is None:
            out.append(m[0])
        elif int(m[1]) in removed:
            if not placed:
                out.append(f'<item x="{made}"/>')
                placed = True
        else:
            out.append(f'<item x="{new_index[int(m[1])]}"/>')
    shown = f'<items count="{len(out)}">{"".join(out)}</items>'
    element = re.sub(r"<items\b.*?</items>", lambda _: shown, element, flags=re.S)
    return cache, element


# Reading a copy ------------------------------------------------------------------------------

_NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}


def _typed(element: ET.Element) -> object:
    """A shared or group item as a Python value: ``None`` blank, ``e:``/``d:`` errors, dates."""
    tag = element.tag.rsplit("}", 1)[-1]
    v = element.get("v")
    if tag == "m":
        return None
    if tag == "n":
        return float(v or 0)
    if tag == "b":
        return v == "1"
    if tag in ("e", "d"):
        return f"{tag}:{v}"
    return v


def rows(case: str, copy_name: str, copy: Path) -> list[str]:
    """Every cell of ``Pivot``; the cache's fields; the pivot fields' items; the axes; the lines."""
    out: list[str] = []
    at = f"{case}\t{copy_name}"
    with zipfile.ZipFile(copy) as z:
        strings = _strings(z)
        root = ET.fromstring(z.read(_sheet_part(z, "Pivot")))
        for c in root.iterfind(".//m:sheetData/m:row/m:c", _NS):
            kind, value = _value(c, strings)
            if kind:
                out.append(f"{at}\tcell\t{c.get('r')}\t{kind}\t{value!r}")
        cache_part = next(
            n
            for n in z.namelist()
            if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", n)
        )
        cache = ET.fromstring(z.read(cache_part))
        names: list[str] = []
        lists: list[list[object]] = []  # what each field's items index: groups or shared items
        for f in cache.iterfind(".//m:cacheField", _NS):
            name = f.get("name") or ""
            names.append(name)
            shared = [
                (_typed(x), dict(sorted((a, v) for a, v in x.attrib.items() if a != "v")))
                for x in f.iterfind("m:sharedItems/*", _NS)
            ]
            attrs: dict[str, Any] = {"databaseField": f.get("databaseField", "1")}
            group = f.find("m:fieldGroup", _NS)
            groups: list[object] = []
            if group is not None:
                attrs.update(dict(sorted(group.attrib.items())))
                pr = group.find("m:discretePr", _NS)
                if pr is not None:
                    attrs["discretePr"] = [int(x.get("v") or 0) for x in pr.iterfind("m:x", _NS)]
                ranged = group.find("m:rangePr", _NS)
                if ranged is not None:
                    attrs["rangePr"] = dict(sorted(ranged.attrib.items()))
                groups = [_typed(x) for x in group.iterfind("m:groupItems/*", _NS)]
                attrs["groupItems"] = groups
            text = json.dumps(attrs, separators=(",", ":"))
            out.append(f"{at}\tcache_field\t{name}\t{text}\t{shared!r}")
            lists.append(groups if groups else [v for v, _ in shared])
        table_part = next(
            n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        )
        table = ET.fromstring(z.read(table_part))
        for k, field in enumerate(table.iterfind("m:pivotFields/m:pivotField", _NS)):
            keep = ("axis", "sortType", "defaultSubtotal", "subtotalTop", "compact", "outline")
            attrs = {a: v for a, v in sorted(field.attrib.items()) if a in keep}
            items = []
            for item in field.iterfind("m:items/m:item", _NS):
                x = item.get("x")
                flags = {a: v for a, v in sorted(item.attrib.items()) if a != "x"}
                value = lists[k][int(x)] if x is not None and int(x) < len(lists[k]) else None
                items.append((None if x is None else int(x), value, flags))
            text = json.dumps(attrs, separators=(",", ":"))
            out.append(f"{at}\tpivot_field\t{names[k]}\t{text}\t{items!r}")
        for axis in ("rowFields", "colFields"):
            xs = [int(f.get("x") or 0) for f in table.iterfind(f"m:{axis}/m:field", _NS)]
            fields = [names[x] if x >= 0 else "Values" for x in xs]
            out.append(f"{at}\t{axis}\t\t\t{fields!r}")
        for axis in ("rowItems", "colItems"):
            for k, i in enumerate(table.iterfind(f"m:{axis}/m:i", _NS)):
                attrs = dict(sorted(i.attrib.items()))
                xs = [int(x.get("v") or 0) for x in i.iterfind("m:x", _NS)]
                text = json.dumps(attrs, separators=(",", ":"))
                out.append(f"{at}\t{axis}\t{k}\t{text}\t{xs!r}")
    return out


# Excel for Windows ---------------------------------------------------------------------------


def job(job_id: str, out: Path, only: Sequence[str] = ()) -> Path:
    """Each case's workbook opened, items grouped, a copy saved, refreshed, another saved."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files = {}
        workbooks: list[dict[str, object]] = []
        for case, (_, cells, descending) in CASES.items():
            if only and case not in only:
                continue
            name = f"{case}.xlsx"
            files[name] = Path(tmp) / name
            case_file(case, files[name])
            first = [] if descending is None else [{"op": "refresh_pivot", "pivot": "PT"}]
            group = {
                "op": "press_keys",
                "id": "group",
                "sheet": "Pivot",
                "select": cells,
                "keys": [{"chord": ["alt", "shift", "right"]}, {"wait": 2}],
            }
            steps = [
                {"op": "open"},
                *first,
                group,
                *_rename_steps(case),
                {"op": "save_as", "name": f"{case}.grouped.xlsx", "format": "xlsx"},
                {"op": "copy_range", "range": f"Next!{NEXT_RANGE}", "destination": "Data!A1"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.refreshed.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        for case in REFRESHES:
            if only and case not in only:
                continue
            name = f"{case}.xlsx"
            files[name] = Path(tmp) / name
            refresh_file(case, files[name])
            steps = [
                {"op": "open"},
                {"op": "refresh_pivot", "pivot": "PT", "how": "table"},
                {"op": "save_as", "name": f"{case}.refreshed.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        purpose = f"probe {NAME}: items grouped by hand, then refreshed over new records"
        manifest = _manifest(job_id, purpose, workbooks)
        return _write_job(out / job_id, manifest, files)


def _rename_steps(case: str) -> list[dict[str, object]]:
    """The job's step typing a group's new name into its cell (``RENAMES``), if any."""
    if case not in RENAMES:
        return []
    cell, text = RENAMES[case]
    return [{"op": "write", "range": f"Pivot!{cell}", "values": [[text]]}]


def _all_rows(path: Callable[[str, str], Path]) -> list[str]:
    """Every case's rows from its copies, ``path(case, copy)``, in the probe's order."""
    out = [r for case in CASES for copy in COPIES for r in rows(case, copy, path(case, copy))]
    return out + [r for case in REFRESHES for r in rows(case, "refreshed", path(case, "refreshed"))]


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_discrete.tsv`` and its manifest."""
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
        "# generator: capture/pivot_discrete_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each case's workbook,",
        "#   groups items by hand, saves a copy, refreshes over new records and saves another",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    body = _all_rows(lambda case, copy: result / "artifacts" / f"{case}.{copy}.xlsx")
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


# Excel for Mac -------------------------------------------------------------------------------


def _mac() -> None:
    """Excel for Mac's grouping and refresh of each case: ``pivot_discrete_mac.tsv``."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    version = excel_version()
    script = Path(__file__).resolve().parent / "pivot_group_items.applescript"
    body = []
    for case, (_, cells, descending) in CASES.items():
        src = CONTAINER / f"xlrecalc_pd_{case}.xlsx"
        copies = {c: CONTAINER / f"xlrecalc_pd_{case}_{c}.xlsx" for c in COPIES}
        for p in (src, *copies.values()):
            p.unlink(missing_ok=True)
        case_file(case, src)
        first = "keep" if descending is None else "refresh"
        paths = [str(copies[c]) for c in COPIES]
        rename = RENAMES.get(case, ("", ""))
        got = osascript(str(script), str(src), *paths, cells, NEXT_RANGE, first, *rename)
        if not got.startswith("ok"):
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += [r for c in COPIES for r in rows(case, c, copies[c])]
        for p in (src, *copies.values()):
            p.unlink(missing_ok=True)
    only = Path(__file__).resolve().parent / "pivot_refresh_only.applescript"
    for case in REFRESHES:
        src = CONTAINER / f"xlrecalc_pd_{case}.xlsx"
        copy = CONTAINER / f"xlrecalc_pd_{case}_refreshed.xlsx"
        for p in (src, copy):
            p.unlink(missing_ok=True)
        refresh_file(case, src)
        got = osascript(str(only), str(src), str(copy))
        if not got.startswith("ok"):
            raise SystemExit(f"Excel for Mac, {case}: {got}")
        body += rows(case, "refreshed", copy)
        for p in (src, copy):
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_discrete_probe.py (mac),",
        "#   capture/pivot_group_items.applescript, capture/pivot_refresh_only.applescript",
        "# method: each case's workbook opened, items grouped by hand, a copy saved, refreshed",
        "#   over new records, another copy saved; each refresh case's workbook refreshed, a",
        "#   copy saved",
        HEADER,
    ]
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join([*header, *body]) + "\n", "utf-8")
    print(f"{len(body)} rows -> {NAME}_mac.tsv")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_discrete_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's grouping and refresh of each case")
    basing = _cli.action(actions, "bases", "write the Windows job that builds the bases")
    basing.add_argument("job", metavar="JOB")
    basing.add_argument("out", type=Path, metavar="OUT")
    basing.add_argument("only", nargs="*", metavar="BASE")
    templating = _cli.action(actions, "templates", "the bases job's copies as the templates")
    templating.add_argument("result", type=Path, metavar="RESULT")
    keeping = _cli.action(actions, "grouped", "Windows' grouped copies as the refresh templates")
    keeping.add_argument("result", type=Path, metavar="RESULT")
    keeping.add_argument("only", nargs="*", metavar="CASE")
    jobbing = _cli.action(actions, "job", "write the Windows job that groups and refreshes")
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
    elif args.action == "grouped":
        grouped_templates(args.result, args.only)
    elif args.action == "job":
        print(job(args.job, args.out, args.only))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
