"""``xlrecalc.pivot.compute`` against capture ``pivot_values`` and the refresh rules it states."""

from __future__ import annotations

import ast
import datetime as dt
import json
from pathlib import Path
from typing import Any

import pytest
import xlformat
from capture.pivot_probe import KEYS, SUMS

from xlrecalc import ErrorValue, UnsupportedError
from xlrecalc.pivot import (
    ALL_ITEMS,
    FILE_DATA_FUNCTIONS,
    FILE_SHOW_AS,
    FILE_SUBTOTALS,
    DataField,
    Field,
    Grouping,
    Item,
    Line,
    compute,
)

CAPTURE = Path(__file__).with_name("captures") / "windows" / "pivot_values.tsv"


def _cells() -> dict[str, object]:
    out = {}
    for line in CAPTURE.read_text(encoding="utf-8").splitlines():
        if line.startswith("cell\t"):
            _, where, _kind, text = line.split("\t")
            out[where] = ast.literal_eval(text)
    return out


def _labels(result, field: str) -> list[object]:
    return [result.items[field][line.members[-1]].value for line in result.row_lines[:-1]]


def test_one_item_by_each_letters_simple_upper_case() -> None:
    cells = _cells()
    excel = {cells[f"A{r}"]: cells[f"B{r}"] for r in range(2, 23)}
    result = compute({"K": KEYS, "V": [1.0] * len(KEYS)}, rows=["K"], values=[("V", "sum")])
    ours = {lab: result.values[(r, 0, 0)] for r, lab in enumerate(_labels(result, "K"))}
    assert ours == excel  # the items in their first-seen spelling, and how many each took
    assert result.values[(len(result.row_lines) - 1, 0, 0)] == cells["B23"] == 36.0


def _sums_source() -> dict[str, list[object]]:
    return {"G": [g for g, _, _ in SUMS], "C": [c for _, c, _ in SUMS], "N": [n for *_, n in SUMS]}


BUILT = {"G": [Item(v) for v in "vwxyz"], "C": [Item("p"), Item("q")]}  # the order a build sorts


def test_a_cell_adds_its_records_with_snapping_a_total_adds_the_cells() -> None:
    cells = _cells()
    result = compute(_sums_source(), rows=["G"], values=[("N", "sum")], items=BUILT)
    got = [result.values[(r, 0, 0)] for r in range(len(result.row_lines))]
    assert got == [cells[f"F{r}"] for r in range(2, 8)]
    result = compute(_sums_source(), rows=["G"], columns=["C"], values=[("N", "sum")], items=BUILT)
    assert [line.kind for line in result.column_lines] == ["item", "item", "grand"]
    for r in range(len(result.row_lines)):
        for c, col in enumerate("JKL"):
            assert result.values[(r, c, 0)] == cells[f"{col}{r + 3}"], (r, c)


def test_refresh_keeps_items_marks_gone_ones_and_appends_new_ones() -> None:
    old = [Item("East", shared=0), Item("West", shared=1), Item("North", shared=2)]
    source = {"R": ["east", "South", "West", "south"], "V": [1.0, 2.0, 3.0, 4.0]}
    result = compute(
        source,
        rows=["R"],
        values=[("V", "sum")],
        items={"R": old},
        shared_items={"R": ["East", "West", "North"]},
    )
    assert result.items["R"] == (
        Item("east", False, 0),
        Item("West", False, 2),
        Item("North", True, 3),
        Item("South", False, 1),
    )
    assert result.shared_items["R"] == ("east", "South", "West", "North")
    assert [line.members for line in result.row_lines] == [(0,), (1,), (3,), ()]
    assert [result.values[(r, 0, 0)] for r in range(4)] == [1.0, 3.0, 6.0, 10.0]


def test_errors_counts_blanks_and_text() -> None:
    na, div0 = ErrorValue.NA, ErrorValue.DIV0
    source = {
        "R": ["a", "a", "b", "b", "c", "d"],
        "V": [1.0, na, div0, 2.0, None, "x"],
    }
    both = compute(source, rows=["R"], values=[("V", "sum"), ("V", "count")])
    rows = len(both.row_lines)
    sums = [both.values[(r, 0, 0)] for r in range(rows)]
    counts = [both.values[(r, 0, 1)] for r in range(rows)]
    assert sums == [na, div0, None, 0.0, na]  # the first error in record order; a blank cell
    assert counts == [2.0, 2.0, None, 1.0, na]  # a Sum beside it: the total is the first error
    alone = compute(source, rows=["R"], values=[("V", "count")])
    assert alone.values[(rows - 1, 0, 0)] == 5.0  # without a Sum field, the count
    assert not alone.unverified
    cols = compute(
        {**source, "C": ["p"] * 6}, rows=["R"], columns=["C"], values=[("V", "sum"), ("V", "count")]
    )
    assert not cols.unverified  # against a column field's items: captured (pivot_options, fe)


def test_nested_rows_and_columns_lines() -> None:
    source = {
        "A": ["x", "x", "y"],
        "A2": ["x", "x", "y"],
        "B": ["1", "2", "1"],
        "C": ["p", "q", "p"],
        "V": [1.0, 2.0, 4.0],
    }
    result = compute(source, rows=["A", "B"], columns=["A2", "C"], values=[("V", "sum")])
    assert [(line.members, line.kind) for line in result.row_lines] == [
        ((0,), "subtotal"),
        ((0, 0), "item"),
        ((0, 1), "item"),
        ((1,), "subtotal"),
        ((1, 0), "item"),
        ((), "grand"),
    ]
    assert result.column_lines[-1] == Line((), "grand")
    assert [line.kind for line in result.column_lines] == [
        "item", "item", "subtotal", "item", "subtotal", "grand"
    ]  # fmt: skip


def test_dates_sum_as_serials_and_outside_the_subset() -> None:
    source = {"R": ["a", "a"], "D": [dt.datetime(2024, 1, 1), dt.datetime(1900, 1, 2)]}
    result = compute(source, rows=["R"], values=[("D", "sum")])
    assert result.values[(0, 0, 0)] == 45292.0 + 2.0  # 1900-01-02 is 2, as Excel counts
    with pytest.raises(UnsupportedError):
        compute(source, rows=["R"], values=[("D", "median")])
    with pytest.raises(ValueError, match="no source column"):
        compute(source, rows=["Z"], values=[("D", "sum")])


_ORDER_KEYS = [
    "banana", "Apple", "apple", "APPLE", "cherry", "10", "9", 10.0, 9.0, -1.0, 0.5, 100.0,
    dt.datetime(2024, 3, 1), dt.datetime(2023, 12, 31), True, False, ErrorValue.NA,
    ErrorValue.DIV0, ErrorValue.VALUE, None, "Ä", "a", "B", "é", "Zed", " space",
    "_under", "-dash", "1a", "b",
]  # fmt: skip
_ORDER_TEXTS = ["10", "1a", "9", "a", "Ä", "Apple", "B", "banana", "cherry"]
_ORDER_TAIL = [
    "é", "Zed", False, True, ErrorValue.DIV0, ErrorValue.VALUE, ErrorValue.NA,
    dt.datetime(2023, 12, 31), dt.datetime(2024, 3, 1), None,
]  # fmt: skip
_ORDER2_KEYS = [
    "Zebra", "zebra", "co-op", "coop", "o'neil", "oneil", "æ", "ae", "ß", "ss", "Ö",
    "o", "z", "Å", "#text", "(paren)", "1", "01", 1.0, 1.5, -0.001, 1e10,
    dt.datetime(1999, 1, 1), dt.datetime(2030, 6, 15), ErrorValue.NULL, ErrorValue.REF,
    ErrorValue.NAME, ErrorValue.NA, ErrorValue.NUM, True, False, None, "TRUE", "#N/A",
    "Apple ", "apple",
]  # fmt: skip


def _built(keys: list[object], platform: str) -> list[object]:
    result = compute(
        {"K": keys, "V": [1.0] * len(keys)},
        rows=["K"],
        values=[("V", "sum")],
        order="build",
        platform=platform,
    )
    return [item.value for item in result.items["K"]]


@pytest.mark.parametrize(
    ("platform", "texts"),
    [
        ("windows", [" space", "_under", *_ORDER_TEXTS, "-dash"]),
        ("mac", [" space", "_under", "-dash", *_ORDER_TEXTS]),
    ],
)
def test_a_build_sorts_the_items(platform: str, texts: list[str]) -> None:
    """Excel for Windows' build of this field, and Excel for Mac's ascending sort of it, which
    orders it as a build does; they differ only where the platforms' orders of text do."""
    assert _built(_ORDER_KEYS, platform) == [-1.0, 0.5, 9.0, 10.0, 100.0, *texts, *_ORDER_TAIL]


def test_a_build_sorts_the_items_of_another_field() -> None:
    """Excel for Windows' build of a field it was not fitted on. Its record of an empty string
    was written by openpyxl as a cell with no text, which Excel read as a blank (capture
    pivot_blank: empty text is an item of its own), so it is one more blank record here."""
    assert _built(_ORDER2_KEYS, "windows") == [
        -0.001, 1.0, 1.5, 1e10, "#N/A", "#text", "(paren)", "01", "1", "Å", "æ", "ae",
        "apple", "Apple ", "coop", "co-op", "o", "Ö", "oneil", "o'neil", "ß", "ss",
        "TRUE", "z", "Zebra", False, True, ErrorValue.NULL, ErrorValue.REF, ErrorValue.NAME,
        ErrorValue.NUM, ErrorValue.NA, dt.datetime(1999, 1, 1), dt.datetime(2030, 6, 15), None,
    ]  # fmt: skip


def test_a_build_keeps_first_seen_shared_items_and_takes_no_items() -> None:
    result = compute(
        {"K": ["b", "a", "B"], "V": [1.0, 2.0, 3.0]},
        rows=["K"],
        values=[("V", "sum")],
        order="build",
    )
    assert result.shared_items["K"] == ("b", "a")
    assert [(i.value, i.shared) for i in result.items["K"]] == [("a", 1), ("b", 0)]
    assert result.values[(1, 0, 0)] == 4.0  # "b" and "B", one item
    with pytest.raises(ValueError, match="neither"):
        compute({"K": ["a"]}, rows=["K"], values=[], order="build", items={"K": []})
    with pytest.raises(ValueError, match="order"):
        compute({"K": ["a"]}, rows=["K"], values=[], order="sorted")  # type: ignore[arg-type]


_BLANK = Path(__file__).with_name("captures") / "windows" / "pivot_blank.tsv"
_BLANK_MAC = Path(__file__).with_name("captures") / "pivot_blank_mac.tsv"
# The keys as Excel read them: =\"\" and an empty inline string are empty text; a space written as
# <t> </t> without xml:space, as openpyxl writes it, is empty text too (no shared item holds it).
_MIXED = ["x", "", None, "y", "", "(blank)", "", "x"]
_MIXED_EDITED = ["", "w", None, "y", "", "(blank)", "", "x"]
_BLANK_FIRST = ["x", None, "", "y"]
_BLANK_FIRST_EDITED = ["x", "", None, "y"]


def _captured(path: Path, copy: str) -> dict[str, object]:
    """Per pivot: its items (value, missing), its shared items, its sums down the rows."""
    items: dict[str, list[tuple[object, bool]]] = {}
    shared: list[list[object]] = []
    sums: dict[str, list[float]] = {"Mixed": [], "BlankFirst": []}
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("#"):
            continue
        label, kind, where, tag, text = line.split("\t")
        if label != copy:
            continue
        missing = text.endswith(" missing")
        value = None if tag == "m" else ast.literal_eval(text.removesuffix(" missing"))
        if kind == "item":
            items.setdefault(where.split(".")[0], []).append((value, missing))
        elif kind == "shared":
            if where.endswith("[0]"):
                shared.append([])
            shared[-1].append(value)
        elif tag == "n":
            sums["Mixed" if where[0] == "B" else "BlankFirst"].append(value)  # type: ignore[arg-type]
    return {"items": items, "shared": sorted(map(tuple, shared), key=repr), "sums": sums}


def _ours(result: object) -> tuple[list[tuple[object, bool]], tuple[object, ...], list[object]]:
    sums = [result.values[(r, 0, 0)] for r in range(len(result.row_lines))]  # type: ignore[attr-defined]
    return (
        [(i.value, i.missing) for i in result.items["K"]],  # type: ignore[attr-defined]
        result.shared_items["K"],  # type: ignore[attr-defined]
        sums,
    )


def _pivots() -> dict[str, tuple[object, object]]:
    """Each pivot built (Excel for Windows), then refreshed after the probe's edits."""
    out = {}
    for name, keys, edited in (
        ("Mixed", _MIXED, _MIXED_EDITED),
        ("BlankFirst", _BLANK_FIRST, _BLANK_FIRST_EDITED),
    ):
        v = [float(2**k) for k in range(len(keys))]
        built = compute({"K": keys, "V": v}, rows=["K"], values=[("V", "sum")], order="build")
        refreshed = compute(
            {"K": edited, "V": v},
            rows=["K"],
            values=[("V", "sum")],
            items=built.items,
            shared_items=built.shared_items,
        )
        out[name] = (built, refreshed)
    return out


@pytest.mark.parametrize(
    ("path", "copy"),
    [(_BLANK, "built"), (_BLANK, "refreshed"), (_BLANK_MAC, "refreshed")],
)
def test_empty_text_is_an_item_of_its_own(path: Path, copy: str) -> None:
    """Capture pivot_blank: empty text is a text item apart from the blank, first among the text
    in a build, and a refresh keeps it as any other item (Excel for Windows builds and refreshes;
    Excel for Mac refreshes the copy Excel for Windows built)."""
    excel = _captured(path, copy)
    shared = []
    for name, results in _pivots().items():
        items, ours_shared, sums = _ours(results[copy == "refreshed"])
        assert items == excel["items"][name]  # type: ignore[index]
        assert sums == excel["sums"][name]  # type: ignore[index]
        shared.append(ours_shared)
    assert sorted(shared, key=repr) == excel["shared"]


_LINES = Path(__file__).with_name("captures") / "xlio_pivot_lines.json"


def _decoded(v: object) -> object:
    if isinstance(v, dict):
        return dt.datetime.fromisoformat(v["d"]) if "d" in v else ErrorValue(v["e"])
    return v


def _line_cases() -> list[dict[str, object]]:
    return json.loads(_LINES.read_text(encoding="utf-8"))["cases"]


@pytest.mark.parametrize(
    "case", _line_cases(), ids=lambda c: f"{c['suite']}-{c['case']}-{c['platform']}"
)
def test_lines_as_xlio_s_captures_show_excel_refreshing(case: dict) -> None:
    """xlio's pivot captures (subtotals off or at the bottom, grand totals off, tabular form,
    nested rows with columns, data fields beside a column field, sorted fields, average, max
    and min, page fields, hidden items, grouped fields, collapsed items), each platform's: the
    refresh of the table as it was gives Excel's items (a grouped base field's too), shared
    items, lines, values and groups (``tools/pivot_lines_fixture.py``)."""
    g, excel = case["given"], case["excel"]
    result = compute(
        {n: [_decoded(v) for v in col] for n, col in g["source"].items()},
        rows=g["rows"],
        columns=g["columns"],
        values=[tuple(v) for v in g["values"]],
        items={
            n: [Item(_decoded(v), m, s, h, sd) for v, m, s, h, sd in items]
            for n, items in g["items"].items()
        },
        shared_items={n: [_decoded(v) for v in s] for n, s in g["shared_items"].items()},
        fields={n: _field_of(f) for n, f in g["fields"].items()},
        platform=case["platform"],
        pages=g["pages"],
        grand_totals_for_columns=g["row_grand_totals"],  # xlio's names are the file's
        grand_totals_for_rows=g["column_grand_totals"],
    )
    for name, items in excel["items"].items():
        assert [(i.value, i.missing, i.hidden, i.show_details) for i in result.items[name]] == [
            (_decoded(v), m, h, sd) for v, m, h, sd in items
        ]
    for name, shared in excel["shared_items"].items():  # the cache's fields (no added period)
        assert list(result.shared_items[name]) == [_decoded(v) for v in shared]
    assert [[list(x.members), x.kind] for x in result.row_lines] == excel["row_lines"]
    assert [[list(x.members), x.kind] for x in result.column_lines] == excel["column_lines"]
    held = {(r, c, d): _decoded(v) for r, c, d, v in excel["values"]}
    assert result.values == {k: v for k, v in held.items() if v is not None}
    assert {
        n: {"items": list(x.items), "start": x.start, "end": x.end}
        for n, x in result.groups.items()
    } == {
        n: {"items": x["items"], "start": _decoded(x["start"]), "end": _decoded(x["end"])}
        for n, x in excel["groups"].items()
    }


def _field_of(f: dict) -> Field:
    grouping = f.get("grouping")
    if grouping is not None:
        grouping = Grouping(
            grouping["base"],
            grouping["by"],
            _decoded(grouping["start"]),  # type: ignore[arg-type]
            _decoded(grouping["end"]),  # type: ignore[arg-type]
            grouping["interval"],
        )
    return Field(**{**f, "grouping": grouping})


_GROUPS = Path(__file__).with_name("captures") / "pivot_groups.json"
_PRESETS = {
    "mac": xlformat.RegionalSettings.EN_US_MAC,
    "windows": xlformat.RegionalSettings.EN_US_WINDOWS,
}


def _grouped(f: dict, given: bool) -> tuple[list[str], object, object]:
    start = _decoded(f["start"]) if given or not f["auto_start"] else None
    end = _decoded(f["end"]) if given or not f["auto_end"] else None
    values = [_decoded(v) for v in f["values"]]
    result = compute(
        {"B": values, "V": [1.0] * len(values)},
        rows=["G"],
        values=[("V", "sum")],
        order="build",
        fields={"G": Field(grouping=Grouping("B", f["by"], start, end, f["interval"]))},
        regional_settings=_PRESETS[f["platform"]],
    )
    g = result.groups["G"]
    return list(g.items), g.start, g.end


@pytest.mark.parametrize(
    "f",
    json.loads(_GROUPS.read_text(encoding="utf-8"))["fields"],
    ids=lambda f: f"{f['file']}-{f['field']}",
)
def test_groups_as_excel_writes_them(f: dict) -> None:
    """Every field Excel grouped by ranges or periods in the grouping captures (Excel for Mac
    and Excel for Windows, ``tools/pivot_groups_fixture.py``): its texts from its bounds, in
    the regional preset's short date, and its automatic bounds from its values."""
    texts, _, _ = _grouped(f, given=True)
    assert texts == f["excel"]
    _, start, end = _grouped(f, given=False)
    assert (start, end) == (_decoded(f["start"]), _decoded(f["end"]))


def test_a_value_falls_in_its_group() -> None:
    """Groups are half-open, the end in the last; past a fixed end, ``>`` (n_range)."""
    result = compute(
        {"N": [3.0, 10.0, 61.25, 70.0, 50.0, -1.0], "V": [1.0, 2.0, 4.0, 8.0, 16.0, 32.0]},
        rows=["N"],
        values=[("V", "sum")],
        order="build",
        fields={"N": Field(grouping=Grouping("N", "range", 0.0, 60.0, 25.0))},
    )
    assert result.groups["N"].items == ("<0", "0-25", "25-50", "50-75", ">75")
    shown = {result.items["N"][line.members[0]].value: result.values[(r, 0, 0)]
             for r, line in enumerate(result.row_lines[:-1])}  # fmt: skip
    assert shown == {"<0": 32.0, "0-25": 3.0, "50-75": 16.0, ">75": 12.0}
    late = compute(
        {"D": [dt.datetime(2024, 9, 30, 0, 0, 1)], "V": [1.0]},
        rows=["D"],
        values=[("V", "sum")],
        order="build",
        fields={"D": Field(grouping=Grouping("D", "months", None, dt.datetime(2024, 9, 30)))},
        platform="windows",
    )
    assert late.items["D"][late.row_lines[0].members[0]].value == ">9/30/2024"


def _refreshed(by: str, before: list[dt.datetime], after: list[dt.datetime]) -> list[str]:
    fields = {"D": Field(grouping=Grouping("D", by))}  # type: ignore[arg-type]
    built = compute({"D": before}, rows=["D"], values=[], order="build", fields=fields)
    again = compute(
        {"D": after}, rows=["D"], values=[], fields=fields,
        items=built.items, shared_items=built.shared_items,
    )  # fmt: skip
    return [str(i.value) for i in again.items["D"]]


def test_a_refresh_keeps_the_texts_it_still_has() -> None:
    """Surviving texts keep their places, new ones follow in the groups' order (g_y); a months
    field keeps calendar order (g_m, both platforms)."""
    years = [dt.datetime(y, 6, 1) for y in (2023, 2024, 2025)]
    wider = [dt.datetime(y, 6, 1) for y in (2022, 2023, 2024, 2025, 2026)]
    got = _refreshed("years", years, wider)  # the bounds moved: the old < and > texts gone
    assert got == ["2023", "2024", "2025", "<6/1/2022", "2022", "2026", ">6/2/2026"]
    months = _refreshed("months", years, wider)
    assert months[1:13] == ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep",
                            "Oct", "Nov", "Dec"]  # fmt: skip


_PG = {
    "windows": Path(__file__).with_name("captures") / "windows" / "pivot_groups.tsv",
    "mac": Path(__file__).with_name("captures") / "pivot_groups_mac.tsv",
}


def _template(case: str) -> list[tuple[str, Grouping, list[Item], list[str]]]:
    """Each row field of the template: its name, grouping, and items and texts before."""
    import html
    import re
    import xml.etree.ElementTree as ET
    import zipfile

    from capture.pivot_groups_probe import TEMPLATES

    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(TEMPLATES / f"{case}.xlsx") as z:
        cache = ET.fromstring(z.read("xl/pivotCache/pivotCacheDefinition1.xml"))
        part = next(
            n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        )
        table = ET.fromstring(z.read(part))
    cfs = cache.findall(".//m:cacheField", ns)
    names = [f.get("name") or "" for f in cfs]
    pfs = table.findall("m:pivotFields/m:pivotField", ns)
    out = []
    for rf in table.iterfind("m:rowFields/m:field", ns):
        x = int(rf.get("x") or 0)
        group = cfs[x].find("m:fieldGroup", ns)
        assert group is not None
        pr = group.find("m:rangePr", ns)
        assert pr is not None
        a = pr.attrib
        texts = [html.unescape(i.get("v") or "") for i in group.iterfind("m:groupItems/*", ns)]
        dates = "groupBy" in a

        def bound(key: str, auto: str, a: dict = a, dates: bool = dates) -> object:
            if a.get(auto) != "0":
                return None
            return dt.datetime.fromisoformat(a[key]) if dates else float(a[key])

        grouping = Grouping(
            names[int(group.get("base") or 0)],
            a.get("groupBy", "range"),  # type: ignore[arg-type]
            bound("startDate" if dates else "startNum", "autoStart"),  # type: ignore[arg-type]
            bound("endDate" if dates else "endNum", "autoEnd"),  # type: ignore[arg-type]
            float(a.get("groupInterval", 1)),
        )
        xs = [int(i.get("x") or 0) for i in pfs[x].iterfind("m:items/m:item", ns) if i.get("x")]
        out.append((names[x], grouping, [Item(texts[k], False, k) for k in xs], texts))
    return out


def _excel_groups(platform: str, case: str) -> tuple[list[tuple[str, float]], dict[str, list[str]]]:
    """Excel's lines (label, sum) top to bottom, and the group texts it wrote per field."""
    labels: dict[int, str] = {}
    sums: dict[int, float] = {}
    texts: dict[str, list[str]] = {}
    for line in _PG[platform].read_text(encoding="utf-8").splitlines():
        if line.startswith("#"):
            continue
        c, kind, where, tag, value = line.split("\t")
        if c != case:
            continue
        if kind == "group":
            texts[where] = ast.literal_eval(value)[1]
        elif kind == "cell":
            row = int(where[1:])
            v = ast.literal_eval(value)
            if where[0] == "A":
                labels[row] = str(int(v)) if tag == "n" else str(v)
            elif where[0] == "B" and tag == "n":
                sums[row] = v
    return [(labels[r], sums[r]) for r in sorted(labels) if r in sums], texts


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(
    "case", ["g_d", "g_d7", "h_d7_fix", "g_m", "g_q", "g_y", "g_my_range", "n10", "n_range"]
)
def test_each_value_falls_in_excel_s_group(platform: str, case: str) -> None:
    """Capture pivot_groups (both platforms): grouped pivots refreshed over 24 records chosen on
    the groups' edges, each Amount a power of two of its own, so each group's sum names the
    records Excel put in it: the texts, the lines in order and every sum."""
    from capture.pivot_groups_probe import RECORDS

    template = _template(case)
    columns = dict(
        zip(("Date", "Short", "Num", "Amount"), map(list, zip(*RECORDS, strict=True)), strict=True)
    )
    result = compute(
        columns,
        rows=[name for name, _, _, _ in template],
        values=[("Amount", "sum")],
        items={name: items for name, _, items, _ in template},
        shared_items={name: texts for name, _, _, texts in template},
        fields={name: Field(grouping=g) for name, g, _, _ in template},
        regional_settings=_PRESETS[platform],
    )
    lines, excel_texts = _excel_groups(platform, case)
    assert {n: list(g.items) for n, g in result.groups.items()} == excel_texts
    ours = []
    for k, line in enumerate(result.row_lines):
        if line.members:
            name = template[len(line.members) - 1][0]
            label = str(result.items[name][line.members[-1]].value)
        else:
            label = "Grand Total"
        ours.append((label, result.values[(k, 0, 0)]))
    assert ours == lines


_PO = {
    "windows": Path(__file__).with_name("captures") / "windows" / "pivot_options.tsv",
    "mac": Path(__file__).with_name("captures") / "pivot_options_mac.tsv",
}


def _po_rows(platform: str) -> list[str]:
    lines = _PO[platform].read_text(encoding="utf-8").splitlines()
    return [line for line in lines if not line.startswith("#")]


def test_pivot_options_is_the_same_on_both_platforms() -> None:
    """Capture pivot_options: Excel for Windows' and Excel for Mac's refreshes of every case hold
    the same cells, items, fields and lines."""
    assert _po_rows("windows") == _po_rows("mac")


def _po_template(base: str) -> tuple[dict[str, list[Item]], dict[str, list[object]]]:
    """A base's items and shared items as Excel built them."""
    import re
    import xml.etree.ElementTree as ET
    import zipfile

    from capture.pivot_options_probe import TEMPLATES, fields_of

    names = fields_of(base)

    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(TEMPLATES / f"{base}.xlsx") as z:
        cache = ET.fromstring(z.read("xl/pivotCache/pivotCacheDefinition1.xml"))
        part = next(
            n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)
        )
        table = ET.fromstring(z.read(part))

    def typed(x: ET.Element) -> object:
        tag, v = x.tag.split("}")[1], x.get("v") or ""
        if tag == "n":
            return float(v)
        if tag == "d":
            return dt.datetime.fromisoformat(v)
        if tag == "b":
            return v == "1"
        return None if tag == "m" else v

    shared = [
        [typed(x) for x in f.iterfind("m:sharedItems/*", ns)]
        for f in cache.iterfind(".//m:cacheField", ns)
    ]
    items = {}
    for k, pf in enumerate(table.iterfind("m:pivotFields/m:pivotField", ns)):
        xs = [int(i.get("x") or 0) for i in pf.iterfind("m:items/m:item", ns) if i.get("x")]
        if xs:
            items[names[k]] = [Item(shared[k][x], False, x) for x in xs]
    return items, {names[k]: v for k, v in enumerate(shared) if v}


_SHOW_AS = FILE_SHOW_AS
_FUNCTION = FILE_SUBTOTALS
_DATA_FUNCTION = FILE_DATA_FUNCTIONS


def _po_source(base: str, rewrite: str | None = None) -> dict[str, list[object]]:
    """A base's records, or those written over them, as compute takes them: formulas the probe
    writes as their errors, numbers as floats."""
    from capture.pivot_options_probe import RECORDS, REWRITES, SOURCES, fields_of

    errors = {"=NA()": ErrorValue.NA, "=1/0": ErrorValue.DIV0}
    records = REWRITES[rewrite] if rewrite else SOURCES.get(base, RECORDS)

    def number(v: object) -> object:
        if isinstance(v, str):
            return errors.get(v, v)
        return float(v) if isinstance(v, int) and not isinstance(v, bool) else v

    columns: dict[str, list[object]] = {name: [] for name in fields_of(base)}
    for record in records:
        for name, v in zip(columns, record, strict=True):
            columns[name].append(number(v) if name == "Amount" or not isinstance(v, str) else v)
    return columns


def _po_compute(case: str) -> tuple[object, int, tuple[str, int] | None]:
    """compute over a case of capture pivot_options: the result, its number of data fields and
    the values field's place where the case moves it."""
    from capture.pivot_options_probe import BASES, CASES, NEXT, PREV

    base, changes = CASES[case]
    spec: dict[str, list[object]] = BASES[base]
    data = [DataField("Amount", v["function"]) for v in spec["values"]]
    fields: dict[str, dict[str, object]] = {}
    place = None
    rewrite = None
    for kind, *args in changes:
        if kind == "records":
            rewrite = args[0]
        elif kind == "show":
            d, form, base_field, base_item = args
            item = {PREV: "previous", NEXT: "next"}.get(base_item, base_item)
            data[d] = DataField("Amount", data[d].function, _SHOW_AS[form], base_field, item)
        elif kind == "data_function":
            d, function = args
            data[d] = DataField("Amount", _DATA_FUNCTION[function])
        elif kind == "values_at":
            place = (args[0], args[1])
        elif kind in ("subtotals", "sum_beside_default"):
            functions = args[1] if kind == "subtotals" else ["sum"]
            fields.setdefault(args[0], {})["subtotals"] = tuple(_FUNCTION[f] for f in functions)
        elif kind == "bottom":
            fields.setdefault(args[0], {})["subtotal_top"] = False
        else:
            name, direction, d, at = args
            fields.setdefault(name, {}).update(
                sort=direction, sort_by=d, sort_at=dict([at]) if at else None
            )
    items, shared = _po_template(base)
    axes = [*spec["rows"], *spec["columns"]]
    result = compute(
        _po_source(base, rewrite),
        rows=spec["rows"],
        columns=spec["columns"],
        values=data,
        items={n: items[n] for n in axes},
        shared_items={n: shared[n] for n in axes},
        fields={n: Field(**f) for n, f in fields.items()},
        values_axis=place[0] if place else "columns",
        values_position=place[1] if place else None,
    )
    return result, len(data), place


def _po_excel(case: str, platform: str) -> tuple[dict[str, list[tuple[str, tuple[int, ...], int]]],
                                                 dict[tuple[int, int], object]]:  # fmt: skip
    """Excel's row and column items (type, members with the values field's, data field) and
    the cells of a case."""
    import re

    lines: dict[str, list[tuple[str, tuple[int, ...], int]]] = {"rowItems": [], "colItems": []}
    cells: dict[tuple[int, int], object] = {}
    previous: tuple[int, ...] = ()
    for row in _po_rows(platform):
        name, kind, where, attrs, value = row.split("\t")
        if name != case:
            continue
        if kind == "cell":
            m = re.fullmatch(r"([A-Z]+)(\d+)", where)
            assert m is not None
            column = 0
            for ch in m[1]:
                column = column * 26 + ord(ch) - 64
            cells[(int(m[2]), column)] = ast.literal_eval(value)
        elif kind in lines:
            at = json.loads(attrs)
            xs = tuple(ALL_ITEMS if x == 1048832 else x for x in ast.literal_eval(value))
            members = (*previous[: int(at.get("r", 0))], *xs)
            previous = members
            kind_of = at.get("t", "data")
            members = () if kind_of == "grand" else members
            lines[kind].append((kind_of, members, int(at.get("i", 0))))
    return lines, cells


def _po_ours(lines: tuple[Line, ...]) -> list[tuple[str, tuple[int, ...]]]:
    """Our lines as Excel types them: a parent's line above its children is a data line."""
    out = []
    back = {ours: file for file, ours in _FUNCTION.items()}
    for k, line in enumerate(lines):
        m = line.members
        after = lines[k + 1].members if k + 1 < len(lines) else ()
        above = bool(m) and m[-1] >= 0 and len(after) > len(m) and after[: len(m)] == m
        if line.kind == "grand":
            out.append(("grand", ()))
        else:
            kind = "data" if line.kind == "item" or above else back.get(line.function, "default")
            out.append((kind, m))
    return out


def _po_split(
    items: list[tuple[str, tuple[int, ...], int]], at: int | None
) -> list[tuple[str, tuple[int, ...], int]]:
    """Excel's items without the values field's member (at ``at``), each with its data field;
    a line ending where the values field would come is a label line (data field -1)."""
    out = []
    for kind, m, i in items:
        if at is not None and kind != "grand":
            if len(m) > at:
                i = i if m[at] == ALL_ITEMS else m[at]
                m = (*m[:at], *m[at + 1 :])
            elif len(m) == at and kind == "data" and at:
                i = -1
        out.append((kind, m, i))
    return out


_PO_REFUSED = {
    "cc_diff_region_prev", "cc_run_region", "cc_of_region_0", "cc_diff_region_0",
    "cc_pdiff_region_next", "cc_rank_region", "cc_parent_region", "cc_run_pct_region",
    "cc_count_run_region", "e4_fn_parent_year", "e4_inner_parent_row", "e4_inner_parent_col",
}  # fmt: skip
"""Cases compute refuses: shown relative to a column field with subtotals beside two data
fields, where Excel's subtotal columns mix the data fields (North's Count total adds East's Sum
total in a running total); and percent of the parent row or column total on the innermost field's
subtotals by function, which Excel divides by the next item's total (the last item's by the grand
total)."""


def _po_cases() -> list[str]:
    from capture.pivot_options_probe import CASES

    return list(CASES)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _po_cases())
def test_pivot_options_lines_and_values(case: str, platform: str) -> None:
    """Capture pivot_options: compute gives Excel's lines, in order, and every value, bit for
    bit: values shown as another value, subtotals by function, fields sorted by values, the
    values field's place, the data fields' functions, errors among the records."""
    if case in _PO_REFUSED:
        with pytest.raises(UnsupportedError):
            _po_compute(case)
        return
    from capture.pivot_options_probe import BASES

    result, n, place = _po_compute(case)
    spec = BASES[_po_case_base(case)]
    on, at = place or ("columns", len(spec["columns"]))
    lines, cells = _po_excel(case, platform)
    for name, excel_items in _po_items(case, platform).items():
        if name in result.items:
            assert [(_po_file_value(i.value), i.missing) for i in result.items[name]] == excel_items
    rows = _po_split(lines["rowItems"], at if n > 1 and on == "rows" else None)
    columns = _po_split(lines["colItems"], at if n > 1 and on == "columns" else None)
    ours = {"rows": _po_ours(result.row_lines), "columns": _po_ours(result.column_lines)}
    assert ours["rows"] == list(dict.fromkeys((k, m) for k, m, _ in rows))
    if spec["columns"]:
        assert ours["columns"] == list(dict.fromkeys((k, m) for k, m, _ in columns))
    first_row = max(r for r, _ in cells) - len(rows) + 1
    first_column = max(c for _, c in cells) - len(columns) + 1
    for y, (kind, m, i) in enumerate(rows):
        r = ours["rows"].index((kind, m))
        for x, (ckind, cm, ci) in enumerate(columns):
            c = ours["columns"].index((ckind, cm)) if spec["columns"] else 0
            d = i if on == "rows" else ci
            if d < 0:  # a label line above the values field's lines: no values
                assert cells.get((first_row + y, first_column + x)) is None
                continue
            value = result.values[(r, c, d)]
            got = str(value) if isinstance(value, ErrorValue) else value
            assert got == cells.get((first_row + y, first_column + x)), (y, x, r, c, d)


def _po_file_value(value: object) -> object:
    """A value as the capture's items hold it: the file's ``v`` text."""
    if isinstance(value, bool):
        return "1" if value else "0"
    if isinstance(value, float):
        return str(int(value)) if value.is_integer() else repr(value)
    if isinstance(value, dt.datetime):
        return value.isoformat()
    return value


def _po_items(case: str, platform: str) -> dict[str, list[tuple[object, bool]]]:
    """Each axis field's items as Excel saved them: the shared item's text, and missing."""
    out = {}
    for row in _po_rows(platform):
        name, kind, where, attrs, value = row.split("\t")
        if name == case and kind == "field" and "axis" in json.loads(attrs):
            items = ast.literal_eval(value)
            out[where] = [(v, flags.get("m") == "1") for v, flags in items if "t" not in flags]
    return out


def _po_case_base(case: str) -> str:
    from capture.pivot_options_probe import CASES

    return CASES[case][0]


@pytest.mark.parametrize(
    ("chosen", "present", "moved"),
    [("B", "ACD", "C"), ("C", "ABD", "D"), ("D", "ABC", "A"), ("A", "D", "D"), ("B", "B", "B")],
)
def test_a_chosen_page_item_gone_gives_way_to_the_next_with_records(
    chosen: str, present: str, moved: str
) -> None:
    """The next item with records in item order, wrapping, never all of them (xlio's capture
    pivot_page_formats, cases leave_*: B to C, the last to the first, past two gone ones)."""
    old = [Item(v, False, k) for k, v in enumerate("ABCD")]
    source = {"Page": list(present), "Row": ["r"] * len(present),
              "V": [float(2**k) for k in range(len(present))]}  # fmt: skip
    result = compute(
        source,
        rows=["Row"],
        values=[("V", "sum")],
        items={"Page": old},
        shared_items={"Page": list("ABCD")},
        pages={"Page": "ABCD".index(chosen)},
    )
    assert result.values[(0, 0, 0)] == source["V"][present.index(moved)]


def test_all_items_stands_for_the_outer_members_of_inner_subtotals() -> None:
    """The innermost field's subtotals by function: one line per item and function after every
    group, the outer members ALL_ITEMS (capture pivot_options, c1_sub_inner)."""
    result = compute(
        {"G": ["g"] * 3, "R": ["e", "w", "e"], "P": ["a", "a", "b"], "V": [1.0, 2.0, 4.0]},
        rows=["G"],
        columns=["R", "P"],
        values=[("V", "sum")],
        fields={"P": Field(subtotals=("sum", "max"))},
    )
    inner = [line for line in result.column_lines if line.members[:1] == (ALL_ITEMS,)]
    assert [(line.members, line.function) for line in inner] == [
        ((ALL_ITEMS, 0), "sum"), ((ALL_ITEMS, 0), "max"), ((ALL_ITEMS, 1), "sum"),
        ((ALL_ITEMS, 1), "max"),
    ]  # fmt: skip


def test_a_count_total_over_an_error_is_verified_where_captured() -> None:
    """Capture pivot_options' 16 cases over records holding errors (base fe) check a Count total
    over them beside a sum against a column field's items and the grand total column, for row
    parents, leaf rows and the grand total: none is left unverified."""
    from capture.pivot_options_probe import CASES

    cases = [case for case, (base, _) in CASES.items() if base == "fe" and case != "fe_functions"]
    assert len(cases) == 16  # every case of base fe but the one without a count
    for case in cases:
        result, _, _ = _po_compute(case)
        assert not result.unverified, case


def test_a_count_total_over_an_error_against_a_column_parent_is_verified() -> None:
    """Capture pivot_options' base e4 (two column fields, Count beside Sum over errors) checks a
    Count total against a column parent's subtotal: no captured case of it is left unverified."""
    from capture.pivot_options_probe import CASES

    for case in [c for c, (base, _) in CASES.items() if base == "e4" and c not in _PO_REFUSED]:
        result, _, _ = _po_compute(case)
        assert not result.unverified, case


def test_a_count_subtotal_by_function_over_an_error_without_a_sum_is_unverified() -> None:
    """Without a sum data field, a ``count`` subtotal by function beside count numbers alone is
    not captured over an error (``pivot_values_first`` has the others), and says so."""
    source = {"R": ["a", "a", "b"], "P": ["x", "y", "x"], "V": [1.0, ErrorValue.NA, 2.0]}
    result = compute(
        source,
        rows=["R", "P"],
        values=[("V", "count")],
        fields={"R": Field(subtotals=("count", "count_numbers"))},
    )
    flagged = {r for r, _, _ in result.unverified}
    assert flagged
    assert "count" in {result.row_lines[r].function for r in flagged}


@pytest.mark.parametrize(
    ("given", "message"),
    [
        ({"columns": ["R"]}, "'R' is in two places"),
        ({"pages": {"C": 2}, "items": {"C": [Item("x"), Item("y")]}}, "shows item 2, of 2"),
        ({"pages": {"C": -1}, "items": {"C": [Item("x"), Item("y")]}}, "shows item -1, of 2"),
        ({"fields": {"R": Field(sort="down")}}, "no sort 'down'"),
        ({"fields": {"R": Field(form="wide")}}, "no form 'wide'"),
        ({"fields": {"R": Field(sort="ascending", sort_by=1)}}, "by data field 1, of 1"),
        ({"fields": {"R": Field(sort="ascending", sort_by=-1)}}, "by data field -1, of 1"),
        ({"fields": {"R": Field(sort="ascending", sort_by=0, sort_at={"C": 0})}}, "on no axis"),
        ({"fields": {"Y": Field(grouping=Grouping("Day", "years"))}}, "'Y' groups 'Day'"),
    ],
)
def test_what_would_be_dropped_without_a_word_is_refused(given: Any, message: str) -> None:
    source = {"R": ["a", "b"], "C": ["x", "y"], "V": [1.0, 2.0]}
    with pytest.raises(ValueError, match=message):
        compute(source, **({"rows": ["R"], "values": [("V", "sum")]} | given))


def test_columns_of_different_lengths_are_refused_wherever_they_are() -> None:
    with pytest.raises(ValueError, match="differ in length"):
        compute({"R": ["a", "b"], "V": [1.0, 2.0], "Z": [1.0]}, rows=["R"], values=[("V", "sum")])


def test_settings_of_an_unknown_field_are_refused() -> None:
    source = {"R": ["a", "b"], "V": [1.0, 2.0]}
    given: Any = {"rows": ["R"], "values": [("V", "sum")]}
    with pytest.raises(UnsupportedError, match="settings of 'Q'"):
        compute(source, **given, fields={"Q": Field(sort="descending")})
    with pytest.raises(UnsupportedError, match="shared items of 'Q'"):
        compute(source, **given, shared_items={"Q": ["a"]})
