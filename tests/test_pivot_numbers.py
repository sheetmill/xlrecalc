"""``GETPIVOTDATA`` with a number for a group of dates (captures ``pivot_numbers``).

``tests/captures/pivot_number_books`` holds the copies Excel for Windows saved: each pivot table
refreshed, the formulas asked in ``Data!H``, and in ``Pivot!D`` those Excel wrote itself when a
person's keys pointed at the table's cells.
"""

from __future__ import annotations

import ast
import dataclasses
import datetime as dt
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest
import xlformat

import xlrecalc
from tests import test_pivot_citem as citem
from xlrecalc import UnsupportedError
from xlrecalc.pivot import Field, Grouping, Item, PivotResult, compute

CAPTURES = Path(__file__).parent / "captures"
BOOKS = sorted((CAPTURES / "pivot_number_books").glob("*.xlsx"))
FILES = {
    "windows": CAPTURES / "windows" / "pivot_numbers.tsv",
    "mac": CAPTURES / "pivot_numbers_mac.tsv",
    "german windows": CAPTURES / "windows" / "german_pivot_numbers.tsv",
    "german mac": CAPTURES / "german_pivot_numbers_mac.tsv",
}
BEFORE = {"g_d", "g_q", "g_y"}
"""The tables with no date before the first group where Excel answers ``"<"`` with the first
group; elsewhere, and here, it is ``#REF!`` (QUIRKS.md)."""


def _rows(name: str, kind: str) -> list[list[str]]:
    lines = FILES[name].read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return [row for row in rows if row[1] == kind]


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("path", BOOKS, ids=lambda p: p.stem)
def test_a_number_finds_the_group_excel_finds(path: Path, platform: str) -> None:
    book = xlrecalc.load(path, platform=platform, recalc_on_load="full")
    asked = [row for row in _rows(platform, "get") if row[0] == path.stem]
    assert asked
    for k, (_, _, formula, _, value) in enumerate(asked, 2):
        assert (book.formula(f"Data!H{k}") or "").replace(" ", "") == "=" + formula.replace(" ", "")
        got = book.value(f"Data!H{k}")
        same = str(got) == str(ast.literal_eval(value))
        assert same != ('"<"&' in formula and path.stem in BEFORE), (formula, got, value)
    assert not book.report.unsupported


def test_the_formulas_excel_writes_are_computed() -> None:
    kept = {}
    for path in BOOKS:
        book = xlrecalc.load(path, recalc_on_load="full")
        kept |= {(path.stem, cell): book.value(f"Pivot!{cell}") for cell in ("D4", "D5", "D6")}
    written = _rows("windows", "pointed")
    assert len(written) == 3 * len(BOOKS)
    assert sum("GETPIVOTDATA" in row[3] for row in written) >= 27
    for case, _, cell, formula, value in written:
        assert kept[case, cell] == ast.literal_eval(value), (case, formula)


def test_the_platforms_and_a_german_excel_find_the_same() -> None:
    held = {name: [(r[0], r[2], r[4]) for r in _rows(name, "get")] for name in FILES}
    assert held["windows"] == held["mac"]
    assert held["german windows"] == held["german mac"]


GROUPED = {  # each capture's settings (a region, what the run states over it), and the Mac's file
    "pivot_numbers": ("en-US", {}, "pivot_numbers_mac"),
    "german_pivot_numbers": ("de-DE", {}, "german_pivot_numbers_mac"),
    "spanish_hours": ("es-ES", {}, "spanish_hours_mac"),
    "mexican_hours": ("es-MX", {}, "mexican_hours_mac"),
    "german_one_digit_hours": ("de-DE", {"time": "h:mm:ss"}, None),  # Windows alone
    "english_24_hours": ("en-US", {"time": "hh:mm:ss"}, None),
    "german_kept_groups": ("de-DE", {}, "german_kept_groups_mac"),
}


def _held(suite: str, platform: str) -> list[list[str]]:
    name = f"windows/{suite}" if platform == "windows" else GROUPED[suite][2]
    lines = (CAPTURES / f"{name}.tsv").read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if not line.startswith("#")]


GROUP_CASES = [
    (suite, platform, case)
    for suite, (_, _, mac) in GROUPED.items()
    for platform in (("mac", "windows") if mac else ("windows",))
    for case in dict.fromkeys(row[0] for row in _held(suite, platform) if row[1] == "group")
]


@pytest.mark.parametrize(("suite", "platform", "case"), GROUP_CASES)
def test_compute_refreshes_the_groups_as_excel_does(
    suite: str, platform: str, case: str, tmp_path: Path
) -> None:
    """The texts of every grouped field, the lines and totals shown, and the items that kept their
    place or stayed hidden, from the workbook as it was before Excel's refresh."""
    pytest.importorskip("openpyxl")
    from capture import german_probe
    from capture import pivot_numbers_probe as probe
    from capture.pivot_groups_probe import RECORDS

    tag, stated, _ = GROUPED[suite]
    path = tmp_path / f"{case}.xlsx"
    german_probe._file(case, path, probe.HOURS["german_kept" if case in probe.KEPT else "spanish"])
    with zipfile.ZipFile(path) as z:
        cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode("utf-8")
    read = re.search(r'<worksheetSource [^>]*ref="A1:([A-D])(\d+)"', cache)
    assert read is not None
    fields = re.findall(r'<cacheField name="([^"]+)"', cache)[: "ABCD".index(read[1]) + 1]
    records = zip(*RECORDS[: int(read[2]) - 1], strict=True)
    source = {name: list(column) for name, column in zip(fields, records, strict=False)}
    settings = xlformat.RegionalSettings(tag, **stated)
    result, _, _ = citem.compute_file(path, source, platform=platform, regional_settings=settings)

    held = [row for row in _held(suite, platform) if row[0] == case]
    groups = {f[2]: ast.literal_eval(f[4])[1] for f in held if f[1] == "group"}
    assert {name: list(g.items) for name, g in result.groups.items()} == groups
    cells = {f[2]: ast.literal_eval(f[4]) for f in held if f[1] == "cell"}
    field = next(f[2] for f in held if f[1] == "row_field")
    last = len(result.row_lines) - 1
    labels = [result.items[field][x.members[-1]].value for x in result.row_lines[:last]]
    assert labels == [cells[f"A{r}"] for r in range(4, 4 + last)]
    values = [result.values[(k, 0, 0)] for k in range(last + 1)]
    assert values == [cells[f"B{r}"] for r in range(4, 5 + last)]
    for row in held:
        if row[1] == "items":
            texts = [groups[field][at] for at, _ in ast.literal_eval(row[4])]
            hidden = [h for _, h in ast.literal_eval(row[4])]
            assert [i.value for i in result.items[field]] == texts
            assert [i.hidden for i in result.items[field]] == hidden


DAYS = [dt.datetime(2023, m, d) for m, d in ((1, 5), (2, 7), (3, 9), (8, 2), (12, 30))]
MONTHS = {"D": DAYS, "V": [1.0, 2.0, 4.0, 8.0, 16.0]}


def _months(sort: str, **given: Any) -> PivotResult:
    fields = {"M": Field(grouping=Grouping("D", "months"), sort=sort)}  # type: ignore[arg-type]
    return compute(MONTHS, values=[("V", "sum")], fields=fields, **{"rows": ["M"], **given})


@pytest.mark.parametrize("texts", [True, False], ids=["shared_items", "no shared_items"])
@pytest.mark.parametrize("sort", ["manual", "moved", "ascending", "descending"])
def test_a_hidden_month_stays_hidden_whatever_the_order(sort: str, texts: bool) -> None:
    """In refreshes in a row, each given the last one's items, over dates that move both ends."""
    by = "manual" if sort == "moved" else sort
    result = _months(by, order="build")
    items = [dataclasses.replace(i, hidden=i.value == "Feb") for i in result.items["M"]]
    if sort == "moved":
        items.insert(0, items.pop([i.value for i in items].index("Aug")))
    order = [i.value for i in items if i.value[0] not in "<>"]
    shared = result.shared_items["M"]
    for start in (3, 2, 1):  # January's day, and so the first group's text
        source = {**MONTHS, "D": [dt.datetime(2023, 1, start), *DAYS[1:]]}
        given = {"shared_items": {"M": shared}} if texts else {}
        result = compute(
            source, rows=["M"], values=[("V", "sum")], items={"M": items},
            fields={"M": Field(grouping=Grouping("D", "months"), sort=by)}, **given,
        )  # fmt: skip
        items, shared = list(result.items["M"]), result.shared_items["M"]
        assert [i.value for i in items if i.hidden] == ["Feb"]
        assert [i.value for i in items if i.value[0] not in "<>"] == order
        assert {i.value for i in items} >= {f"<1/{start}/2023", ">12/31/2023"}
        assert result.values[(len(result.row_lines) - 1, 0, 0)] == 29.0


@pytest.mark.parametrize("sort", ["manual", "ascending", "descending"])
def test_a_page_of_a_month_stays_that_month(sort: str) -> None:
    """The item a report filter shows, given by its place among items in the cache's order."""
    items = _months("manual", order="build").items["M"]
    at = [i.value for i in items].index("Mar")
    result = _months(sort, rows=[], items={"M": list(items)}, pages={"M": at})
    assert result.values[(0, 0, 0)] == 4.0


def _own(items: list[Item], sort: str = "manual", **given: Any) -> PivotResult:
    """A refresh under en-US of a field that groups its own column ``D`` by months."""
    return compute(
        MONTHS, rows=["D"], values=[("V", "sum")], items={"D": items},
        fields={"D": Field(grouping=Grouping("D", "months"), sort=sort)}, **given,  # type: ignore[arg-type]
    )  # fmt: skip


def _german(hidden: str = "") -> list[Item]:
    """The items of such a field as a German Excel's file holds them."""
    fields = {"D": Field(grouping=Grouping("D", "months"))}
    german = compute(
        MONTHS, rows=["D"], values=[("V", "sum")], order="build", fields=fields,
        regional_settings=xlformat.RegionalSettings("de-DE"),
    )  # fmt: skip
    return [dataclasses.replace(i, hidden=i.value == hidden) for i in german.items["D"]]


@pytest.mark.parametrize("held", ["dates", "texts", "neither"])
@pytest.mark.parametrize("order", ["manual", "moved", "ascending", "descending"])
def test_a_german_file_s_months_on_their_own_column(order: str, held: str) -> None:
    """A hidden month stays hidden under en-US, whichever shared items the caller has."""
    items = _german("Mrz")
    texts = [i.value for i in items]
    if order == "moved":
        items.insert(1, items.pop(texts.index("Aug")))
    elif order != "manual":  # as a sorted field's file holds them
        items = [*items[1:-1], items[0], items[-1]][:: 1 if order == "ascending" else -1]
    given: dict[str, Any] = {"dates": {"D": DAYS}, "texts": {"D": texts}}
    shared = {} if held == "neither" else {"shared_items": given[held]}
    result = _own(items, "manual" if order == "moved" else order, **shared)
    assert [i.value for i in result.items["D"] if i.hidden] == ["Mar"]
    english = dict(zip(texts[1:-1], result.groups["D"].items[1:-1], strict=True))
    wanted = [english[i.value] for i in items if i.value in english]
    assert [i.value for i in result.items["D"] if i.value in english.values()] == wanted
    last = len(result.row_lines) - 1
    shown = {
        result.items["D"][line.members[-1]].value: result.values[(k, 0, 0)]
        for k, line in enumerate(result.row_lines[:last])
    }
    assert shown == {"Jan": 1.0, "Feb": 2.0, "Aug": 8.0, "Dec": 16.0}
    assert result.values[(last, 0, 0)] == 27.0


YEARS = [dt.datetime(y, 6, 1) for y in range(2012, 2024)]
WEEKS = [dt.datetime(2023, 1, 1) + dt.timedelta(days=7 * k) for k in range(12)]
OTHERS = {
    "quarters": (DAYS, Grouping("K", "quarters")),
    "days": (DAYS, Grouping("K", "days")),
    "twelve years": (YEARS, Grouping("K", "years")),
    "twelve weeks": (WEEKS, Grouping("K", "days", interval=7)),
    "twelve ranges": ([float(k) for k in range(0, 130, 10)], Grouping("K", "range", interval=10)),
}


@pytest.mark.parametrize("held", ["dates", "texts", "neither"])
@pytest.mark.parametrize("other", OTHERS)
def test_items_of_another_grouping_are_never_taken_for_months(other: str, held: str) -> None:
    column, grouping = OTHERS[other]
    before = compute(
        {"K": column, "V": [1.0] * len(column)}, rows=["K"], values=[("V", "sum")], order="build",
        fields={"K": Field(grouping=grouping)},
    )  # fmt: skip
    items = list(before.items["K"])
    if other.startswith("twelve"):  # as many as a months field's, each place once
        assert sorted(i.shared for i in items) == list(range(14))
    shared = {"dates": {"D": DAYS}, "texts": {"D": [i.value for i in items]}}
    given = {} if held == "neither" else {"shared_items": shared[held]}
    with pytest.raises(UnsupportedError, match="the months field 'D' with an item") as refused:
        _own(items, **given)
    assert "shared_items" not in str(refused.value)  # they would not help
    beside = {} if held != "texts" else {"shared_items": {"M": [i.value for i in items]}}
    with pytest.raises(UnsupportedError, match="the months field 'M' with an item"):
        _months("manual", items={"M": items}, **beside)  # and in a field beside its column


def test_months_without_places_are_refused_with_what_would_tell_them() -> None:
    items = [dataclasses.replace(i, shared=0) for i in _german("Mrz")]
    with pytest.raises(UnsupportedError, match=r"an item 'Mrz', .*as shared_items"):
        _own(items, shared_items={"D": DAYS})
    moved = _german("Mrz")  # places given anew by position, a month moved: they contradict texts
    moved.insert(1, moved.pop([i.value for i in moved].index("Aug")))
    moved = [dataclasses.replace(i, shared=k) for k, i in enumerate(moved)]
    with pytest.raises(UnsupportedError, match="an item 'Mrz'"):
        _own(moved)
