"""Filters on column fields and beside calculated items: ``compute`` against ``pivot_filter_axes``.

Each case's workbook before the refresh gives ``compute``'s input (``test_pivot_citem``'s reader);
Excel's refreshed copy gives every line, value and field item.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from xlrecalc import UnsupportedError
from xlrecalc.pivot import (
    FILE_FILTER_KINDS,
    CalculatedItem,
    Field,
    Filter,
    PivotResult,
    compute,
)

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_filter_axes.tsv",
    "mac": CAPTURES / "pivot_filter_axes_mac.tsv",
}


def source_of(case: str) -> dict[str, list[Any]]:
    """The records a case's refresh reads."""
    from capture import pivot_calc_probe as calc
    from capture import pivot_filter_probe as pf
    from capture.pivot_filter_axes_probe import CALCULATED, CASES

    own = CASES[case][0] in CALCULATED
    fields, records = (calc.FIELDS, calc.RECORDS) if own else (pf.FIELDS, pf.RECORDS)
    return {f: list(c) for f, c in zip(fields, zip(*records, strict=True), strict=True)}


def filters_of(case: str) -> dict[str, tuple[Filter, ...]]:
    """The case's filters as a caller gives them, in the file's order."""
    from capture.pivot_filter_axes_probe import CASES

    out: dict[str, tuple[Filter, ...]] = {}
    for field, kind, v1, v2, options in CASES[case][2]:
        name = FILE_FILTER_KINDS[kind]
        if not options.get("top", True):
            name = name.replace("_top_", "_bottom_")  # type: ignore[assignment]
        if name.startswith("date_") and v1:
            v1 = dt.datetime.fromisoformat(v1)
            v2 = dt.datetime.fromisoformat(v2) if v2 else None
        given = Filter(name, v1, v2, options.get("measure"), whole_day=kind.startswith("date"))
        out[field] = (*out.get(field, ()), given)
    return out


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_filter_axes_probe import CASES, case_file

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    kwargs: dict[str, Any] = {"platform": platform}
    if CASES[case][0] == "cnv":  # the values field first on the columns
        kwargs["values_position"] = 0
    return citem.compute_file(path, source_of(case), filters_of(case), **kwargs)


def _cases() -> list[str]:
    from capture.pivot_filter_axes_probe import CASES

    return list(CASES)


REFUSED = {"c_values_first", "c_values_first_qty"}
"""Cases ``compute`` refuses: a filter after the values field takes one data field's columns."""


def _rows(platform: str) -> list[list[str]]:
    return [r.split("\t") for r in citem._body(FILES[platform])]


def test_the_capture_is_the_same_on_both_platforms() -> None:
    """But the ways to filter a page field, tried on Windows alone."""
    from capture.pivot_filter_axes_probe import ATTEMPTS

    assert [r for r in _rows("windows") if r[0] not in ATTEMPTS] == _rows("mac")


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", [c for c in _cases() if not c.startswith("p_")])
def test_filters_on_columns_and_beside_calculated_items(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from capture.pivot_filter_axes_probe import CASES

    if case in REFUSED:
        with pytest.raises(UnsupportedError):
            computed(case, tmp_path, platform)
        return
    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns_of = computed(case, tmp_path, platform)
    lines, cells, fields = citem._excel(case, platform)
    citem.compare(result, n, columns_of, lines, cells, fields)
    if CASES[case][1]:
        return
    source = source_of(case)  # without calculated items, the flags' records give the grand total
    hidden = {change[2] for change in CASES[case][3] if change[0] == "hide"}
    kept = [
        amount
        for k, (amount, name) in enumerate(zip(source["Amount"], source["Name"], strict=True))
        if all(own[k] for own in result.kept_records.values()) and name not in hidden
    ]
    total = cells.get((max(r for r, _ in cells), max(c for _, c in cells) - n + 1))
    assert total == (sum(kept) if kept else None)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", [c for c in _cases() if c.startswith("p_")])
def test_a_filter_written_on_a_page_field_filters_nothing(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Excel keeps it and shows every record; ``compute`` refuses it, as Excel makes none (but
    ``date_between``, which a caller gives for a timeline alone)."""
    from capture.pivot_filter_axes_probe import case_file

    if case != "p_between":
        with pytest.raises(UnsupportedError):
            computed(case, tmp_path, platform)
    monkeypatch.setattr(citem, "FILES", FILES)
    path = tmp_path / f"{case}.xlsx"
    case_file(case, path)
    unfiltered = citem.compute_file(path, source_of(case), platform=platform)
    citem.compare(*unfiltered, *citem._excel(case, platform))
    (kept,) = [r[4] for r in _rows(platform) if r[0] == case and r[1] == "filters"]
    assert "<filter " in kept


def test_excel_makes_no_filter_on_a_page_field() -> None:
    """Its object model refuses one, and a filtered row field moved to the pages loses its own."""
    from capture.pivot_filter_axes_probe import ATTEMPTS

    found = [r for r in _rows("windows") if r[0] in ATTEMPTS]
    for case in ATTEMPTS:
        tried = [r[3] for r in found if r[0] == case and r[1] == "attempt"]
        assert tried == (["ok", "ok"] if case.startswith("u_move") else ["refused"])
        (pages,) = [r[4] for r in found if r[0] == case and r[1] == "pages"]
        (filters,) = [r[4] for r in found if r[0] == case and r[1] == "filters"]
        assert "<pageField " in pages
        assert filters == "''"


def test_date_filters_no_capture_settles_beside_calculated_items_are_refused() -> None:
    day = dt.datetime(2026, 12, 9)
    source = {"R": ["a", "b"], "D": [day, day], "V": [1.0, 2.0]}

    def filtered(rule: Filter, field: str, formula: str) -> PivotResult:
        return compute(
            source, rows=["R", "D"], values=[("V", "sum")], order="build", now=day,
            calculated_items=[CalculatedItem(field, "t", formula)],
            fields={"D": Field(filters=(rule,))},
        )  # fmt: skip

    span = Filter("date_between", day, day, whole_day=True)
    with pytest.raises(UnsupportedError):
        filtered(Filter("date_today"), "R", "a+b")
    with pytest.raises(UnsupportedError):
        filtered(span, "D", "D[1]*2")
    assert filtered(span, "R", "a+b").kept_records == {"D": (True, True)}
