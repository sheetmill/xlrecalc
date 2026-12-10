"""Date filters beside calculated items: ``compute`` against capture ``pivot_citem_dates``.

Each case's workbook before the refresh gives ``compute``'s input (``test_pivot_citem``'s reader,
the filter as ``test_pivot_whole_day`` reads one); Excel's refreshed copy gives every line, value
and field item.
"""

from __future__ import annotations

import ast
import datetime as dt
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from tests.test_pivot_whole_day import _filter_of
from xlrecalc import UnsupportedError
from xlrecalc.pivot import (
    FILE_FILTER_KINDS,
    CalculatedItem,
    Field,
    Filter,
    Grouping,
    PivotResult,
    compute,
)

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_citem_dates.tsv",
    "mac": CAPTURES / "pivot_citem_dates_mac.tsv",
}


def _cases() -> list[str]:
    from capture.pivot_citem_dates_probe import CASES

    return list(CASES)


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_citem_dates_probe import CASES, FIELDS, RECORDS, case_file

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    spec = CASES[case]
    if spec[2] is None:
        _, kind, value1, value2, options = spec[1]
        rule = Filter(FILE_FILTER_KINDS[kind], value1, value2, options.get("measure"))
    else:
        with zipfile.ZipFile(path) as z:
            rule, _ = _filter_of(z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8"))
    source: dict[str, list[Any]] = {
        f: list(c) for f, c in zip(FIELDS, zip(*RECORDS, strict=True), strict=True)
    }
    m = re.search(r"^# refreshed in the month of: (\S+)", FILES[platform].read_text("utf-8"), re.M)
    assert m is not None
    now = dt.datetime.fromisoformat(m[1])
    return citem.compute_file(path, source, {"When": (rule,)}, platform=platform, now=now)


def test_the_capture_is_the_same_on_both_platforms() -> None:
    assert citem._body(FILES["windows"]) == citem._body(FILES["mac"])


def test_excel_drops_a_date_filter_on_the_calculated_item_s_own_field() -> None:
    from capture.pivot_citem_dates_probe import CASES

    for row in citem._body(FILES["windows"]):
        case, kind, _, _, value = row.split("\t")
        if kind == "filters":
            dropped = CASES[case][0] not in ("rc", "ri") and CASES[case][2] is not None
            assert (ast.literal_eval(value) == "") == dropped, case


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_date_filters_beside_calculated_items(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    if (
        case.startswith("d_label") and case != "d_label_less"
    ):  # the text a label filter tests a date by is not settled
        with pytest.raises(UnsupportedError):
            computed(case, tmp_path, platform)
        return
    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    citem.compare(result, n, columns, *citem._excel(case, platform))


def test_a_date_filter_on_months_beside_calculated_items_is_refused() -> None:
    day = dt.datetime(2026, 12, 9)
    source = {"R": ["a", "b"], "D": [day, day], "V": [1.0, 2.0]}
    fields = {
        "Months": Field(grouping=Grouping("D", "months")),
        "D": Field(filters=(Filter("date_today"),)),
    }
    with pytest.raises(UnsupportedError):
        compute(source, rows=["R", "Months"], values=[("V", "sum")], order="build", now=day,
                calculated_items=[CalculatedItem("R", "t", "a+b")], fields=fields)  # fmt: skip
