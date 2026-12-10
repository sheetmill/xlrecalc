"""Filters on grouped fields: ``compute`` against capture ``pivot_group_filters``.

Each case's workbook before the refresh gives ``compute``'s input, its filters among it, on the
fields the file puts them on; Excel's refreshed copy gives every line, value and field item.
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
from xlrecalc import UnsupportedError
from xlrecalc.pivot import FILE_FILTER_KINDS, Filter, PivotResult

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_group_filters.tsv",
    "mac": CAPTURES / "pivot_group_filters_mac.tsv",
}
_REFUSED = {"w_num_label"}  # a label filter on ranges of numbers, which Excel's menus do not make


def _cases() -> list[str]:
    from capture.pivot_group_filters_probe import CASES

    return list(CASES)


def filters_in(path: Path) -> dict[str, tuple[Filter, ...]]:
    """The filters of a workbook's pivot table, by the field the file puts each on."""
    with zipfile.ZipFile(path) as z:
        cache = z.read("xl/pivotCache/pivotCacheDefinition1.xml").decode("utf-8")
        table = z.read("xl/pivotTables/pivotTable1.xml").decode("utf-8")
    names = re.findall(r'<cacheField name="([^"]*)"', cache)
    out: dict[str, tuple[Filter, ...]] = {}
    for head, body in re.findall(r"<filter (.*?)>(.*?)</filter>(?=<filter |</filters>)", table):
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', head))
        kind = FILE_FILTER_KINDS[attrs["type"]]
        if re.search(r'<top10\b[^>]*\btop="0"', body):
            kind = kind.replace("_top_", "_bottom_")  # type: ignore[assignment]
        values: list[Any] = re.findall(r'<(?:customFilter|top10)\b[^>]*?\bval="([^"]*)"', body)
        if kind.startswith("label_"):
            values = [attrs["stringValue1"]]
        elif kind.startswith("date_"):
            start = dt.datetime(1899, 12, 30)
            values = [start + dt.timedelta(seconds=round(float(v) * 86400)) for v in values]
        else:
            values = [float(v) for v in values]
        measure = int(attrs["iMeasureFld"]) if "iMeasureFld" in attrs else None
        rule = Filter(kind, *values, data_field=measure, whole_day='useWholeDay="1"' in body)
        name = names[int(attrs["fld"])]
        out[name] = (*out.get(name, ()), rule)
    return out


def source_of(case: str) -> dict[str, list[Any]]:
    """The records a case's refresh reads."""
    from capture.pivot_group_filters_probe import AUTO, TRIES, WRITTEN
    from capture.pivot_groups_probe import RECORDS

    table = (TRIES.get(case) or WRITTEN[case])[0]
    if table == "g_t_mid":
        from capture.pivot_discrete_probe import FIELDS
        from capture.pivot_discrete_probe import RECORDS as TEXTS

        return {f: list(c) for f, c in zip(FIELDS, zip(*TEXTS, strict=True), strict=True)}
    fields = ("Date", "Num", "Amount") if table == "auto" else ("Date", "Short", "Num", "Amount")
    records: Any = AUTO if table == "auto" else RECORDS
    return {f: list(c) for f, c in zip(fields, zip(*records, strict=True), strict=True)}


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_group_filters_probe import case_file

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    return citem.compute_file(path, source_of(case), filters_in(path), platform=platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_filters_on_grouped_fields(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    if case in _REFUSED:
        with pytest.raises(UnsupportedError):
            computed(case, tmp_path, platform)
        return
    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    citem.compare(result, n, columns, *citem._excel(case, platform))


def test_the_second_refresh_changes_nothing() -> None:
    for platform in FILES:
        rows = [r.split("\t") for r in citem._body(FILES[platform])]
        again = {r[0]: ast.literal_eval(r[4]) for r in rows if r[1] == "again"}
        assert again == dict.fromkeys(_cases(), "same")
