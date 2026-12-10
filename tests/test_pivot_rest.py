"""Grouped sorts, filters by computed values, mixed kinds: ``compute`` against ``pivot_rest``.

Each case's workbook before the refresh gives ``compute``'s input (``test_pivot_citem``'s reader,
the filters as ``test_pivot_group_filters`` reads them); Excel's refreshed copy gives every line,
value and field item.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

import pytest

from tests import test_pivot_citem as citem
from tests.test_pivot_group_filters import filters_in
from xlrecalc import ErrorValue, UnsupportedError
from xlrecalc.pivot import Field, Filter, PivotResult, compute

CAPTURES = Path(__file__).with_name("captures")
FILES = {
    "windows": CAPTURES / "windows" / "pivot_rest.tsv",
    "mac": CAPTURES / "pivot_rest_mac.tsv",
}


def _cases() -> list[str]:
    from capture.pivot_rest_probe import CASES

    return list(CASES)


def _source(case: str) -> dict[str, list[Any]]:
    from capture import pivot_calc_probe as calc
    from capture import pivot_discrete_probe as discrete
    from capture.pivot_group_filters_probe import AUTO
    from capture.pivot_groups_probe import RECORDS
    from capture.pivot_rest_probe import BLANKED, BY_CALCULATED, SORTS, VALUES

    fields: tuple[str, ...] = ("Date", "Short", "Num", "Amount")
    records: Any = RECORDS
    if case in SORTS and SORTS[case][0] == "auto":
        fields, records = ("Date", "Num", "Amount"), AUTO
    elif case in VALUES or case in BY_CALCULATED:
        fields, records = tuple(calc.FIELDS), calc.RECORDS
    elif case not in SORTS:
        fields = discrete.FIELDS
        records = list(discrete.RECORDS_D if case in BLANKED else discrete.RECORDS_K)
        if case in BLANKED:
            records[4] = (None, *records[4][1:])
    return {f: list(c) for f, c in zip(fields, zip(*records, strict=True), strict=True)}


def computed(case: str, tmp: Path, platform: str) -> tuple[PivotResult, int, list[str]]:
    """``compute`` over the case's workbook before the refresh."""
    from capture.pivot_rest_probe import case_file

    path = tmp / f"{case}.xlsx"
    case_file(case, path)
    return citem.compute_file(path, _source(case), filters_in(path), platform=platform)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", _cases())
def test_sorts_and_filters(
    case: str, platform: str, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    monkeypatch.setattr(citem, "FILES", FILES)
    result, n, columns = computed(case, tmp_path, platform)
    citem.compare(result, n, columns, *citem._excel(case, platform))


def test_the_second_refresh_changes_nothing() -> None:
    for platform in FILES:
        rows = [r.split("\t") for r in citem._body(FILES[platform])]
        again = {r[0]: r[4] for r in rows if r[1] == "again"}
        assert again == dict.fromkeys(_cases(), "'same'")


def test_labels_match_logicals_and_errors_by_their_texts() -> None:
    source = {"R": [True, False, ErrorValue.NA, "true", None], "V": [1.0, 2.0, 4.0, 8.0, 16.0]}

    def total(kind: Any, text: str) -> object:
        rule = Filter(kind, text)
        result = compute(source, rows=["R"], values=[("V", "sum")], order="build",
                         fields={"R": Field(filters=(rule,))})  # fmt: skip
        return result.values[(len(result.row_lines) - 1, 0, 0)]

    assert total("label_equals", "TRUE") == 1.0  # the logical alone
    assert total("label_begins_with", "TRUE") == 9.0
    assert total("label_begins_with", "#") == 4.0
    assert total("label_does_not_contain", "e") == 20.0


def test_a_value_filter_on_a_group_field_off_the_table_applies_nothing() -> None:
    """Its grouping need not be given; a date filter there is refused, not guessed."""
    source = {"Region": ["East", "West"], "Amount": [1.0, 2.0]}
    given = {"rows": ["Region"], "values": [("Amount", "sum")]}
    kept = {"Years": Field(filters=[Filter("value_greater_than", 100, data_field=0)])}
    assert compute(source, **given, fields=kept) == compute(source, **given)  # type: ignore[arg-type]
    timed = {"Years": Field(filters=[Filter("date_this_year")])}
    with pytest.raises(UnsupportedError, match="'Years'"):
        compute(source, **given, fields=timed)  # type: ignore[arg-type]
