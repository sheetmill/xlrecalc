"""The conditional formats' own rule types, against captures read from what Excel displays.

Every case of ``capture/cf_display_probe.py`` is replayed, on the Mac's capture and on the
Windows one, and compared with each cell Excel showed:

- ``cf_duplicates``: ``xlrecalc.equal(..., rule="duplicates")``; a cell is marked a duplicate
  when it counts more than one cell of its row, itself included, unique otherwise, a blank never;
- ``cf_duplicate_ranges``: the same over whole ranges, one of two areas (``predicted``);
- ``cf_rule_types``: ``ConditionalFormula.from_rule`` for the text, blank, error and date types,
  on the capture's day;
- ``cf_cfvo``: ``ConditionalFormula.cfvo(...).value``, through the color each cell shows under a
  two-color scale, ``c = a + trunc((b - a) t)`` per channel.
"""

from __future__ import annotations

import datetime as dt
import math
import re
from pathlib import Path
from typing import Any

import pytest

import xlrecalc
from xlrecalc import ConditionalFormula, ErrorValue

pytest.importorskip("openpyxl")  # capture.cf_display_probe builds its workbook with it
from capture.cf_display_probe import (
    ONE,
    SUITES,
    TOP,
    Case,
    Rich,
    _fill,
    _ranges,
    predicted,
    value_cells,
)

CAPTURES = Path(__file__).with_name("captures")
PLATFORMS = {"mac": CAPTURES, "windows": CAPTURES / "windows"}
NOW = dt.datetime(2026, 11, 29, 12)
"""The day both captures ran: ``TODAY()`` on opening was 46355 (the row ``TODAY() on opening``)."""


def _shown(platform: str, suite: str) -> dict[str, list[str]]:
    lines = (PLATFORMS[platform] / f"{suite}.tsv").read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("# ")]
    return {r[3]: r for r in rows}


def _value(v: Any) -> Any:
    """A case's value as the cell holds it once Excel has opened the workbook."""
    if isinstance(v, Rich):
        text, number = v.label.split()
        return ErrorValue(text, int(number))
    if isinstance(v, str) and v.startswith("="):
        return xlrecalc.evaluate(v, now=NOW)
    return v


def _cases(suite: str) -> list[tuple[int, Case]]:
    return [(TOP + k, case) for k, case in enumerate(SUITES[suite]())]


def test_the_captures_are_the_generator_s_cases() -> None:
    for platform in PLATFORMS:
        for suite in SUITES:
            shown = _shown(platform, suite)
            cells = [ref for row, case in _cases(suite) for ref in value_cells(case, row)]
            assert list(shown) == cells, (platform, suite)
            assert {r[8] for r in shown.values()} <= {"0", "1", "-"}, (platform, suite)
            assert set(shown) == set(cells)


@pytest.mark.parametrize("platform", PLATFORMS)
def test_duplicates(platform: str) -> None:
    shown = _shown(platform, "cf_duplicates")
    for row, case in _cases("cf_duplicates"):
        values = [_value(v) for v in case.values]
        for ref, x in zip(value_cells(case, row), values, strict=True):
            if x is None:
                marked = False  # a blank cell is neither
            else:
                count = sum(
                    xlrecalc.equal(x, y, rule="duplicates", platform=platform) for y in values
                )
                marked = count > 1 if case.group == "duplicateValues" else count <= 1
            assert shown[ref][8] == str(int(marked)), (case.name, ref)


@pytest.mark.parametrize("platform", PLATFORMS)
def test_duplicate_ranges(platform: str) -> None:
    shown = _shown(platform, "cf_duplicate_ranges")
    for row, case in _cases("cf_duplicate_ranges"):
        values = [_value(v) for v in case.values]
        marks = predicted(case, values, row, platform)
        for ref, marked in zip(value_cells(case, row), marks, strict=True):
            assert shown[ref][8] == str(int(marked)), (case.name, ref)


def test_the_platforms_differ_by_their_text_folding_only() -> None:
    mac, windows = _shown("mac", "cf_duplicates"), _shown("windows", "cf_duplicates")
    differ = {mac[ref][0] for ref in mac if mac[ref][8] != windows[ref][8]}
    assert differ == {"ae and ash"}  # "æ" = "ae" on Windows, not on the Mac


@pytest.mark.parametrize("platform", PLATFORMS)
def test_rule_types(platform: str) -> None:
    shown = _shown(platform, "cf_rule_types")
    assert shown["B53"][5] == "46355"  # the clock the capture ran by
    for row, case in _cases("cf_rule_types"):
        if case.group == "clock":
            continue
        refs = value_cells(case, row)
        values = {r: _value(v) for r, v in zip(refs, case.values, strict=True) if v is not None}
        rule = ConditionalFormula.from_rule(
            case.rule["type"],
            [_fill(f, row) for f in case.formulas],
            sqref=_ranges(case, row),
            text=case.rule.get("text"),
            operator=case.rule.get("operator"),
            time_period=case.rule.get("timePeriod"),
            platform=platform,
        )
        for ref in refs:
            got = rule.applies(ref, values, now=NOW)
            assert shown[ref][8] == str(int(got)), (case.name, ref, values.get(ref))


def _sheet() -> dict[str, Any]:
    sheet: dict[str, Any] = {"A1": ONE}
    for row, case in _cases("cf_cfvo"):
        sheet |= {f"{col}{row}": v for col, v in case.cells.items()}
        if case.operand is not None:
            sheet[f"A{row}"] = case.operand
        sheet |= dict(zip(value_cells(case, row), case.values, strict=True))
    return sheet


def _in(ref: str, sqref: str) -> bool:
    col = re.match(r"[A-Z]+", ref)[0]  # type: ignore[index]  # one row a case
    return any(a.split(":")[0][0] <= col <= a.split(":")[1][0] for a in sqref.split())


@pytest.mark.parametrize("platform", PLATFORMS)
def test_stops(platform: str) -> None:
    shown, sheet = _shown(platform, "cf_cfvo"), _sheet()
    checked = 0
    for row, case in _cases("cf_cfvo"):
        stops = case.rule["cfvo"]
        if any(kind in ("percent", "percentile") for kind, _ in stops):
            continue  # the stop type's own meaning: test_percent_and_percentile_stops
        sqref = _ranges(case, row)
        low, high = (
            float(val) if kind == "num" and val.isdigit() else
            ConditionalFormula.cfvo(_fill(val, row), sqref=sqref, platform=platform).value(sheet)
            for kind, val in stops
        )  # fmt: skip
        for ref, v in zip(value_cells(case, row), case.values, strict=True):
            green = 255
            if _in(ref, sqref) and low is not None and high is not None:
                green = 255 + math.trunc(-255 * min(max((v - low) / (high - low), 0.0), 1.0))
            assert int(shown[ref][6].split(",")[1]) == green, (case.name, ref, low, high)
            checked += 1
    assert checked == 250


def _greens(platform: str, name: str) -> list[int]:
    shown = _shown(platform, "cf_cfvo")
    return [int(r[6].split(",")[1]) for r in shown.values() if r[0] == name]


@pytest.mark.parametrize("platform", PLATFORMS)
def test_percent_and_percentile_stops(platform: str) -> None:
    """What ``value``'s docstring says of them: percent as given, percentile by a reference."""
    fifty = _greens(platform, "percent 50 (control)")
    lowest = _greens(platform, "num 0 (control)")
    for name in ("percent $A$r (A 50)", "percent 25+25", "percent $A$1/10 (A1 500)"):
        assert _greens(platform, name) == fifty, name
    assert _greens(platform, "percentile $A$r (A 50)") == fifty
    for name in ("percentile 25+25", "percentile $A$1/10 (A1 500)", "percentile 50+0"):
        assert _greens(platform, name) == lowest, name


def test_what_a_stop_and_a_rule_refuse() -> None:
    stop = ConditionalFormula.cfvo("$A$1", sqref="B2:K2")
    with pytest.raises(TypeError):
        stop.applies("B2", {"A1": 1.0})
    with pytest.raises(TypeError):
        ConditionalFormula.parse("TRUE", sqref="A1").value()
    assert ConditionalFormula.cfvo('"300"', sqref="B2:K2").value() is None
    assert ConditionalFormula.cfvo("NA()", sqref="B2:K2").value() is None
    assert ConditionalFormula.cfvo("C2", sqref="B2:K2").value({"B1": 7.0}) == 7.0
    assert ConditionalFormula.cfvo("=B2", sqref="D2:K2").value({"XFC1": 4.0}) == 4.0
    for bad in ("top10", "colorScale", "nonsense"):
        with pytest.raises(ValueError, match=r"range|rule type"):
            ConditionalFormula.from_rule(bad, ["TRUE"], sqref="A1")
    with pytest.raises(ValueError, match="timePeriod"):
        ConditionalFormula.from_rule("timePeriod", sqref="A1", time_period="lastYear")
    with pytest.raises(ValueError, match="one formula"):
        ConditionalFormula.from_rule("containsText", [], sqref="A1", text="a")


def test_equal_by_the_operator() -> None:
    eq = xlrecalc.equal
    assert eq(2.0, 2.000000000000001)
    assert not eq(2.0, 2.0000000000001)
    assert eq("a", "A")
    assert eq("ss", "ß")
    assert not eq(1.0, "1")
    assert not eq(True, 1.0)
    assert eq(None, "")
    assert eq(None, 0.0)
    assert eq(None, False)
    assert not eq(ErrorValue.NA, ErrorValue.NA)  # = gives the error
    assert eq("ae", "æ", platform="windows")
    assert not eq("ae", "æ", platform="mac")
    with pytest.raises(ValueError, match="rule"):
        eq(1.0, 1.0, rule="unique")  # type: ignore[arg-type]
    with pytest.raises(TypeError):
        eq(object(), 1.0)
