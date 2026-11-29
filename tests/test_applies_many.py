"""``ConditionalFormula.applies_many``: the answers of ``applies`` cell by cell, at the cost of one.

Every rule of captures ``cf_rules`` and ``cf_rule_types`` is asked over all its cells both ways and
the answers compared; a resolver counts what it is asked.
"""

from __future__ import annotations

import datetime as dt
from typing import Any

import pytest

import xlrecalc
from xlrecalc import ConditionalFormula, Reference, UnsupportedError

pytest.importorskip("openpyxl")  # the probes build their workbooks with it
from capture import cf_display_probe as display
from capture.cf_probe import CASES

from tests.test_cf_rules import _cells, _names, _rule, _values

NOW = dt.datetime(2026, 11, 29, 12)


def test_the_cf_rules_cases_both_ways() -> None:
    compared = 0
    for case in CASES:
        for spec in case.rules:
            try:
                rule = _rule(case, spec)
            except Exception:  # refused by Excel, and by the class: tests/test_cf_rules.py
                continue
            cells = sorted(_cells(spec.sqref))
            values, names = _values(case), _names(case)
            try:
                one = [rule.applies(c, values, names=names) for c in cells]
            except UnsupportedError:
                with pytest.raises(UnsupportedError):
                    rule.applies_many(cells, values, names=names)
                continue
            assert rule.applies_many(cells, values, names=names) == one, case.name
            compared += len(cells)
    assert compared > 200


def test_the_rule_types_both_ways() -> None:
    for k, case in enumerate(display.SUITES["cf_rule_types"]()):
        if case.group == "clock":
            continue
        row = display.TOP + k
        refs = display.value_cells(case, row)
        values = {
            r: xlrecalc.evaluate(v, now=NOW) if isinstance(v, str) and v.startswith("=") else v
            for r, v in zip(refs, case.values, strict=True)
            if v is not None
        }
        rule = ConditionalFormula.from_rule(
            case.rule["type"],
            [display._fill(f, row) for f in case.formulas],
            sqref=display._ranges(case, row),
            text=case.rule.get("text"),
            operator=case.rule.get("operator"),
            time_period=case.rule.get("timePeriod"),
        )
        one = [rule.applies(r, values, now=NOW) for r in refs]
        assert rule.applies_many(refs, values, now=NOW) == one, case.name


def test_each_range_is_asked_once() -> None:
    asked: list[str] = []
    column = [float(k % 50) for k in range(200)]

    def resolve(ref: Reference) -> Any:
        asked.append(ref.a1)
        if ref.first_col != 2:
            return None
        return [(column[r - 1],) for r in range(ref.first_row, ref.last_row + 1)]

    rule = ConditionalFormula.parse("COUNTIF($B$1:$B$200,B1)>1", sqref="B1:B200")
    cells = [f"B{r}" for r in range(1, 201)]
    one = [rule.applies(c, resolver=resolve) for c in cells]
    assert len(asked) == 400  # the range and the cell, for each cell
    asked.clear()
    assert rule.applies_many(cells, resolver=resolve) == one
    assert asked == ["B1", "B1:B200"]  # the first cell, then the range, which holds the rest


def test_one_moment_and_what_it_refuses() -> None:
    rule = ConditionalFormula.parse("SECOND(NOW())>=0", sqref="A1:A3")
    assert rule.applies_many(["A1", "A2", "A3"]) == [True, True, True]
    assert rule.applies_many([]) == []
    with pytest.raises(ValueError, match="not in the range"):
        rule.applies_many(["A1", "B1"])
    with pytest.raises(TypeError, match="stop"):
        ConditionalFormula.cfvo("$A$1", sqref="A1:A3").applies_many([])
