"""An AutoFilter's criterion against ``COUNTIF``'s, over codes that read as times."""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).parent / "captures"


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_filter_keeps_what_the_criterion_counts_but_for_equal(platform: str) -> None:
    """``=`` keeps the texts that are the one asked, without case, where ``COUNTIF`` reads it as a
    number too; the other operators keep what ``COUNTIF`` counts."""
    pytest.importorskip("openpyxl")
    from capture.suites import _CODES

    path = CAPTURES / ("windows" if platform == "windows" else "") / "filter_codes.tsv"
    lines = [x for x in path.read_text(encoding="utf-8").splitlines() if not x.startswith("#")]
    assert len(lines) == 28
    for line in lines:
        asked, shown = line.split("\t")
        if asked.startswith("="):
            text = asked[1:].lower()
            want = [x for x in _CODES if isinstance(x, str) and x.lower() == text]
        else:
            test = xlrecalc.criterion(asked, platform=platform)
            want = [x for x in _CODES if test(x)]
        assert ast.literal_eval(shown) == want, asked
