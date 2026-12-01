"""The newer errors as xlrecalc writes them, opened by Excel (capture ``errors_written``).

A base Excel saved, stripped of its rich values and marks, is written by xlrecalc with
``full_calc_on_load=False``. Excel opens it with the errors and, once the cell in the way is
cleared, spills the anchor and recomputes the cells reading it; the same file with the marks
removed spills the anchor but leaves its readers stale. Excel for Windows' rows show ``#SPILL!``
and ``#CALC!``; Excel for Mac's read shows only that a cell holds an error, and the cells reading
them give their ``ERROR.TYPE``s, 9 and 14. The marks the capture records are the ones xlrecalc
writes today, on a base built here.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).with_name("captures")
PATHS = {
    "mac": CAPTURES / "errors_written.tsv",
    "windows": CAPTURES / "windows" / "errors_written.tsv",
}
SHOWN_ERROR = {"mac": "missing value", "windows": None}
"""How each platform's read shows an error: AppleScript reads one as ``missing value``."""


def _shown(platform: str) -> dict[tuple[str, str], tuple[str, str]]:
    lines = PATHS[platform].read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return {(r[0], r[1]): (r[2], r[3]) for r in rows}


def _number(text: str) -> float:
    return float(text)


@pytest.mark.parametrize("platform", PATHS)
def test_marked_spills_and_its_readers_follow(platform: str) -> None:
    shown = _shown(platform)
    error = SHOWN_ERROR[platform]
    a1, d1, f1 = shown["written", "A1"], shown["written", "D1"], shown["written", "F1"]
    assert a1[0] == (error or "#SPILL!")
    assert shown["written", "B1"][0] == (error or "#CALC!")
    assert _number(a1[1]) == 1.0
    assert [_number(shown["written", c][1]) for c in ("A2", "A3")] == [2.0, 3.0]
    assert _number(d1[0]) == 9.0  # ERROR.TYPE(#SPILL!)
    assert d1[1] == (error or "#N/A")  # ERROR.TYPE(1): recomputed
    assert _number(f1[1]) == 1.0


@pytest.mark.parametrize("platform", PATHS)
def test_unmarked_leaves_the_readers_stale(platform: str) -> None:
    shown = _shown(platform)
    assert _number(shown["written_unmarked", "A1"][1]) == 1.0
    assert _number(shown["written_unmarked", "D1"][1]) == 9.0
    assert shown["written_unmarked", "F1"][1] == (SHOWN_ERROR[platform] or "#SPILL!")


def test_the_marks_are_the_ones_written(tmp_path: Path) -> None:
    pytest.importorskip("openpyxl")
    from capture import errors_trusted_probe as trusted
    from capture.errors_written_probe import marks

    src, out = tmp_path / "src.xlsx", tmp_path / "out.xlsx"
    trusted.build(src)
    xlrecalc.recalculate(src, out, recalc_on_load="always", full_calc_on_load=False)
    without_vm = [re.sub(r"vm=\d+,?", "", m).rstrip(",") or m for m in marks(out)]
    header = PATHS["mac"].read_text(encoding="utf-8").splitlines()
    line = next(h for h in header if h.startswith("# marks, written:"))
    recorded = [re.sub(r"vm=\d+,?", "", m).rstrip(",") for m in line.split(": ", 1)[1].split()]
    assert without_vm == recorded
    wb = xlrecalc.load(out)
    assert wb.value("probe!A1") == xlrecalc.ErrorValue.SPILL
    assert wb.value("probe!B1") == xlrecalc.ErrorValue.CALC
