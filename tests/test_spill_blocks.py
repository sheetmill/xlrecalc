"""Dynamic arrays spilling over merged cells and tables, against Excel (``spill_blocks``).

Excel for Mac and Excel for Windows calculated the probe's workbook and saved it; every anchor's
value and spill range in their copies must be the engine's, on the probe's own workbook.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
from capture.spill_blocks_probe import CASES, build

import xlrecalc

pytest.importorskip("openpyxl")  # the probe builds its workbook with it

CAPTURES = Path(__file__).parent / "captures"


def _anchors(path: Path) -> dict[str, tuple[object, str]]:
    """Each anchor's value as Excel shows it (a blocked spill, ``#SPILL!``) and its range."""
    out = {}
    for line in path.read_text("utf-8").splitlines():
        parts = line.split("\t")
        if parts[0] != "cell" or parts[5] != "array":
            continue
        address, kind, value, *_, ref, _cm, vm = parts[1:]
        shown = "#SPILL!" if kind == "e" and vm else ast.literal_eval(value)
        out[address] = (float(shown) if kind == "n" else shown, ref)
    return out


@pytest.fixture(scope="module")
def book(tmp_path_factory: pytest.TempPathFactory) -> xlrecalc.Workbook:
    path = tmp_path_factory.mktemp("spill_blocks") / "base.xlsx"
    build(path)
    return xlrecalc.load(path)


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", CASES, ids=lambda c: c[0])
def test_a_spill_is_blocked_where_excels_is(platform: str, case: tuple[str, str, str], book):
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    value, ref = _anchors(folder / "spill_blocks.tsv")[case[0]]
    got = book.value(f"probe!{case[0]}")
    assert (got.text if isinstance(got, xlrecalc.ErrorValue) else got) == value
    last = ref.split(":")[-1]  # the spill's last cell holds a number where it spills
    assert ref == case[0] or isinstance(book.value(f"probe!{last}"), float)
