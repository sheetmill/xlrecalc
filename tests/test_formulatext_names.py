"""FORMULATEXT's ``@`` with names, tables, branches and groups (capture ``formulatext_names``).

Excel for Mac and Excel for Windows give the same text. The probe's workbook is recalculated by the
engine and each ``FORMULATEXT`` value compared with the capture's.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).with_name("captures")


def _values(path: Path) -> list[tuple[str, object]]:
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return [(ast.literal_eval(r[1]), ast.literal_eval(r[3])) for r in rows]


def test_the_platforms_agree() -> None:
    mac = _values(CAPTURES / "formulatext_names.tsv")
    assert mac == _values(CAPTURES / "windows" / "formulatext_names.tsv")


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_engine_gives_what_excel_gives(tmp_path: Path, platform: str) -> None:
    pytest.importorskip("openpyxl")  # the probe builds its workbook with openpyxl
    from capture.formulatext_probe import FORMULAS, build, row_of

    name = "formulatext_names.tsv"
    want = _values(CAPTURES / (name if platform == "mac" else f"windows/{name}"))
    assert [f for f, _ in want] == FORMULAS
    src = tmp_path / "formulatext_names.xlsx"
    build(src)
    wb = xlrecalc.load(src, platform=platform)
    wb.recalculate()
    got = [wb.value(f"s!B{row_of(k)}") for k in range(1, len(FORMULAS) + 1)]
    differ = [(f, g, w) for (f, w), g in zip(want, got, strict=True) if g != w]
    assert not differ, differ[:10]
