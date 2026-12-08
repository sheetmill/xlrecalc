"""Structured references without a table's name outside every table (capture ``unqualified``).

Excel for Mac and Excel for Windows open such a file without a prompt and take each one as
``#REF!``, rewriting the formula so (``SUM([Amount])`` is stored as ``SUM(#REF!)``), as they take
a reference naming a table the workbook lacks. Each workbook of the probe is recalculated and
column D compared with Excel's values.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).with_name("captures")


def _values(path: Path) -> dict[tuple[str, str], object]:
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    return {(r[0], r[1]): ast.literal_eval(r[4]) for r in rows if r[1] != "-"}


def test_the_platforms_agree() -> None:
    assert _values(CAPTURES / "unqualified.tsv") == _values(
        CAPTURES / "windows" / "unqualified.tsv"
    )


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_the_engine_gives_what_excel_gives(tmp_path: Path, platform: str) -> None:
    pytest.importorskip("openpyxl")
    from capture.unqualified_probe import BOOKS, FORMULAS, build

    path = CAPTURES / ("unqualified.tsv" if platform == "mac" else "windows/unqualified.tsv")
    want = _values(path)
    for book in BOOKS:
        src = tmp_path / f"{book}.xlsx"
        build(src, book)
        wb = xlrecalc.load(src, platform=platform)
        wb.recalculate(full=True)
        assert not wb.report.unsupported
        for cell in FORMULAS:
            assert str(wb.value(f"S!{cell}")) == str(want[(book, cell)]), (book, cell)
