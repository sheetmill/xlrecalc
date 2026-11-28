"""Errors of one text and two ``ERROR.TYPE`` numbers against Excel (capture ``error_pairs``).

The probe's workbook (``capture/error_pairs_probe.py``) is read as a file, so its rich errors come
through the reader. Excel's ``UNIQUE`` keeps one of two errors of the same text, the first; a
``COUNTIF`` criterion that is an error matches a cell holding the usual pair of its text only, so a
cell holding another pair is not counted, even with itself as the criterion.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest

import xlrecalc

CAPTURES = Path(__file__).with_name("captures")

_TEXT_ONLY = (
    "the package's error holds its text only, so ERROR.TYPE gives the text's usual number and an "
    "error criterion matches every error of its text"
)
LISTED = dict.fromkeys((1, 4, 6, 16, 24, 28, 32, 35, 39, 41, 43, 45, 46), _TEXT_ONLY)
"""Rows where the package differs from Excel, with the reason; strict: a listed row that matches
fails."""


def _rows(path: Path) -> list[list[str]]:
    lines = path.read_text(encoding="utf-8").splitlines()
    return [line.split("\t") for line in lines if not line.startswith("#")]


CASES = [
    (platform, row)
    for platform, path in (
        ("mac", CAPTURES / "error_pairs.tsv"),
        ("windows", CAPTURES / "windows" / "error_pairs.tsv"),
    )
    for row in _rows(path)
]


def _expected(kind: str, text: str) -> object:
    value = ast.literal_eval(text)
    return xlrecalc.ErrorValue(value) if kind == "e" else value


@pytest.fixture(scope="module")
def workbooks(tmp_path_factory: pytest.TempPathFactory) -> dict[str, xlrecalc.Workbook]:
    pytest.importorskip("openpyxl")
    from capture.error_pairs_probe import build

    path = tmp_path_factory.mktemp("error_pairs") / "error_pairs.xlsx"
    build(path)
    return {p: xlrecalc.load(path, recalc_on_load="always", platform=p) for p in ("mac", "windows")}


@pytest.mark.excel
@pytest.mark.parametrize(
    ("platform", "row"), CASES, ids=lambda v: v if isinstance(v, str) else ast.literal_eval(v[1])
)
def test_matches_excel(
    workbooks: dict[str, xlrecalc.Workbook], platform: str, row: list[str]
) -> None:
    number, _, kind, text = row
    same = workbooks[platform].value(f"R!A{number}") == _expected(kind, text)
    assert same != (int(number) in LISTED), LISTED.get(int(number), "differs from Excel")


def test_the_two_platforms_agree() -> None:
    mac, windows = (
        _rows(CAPTURES / "error_pairs.tsv"),
        _rows(CAPTURES / "windows" / "error_pairs.tsv"),
    )
    assert mac == windows
