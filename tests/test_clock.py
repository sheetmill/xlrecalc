"""One clock, ``now=``: NOW, TODAY and a date text's missing year (capture ``clock_marks``)."""

from __future__ import annotations

import datetime as dt
import zipfile
from pathlib import Path

import pytest

import xlrecalc
from tests.xlsx_files import package
from xlrecalc._engine import Engine

MOMENT = dt.datetime(2020, 3, 4, 12, 0, 0)
SERIAL = 43894.5  # 2020-03-04 12:00 in the 1900 date system


def test_now_and_today_read_the_clock() -> None:
    assert xlrecalc.evaluate("=NOW()", now=MOMENT) == SERIAL
    assert xlrecalc.evaluate("=TODAY()", now=MOMENT) == 43894.0


def test_a_date_text_without_a_year_takes_the_clock_s_year() -> None:
    assert xlrecalc.evaluate('=DATEVALUE("5/6")', now=MOMENT) == 43957.0  # 2020-05-06
    assert xlrecalc.evaluate('="5/6"+0', now=dt.datetime(2019, 1, 1)) == 43591.0  # 2019-05-06


def test_a_date_is_refused() -> None:
    with pytest.raises(TypeError, match="now is a datetime"):
        xlrecalc.evaluate("=NOW()", now=dt.date(2020, 3, 4))  # type: ignore[arg-type]


def test_every_now_in_one_calculation_is_one_moment() -> None:
    engine = Engine()
    s = engine.add_sheet("s")
    for row in range(50):
        engine.set_formula(s, row, 0, "NOW()")
    engine.recalculate(full=True)
    assert len({engine.get(s, row, 0) for row in range(50)}) == 1


def test_the_system_clock_is_read_again_for_a_new_calculation() -> None:
    engine = Engine()
    s = engine.add_sheet("s")
    engine.set_formula(s, 0, 0, "NOW()")
    engine.recalculate(full=True)
    first = engine.clock()
    engine._moment = dt.datetime(1999, 1, 1)  # as if read long ago
    engine.recalculate(full=True)
    assert engine.clock() != dt.datetime(1999, 1, 1)
    assert engine.clock() >= first


def _book(tmp_path: Path) -> Path:
    path = tmp_path / "book.xlsx"
    path.write_bytes(
        package('<row r="1"><c r="A1"><f>NOW()</f></c><c r="B1"><f>TODAY()</f></c></row>')
    )
    return path


def test_load_and_recalculate_take_the_clock(tmp_path: Path) -> None:
    path = _book(tmp_path)
    wb = xlrecalc.load(path, now=MOMENT)
    assert wb.now == MOMENT
    assert (wb.value("A1"), wb.value("B1")) == (SERIAL, 43894.0)
    assert xlrecalc.load(path).now is None
    xlrecalc.recalculate(path, now=MOMENT)
    with zipfile.ZipFile(path) as z:  # the cached values written (a load computes NOW again)
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    assert "<v>43894.5</v>" in sheet
    assert "<v>43894</v>" in sheet


def test_a_loader_takes_the_clock(tmp_path: Path) -> None:
    import xlio

    with xlio.open(_book(tmp_path)) as book:
        loader = xlrecalc.Loader(book, now=MOMENT)
        for sheet in book.sheets:
            for _ in loader.cells(sheet):
                pass
        wb = loader.finish()
    assert wb.now == MOMENT
    assert (wb.value("A1"), wb.value("B1")) == (SERIAL, 43894.0)


def test_a_conditional_format_reads_the_clock() -> None:
    rule = xlrecalc.ConditionalFormula.parse("A1=TODAY()", sqref="A1")
    assert rule.applies("A1", {"A1": 43894.0}, now=MOMENT)
    assert not rule.applies("A1", {"A1": 43894.0}, now=dt.datetime(2020, 3, 5))
