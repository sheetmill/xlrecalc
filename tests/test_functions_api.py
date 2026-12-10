"""Overrides of Excel's functions and custom functions (``Functions``; ``_custom.py``)."""

from __future__ import annotations

import io

import pytest

import xlrecalc
from tests.xlsx_files import package
from xlrecalc import BUILTIN, OMITTED, ErrorValue, Functions, Reference, UnsupportedError

EXCEL = '<fileVersion appName="xl"/><calcPr calcId="191029"/>'
# A1 2.5, B1 =ROUND(A1,0) cached 3, C1 =WEBSERVICE("u") cached "old", D1 =_xll.EURO(A1) cached 7,
# E1 =B1+1 cached 4.
ROWS = (
    '<row r="1"><c r="A1"><v>2.5</v></c>'
    '<c r="B1"><f>ROUND(A1,0)</f><v>3</v></c>'
    '<c r="C1" t="str"><f>WEBSERVICE("u")</f><v>old</v></c>'
    '<c r="D1"><f>_xll.EURO(A1)</f><v>7</v></c>'
    '<c r="E1"><f>B1+1</f><v>4</v></c></row>'
)


def _book(functions: Functions | None = None, mode: str = "excel") -> xlrecalc.Workbook:
    data = package(ROWS, workbook_extra=EXCEL)
    return xlrecalc.load(io.BytesIO(data), functions=functions, recalc_on_load=mode)  # type: ignore[arg-type]


def test_registration_refuses_what_is_not_excels_and_custom_refuses_excels() -> None:
    f = Functions()
    with pytest.raises(ValueError, match="not one of Excel's functions"):
        f.override("MYWEBSERVICE", print)
    with pytest.raises(ValueError, match="override it instead"):
        f.custom("webservice", print)
    with pytest.raises(ValueError, match="compiled specially"):
        f.override("IFERROR", print)
    assert f.override("stdev.s", print) is f  # any case, chained
    assert f.overridden == frozenset({"_XLFN.STDEV.S"})


def test_an_override_receives_what_the_builtin_receives() -> None:
    seen = []
    f = Functions().override("ROUND", lambda x, d: seen.append((x, d)) or BUILTIN)
    assert xlrecalc.evaluate('=ROUND("2.25",1)', functions=f) == 2.3  # text converted first
    assert xlrecalc.evaluate("=ROUND({1.25,2.35},1)", functions=f) == ((1.3, 2.4),)
    assert seen == [(2.25, 1.0), (1.25, 1.0), (2.35, 1.0)]  # element by element
    assert xlrecalc.evaluate("=ROUND(1/0,1)", functions=f) == ErrorValue.DIV0  # never called
    assert len(seen) == 3


def test_omitted_references_and_results() -> None:
    got = []

    def fake(*args: object) -> object:
        got.append(args)
        return [[1, None], ["x", True]]

    f = Functions().override("WEBSERVICE", fake).custom("ROWSUM", lambda r: sum(r[0]))
    out = xlrecalc.evaluate('=WEBSERVICE("u",)', functions=f)
    assert out == ((1.0, 0.0), ("x", True))  # a blank result element shows as 0
    assert got == [("u", OMITTED)]
    assert xlrecalc.evaluate("=ROWSUM(A1:B1)", {"A1:B1": [[1, 2]]}, functions=f) == 3.0
    seen = []
    g = Functions().override(
        "ISREF", lambda r: seen.append(r) or (isinstance(r, Reference) and r.values() == ((5.0,),))
    )
    assert xlrecalc.evaluate("=ISREF(A2)", {"A2": 5}, functions=g) is True
    assert seen[0] == Reference(None, 2, 1, 2, 1)
    assert seen[0].a1 == "A2"
    xlrecalc.evaluate("=ISREF(A2)", functions=g, sheet="Data")
    assert seen[1].a1 == "'Data'!A2"


def test_a_function_value_is_called_with_public_values() -> None:
    """A ``LAMBDA`` argument takes what a cell can hold, an ``int`` and rows too, and gives it."""
    given = [2, 2.0, "a", True, None, ErrorValue.NA, [[1, 2]]]
    expected = ["21", "21", "a1", "TRUE1", "1", ErrorValue.NA, (("11", "21"),)]
    for value, result in zip(given, expected, strict=True):
        got = []
        f = Functions().custom("CALL1", lambda fn, v=value, got=got: got.append(fn(v)) or 0)
        g = Functions().override("MAP", lambda a, fn, v=value, got=got: got.append(fn(v)) or 0)
        xlrecalc.evaluate("=CALL1(LAMBDA(x,x&1))", functions=f)
        xlrecalc.evaluate("=MAP({1},LAMBDA(x,x&1))", functions=g)
        assert got == [result, result]
    blank = []
    h = Functions().custom("CALL1", lambda fn: blank.append(fn(None)) or 0)
    xlrecalc.evaluate("=CALL1(LAMBDA(x,x))", functions=h)
    assert blank == [None]


def test_a_custom_function_declines_a_call() -> None:
    """``UnsupportedError`` keeps the file's value and reports the cell; another error does not."""

    def declines(*args: object) -> object:
        raise UnsupportedError("no rate")

    def fails(*args: object) -> object:
        raise KeyError("rate")

    label = "EURO declined by its custom function"
    wb = _book(Functions().custom("EURO", declines))
    wb.recalculate(full=True)
    assert wb.value("Data!D1") == 7.0
    assert wb.report.unsupported == {"WEBSERVICE": 1, label: 1}
    assert wb.report.reasons[label] == "declined by a custom function"
    assert not wb.report.exceptions
    with pytest.raises(UnsupportedError, match=label):
        xlrecalc.evaluate("=EURO(1)", functions=Functions().custom("EURO", declines))
    wb = _book(Functions().custom("EURO", fails))
    wb.recalculate(full=True)
    assert wb.value("Data!D1") == ErrorValue.VALUE
    assert list(wb.report.exceptions.values()) == ["KeyError: 'rate'"]


def test_an_argument_left_empty_or_off_the_end() -> None:
    got = []
    f = Functions().override("FIXED", lambda *a: got.append(a) or BUILTIN)
    f.override("ROUND", lambda *a: got.append(a) or BUILTIN)
    for formula in ("=FIXED(2.5)", "=FIXED(2.5,)", "=ROUND(2.5,)"):
        xlrecalc.evaluate(formula, functions=f)
    assert got == [(2.5,), (2.5, OMITTED), (2.5, 0.0)]


def test_results_no_cell_holds_are_value_errors() -> None:
    f = Functions().override("WEBSERVICE", lambda u: object())
    assert xlrecalc.evaluate('=WEBSERVICE("u")', functions=f) == ErrorValue.VALUE
    g = Functions().override("WEBSERVICE", lambda u: float("inf"))
    assert xlrecalc.evaluate('=WEBSERVICE("u")', functions=g) == ErrorValue.NUM


def test_declining_and_absent_names() -> None:
    def decline(url: str) -> str:
        raise UnsupportedError("offline")

    f = Functions().override("WEBSERVICE", decline)
    with pytest.raises(UnsupportedError, match="WEBSERVICE declined by its override"):
        xlrecalc.evaluate('=WEBSERVICE("u")', functions=f)
    with pytest.raises(UnsupportedError):  # no override: Excel's function, not computed
        xlrecalc.evaluate('=WEBSERVICE("u")')
    assert xlrecalc.evaluate("=EURO(1)") == ErrorValue.NAME  # no custom function: #NAME?, Excel's
    h = Functions().override("WEBSERVICE", lambda u: BUILTIN)  # nothing to fall back on
    with pytest.raises(UnsupportedError):
        xlrecalc.evaluate('=WEBSERVICE("u")', functions=h)


def test_a_copy_is_taken() -> None:
    f = Functions()
    formula = xlrecalc.Formula.parse('=WEBSERVICE("u")', functions=f)
    f.override("WEBSERVICE", lambda u: "late")
    with pytest.raises(UnsupportedError):
        formula.evaluate({})


def test_overridden_cells_are_evaluated_on_load_and_their_dependents_follow() -> None:
    f = Functions().override("ROUND", lambda x, d: 10.0).custom("EURO", lambda x: x * 4)
    wb = _book(f)
    assert wb.value("Data!B1") == 10.0
    assert wb.value("Data!E1") == 11.0
    assert wb.value("Data!D1") == 7.0  # a custom function's cell keeps the value Excel computed
    assert wb.report.notes == [
        "formulas calling an overridden function are evaluated on load: ROUND"
    ]
    wb.set("Data!A1", 1)
    assert wb.value("Data!D1") == 4.0  # computed once something it reads changes


def test_off_still_means_off() -> None:
    f = Functions().override("ROUND", lambda x, d: 10.0)
    wb = _book(f, "off")
    assert wb.value("Data!B1") == 3.0
    assert wb.report.notes[0].startswith('recalc_on_load="off"')
    wb.recalculate(full=True)
    assert wb.value("Data!B1") == 10.0


def test_without_functions_nothing_changes() -> None:
    wb = _book()
    assert (wb.value("Data!B1"), wb.value("Data!C1"), wb.value("Data!D1")) == (3.0, "old", 7.0)
    wb.recalculate(full=True)
    assert wb.value("Data!C1") == "old"  # kept and reported
    assert wb.report.reasons == {"WEBSERVICE": "needs an override", "_XLL.EURO": "custom function"}


def test_volatility_follows_the_override() -> None:
    f = (
        Functions()
        .override("RAND", lambda: 0.5, volatile=False)
        .override("WEBSERVICE", lambda u: "new", volatile=True)
    )
    wb = _book(f)
    assert wb.value("Data!C1") == "new"
    assert "made volatile by functions=: WEBSERVICE" in wb.report.notes
    assert "made not volatile by functions=: RAND" in wb.report.notes


class _Plain:
    """An engine running Python's re untranslated, counting what it compiles."""

    def __init__(self) -> None:
        self.seen: list[tuple[str, bool]] = []

    def compile(self, pattern: str, *, case_sensitive: bool) -> object:
        import re

        self.seen.append((pattern, case_sensitive))
        if pattern == "decline":
            raise UnsupportedError("not here")
        if pattern == "slow":
            return _Slow()
        try:
            return re.compile(pattern, 0 if case_sensitive else re.IGNORECASE)
        except re.error as exc:
            raise ValueError(str(exc)) from exc


class _Slow:
    groups = 0
    groupindex: tuple[()] = ()

    def search(self, text: str, pos: int = 0) -> None:
        raise ValueError("past the match limit")

    def finditer(self, text: str) -> list[object]:
        raise ValueError("past the match limit")


def test_a_regex_engine_serves_the_three_functions_and_the_lookups() -> None:
    engine = _Plain()
    f = Functions(regex=engine)
    ev = xlrecalc.evaluate
    assert ev('=REGEXTEST("abc","B",1)', functions=f) is True
    assert ev('=REGEXEXTRACT("a1b22","\\d+",1)', functions=f) == (("1", "22"),)
    assert ev('=REGEXEXTRACT("x=1","(\\w)=(\\d)",2)', functions=f) == (("x", "1"),)
    assert ev('=REGEXREPLACE("a1b22","\\d+","#")', functions=f) == "a#b#"
    assert ev('=REGEXREPLACE("a1b22","\\d+","<$0>",-1)', functions=f) == "a1b<22>"
    assert ev('=XMATCH("b.", {"a1","b2"},3)', functions=f) == 2.0
    assert ("B", False) in engine.seen
    assert ("b.", True) in engine.seen  # the lookups' patterns are case sensitive
    assert ev('=REGEXTEST("a","(")', functions=f) == ErrorValue.VALUE
    assert ev('=REGEXTEST("a","slow")', functions=f) == ErrorValue.VALUE
    with pytest.raises(UnsupportedError, match="engine declined"):
        ev('=REGEXTEST("a","decline")', functions=f)
    # An override of one function takes it from the engine; the others keep it.
    g = Functions(regex=engine).override("REGEXTEST", lambda *a: "mine")
    assert ev('=REGEXTEST("a","a")', functions=g) == "mine"


def test_info_by_platform_file_and_override() -> None:
    ev = xlrecalc.evaluate
    assert ev('=INFO("system")', platform="mac") == "mac"
    assert ev('=INFO("SYSTEM")', platform="windows") == "pcdos"
    assert ev('=INFO("totmem")') == ErrorValue.NA
    assert ev('=INFO("system ")') == ErrorValue.VALUE
    with pytest.raises(UnsupportedError, match="outside a workbook"):
        ev('=INFO("recalc")')
    with pytest.raises(UnsupportedError, match="current folder"):
        ev('=INFO("directory")')
    folder = "C:\\work\\"
    f = Functions().override("INFO", lambda k: folder if k.lower() == "directory" else BUILTIN)
    assert ev('=INFO("directory")', functions=f) == folder
    assert ev('=INFO("release")', functions=f, platform="mac") == "16.115"
    wb = _book()
    wb.set_formula("Data!F1", '=INFO("origin")&INFO("recalc")&INFO("numfile")')
    assert wb.value("Data!F1") == "$A:$A$1Automatic1"
