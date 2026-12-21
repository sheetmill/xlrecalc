"""``xlrecalc.file_formula``: the text a file stores for a formula typed in the formula bar.

Against the captures of Excel's own stored text: ``formula_bar`` and ``formula_bar_ranges``
(formulas set through a cell's legacy ``Formula``, so ``dynamic=False``) and ``marker_typed``
(typed into Excel 365's formula bar: a cell Excel marks as a dynamic array stores the dynamic
form, one it does not mark the legacy form; the two differ only where ``@`` is written).
"""

from __future__ import annotations

import ast
import io
import re
import zipfile
from pathlib import Path

import pytest

import xlrecalc
from tests.test_fileform import BAR_DIFFERENCES, rows

CAPTURES = Path(__file__).with_name("captures")
BAR = [r for suite in ("formula_bar", "formula_bar_ranges") for r in rows(suite)]


def _windows_rows() -> list[tuple[str, str, str, str | None]]:
    # The Windows twins: the Mac's typed formulas set through Formula2 (no limit of 255
    # characters), each with the cell's dynamic-array mark; NOT_SENT rows left out
    out = []
    for suite in ("formula_bar", "formula_bar_ranges"):
        text = (CAPTURES / "windows" / f"{suite}.tsv").read_text(encoding="utf-8")
        for line in text.splitlines():
            if line and not line.startswith("#"):
                tag, typed, saved, cm = (ast.literal_eval(x) if k else x
                                         for k, x in enumerate(line.split("\t")))  # fmt: skip
                if saved != "NOT_SENT":
                    out.append((tag, typed, saved, cm))
    return out


WINDOWS_BAR = _windows_rows()


def _evidence(platform: str) -> list[tuple[str, str]]:
    """(typed, saved) of the rows that are evidence: on the Mac, those AppleScript could set."""
    if platform == "windows":
        return [(typed, saved) for _tag, typed, saved, _cm in WINDOWS_BAR]
    pairs = [(ast.literal_eval(typed), ast.literal_eval(saved)) for _tag, typed, saved in BAR]
    return [(typed, saved) for typed, saved in pairs if len(typed) <= 256]


@pytest.mark.excel
@pytest.mark.parametrize("row", BAR, ids=lambda r: r[1][:40])
def test_the_legacy_text_is_excels(row):
    _tag, typed, saved = (ast.literal_eval(x) if k else x for k, x in enumerate(row))
    if len(typed) > 256:
        pytest.skip("AppleScript sets at most 255 characters of a formula")
    if saved == "REJECTED":
        return  # the formula bar refuses it; test_the_refusals_are_the_formula_bars covers it
    got = xlrecalc.file_formula(typed, dynamic=False)
    assert (got != saved) if typed in BAR_DIFFERENCES else (got == saved)


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_what_the_formula_bar_takes_is_never_refused(platform):
    # Every formula Excel took converts
    for typed, saved in _evidence(platform):
        if saved != "REJECTED":
            xlrecalc.file_formula(typed, dynamic=False)
            xlrecalc.file_formula(typed)


def test_windows_refuses_what_the_mac_refuses():
    # The same formulas, refused or taken alike on both platforms where both are evidence
    mac = dict(_evidence("mac"))
    windows = dict(_evidence("windows"))
    assert len(mac) > 2900
    both = mac.keys() & windows.keys()
    assert len(both) == len(mac) - 1  # the formula holding a URL, not sent
    assert {t: mac[t] == "REJECTED" for t in both} == {t: windows[t] == "REJECTED" for t in both}


@pytest.mark.excel
@pytest.mark.parametrize("row", WINDOWS_BAR, ids=lambda r: r[1][:40])
def test_the_windows_text_is_excels_for_the_mark_excel_gives(row):
    _tag, typed, saved, cm = row
    if saved == "REJECTED":
        return
    got = xlrecalc.file_formula(typed, dynamic=cm is not None)
    assert (got != saved) if typed in BAR_DIFFERENCES else (got == saved)


# The formula bar's refusals that file_formula takes, by kind: a reference that needs a table, a
# typed CR LF, a function the registry lacks, a value where a reference is needed (the kind of an
# argument, not its count: those of the criteria functions, COUNTBLANK and SUBTOTAL are refused as
# a file refuses them, capture reference_args), a LAMBDA parameter that is not a name
_TAKEN = {
    "structured reference": 3,
    "CR LF": 1,
    "not in the registry": 43,
    "a value for a reference": 16,
    "LAMBDA parameter": 5,
}
_REFERENCE_ARGUMENTS = frozenset({
    "AGGREGATE", "AVERAGEIF", "AVERAGEIFS", "COLUMN", "COUNTBLANK", "COUNTIF", "COUNTIFS", "MAXIFS",
    "MINIFS", "RANK", "RANK.AVG", "RANK.EQ", "ROW", "SUBTOTAL", "SUMIF", "SUMIFS",
})  # fmt: skip


def _kind(typed: str) -> str:
    from xlrecalc._formula import tokenize
    from xlrecalc._functions import SPECS
    from xlrecalc._grammar._tokens import Kind

    if "\r" in typed:
        return "CR LF"
    tokens = tokenize(xlrecalc.file_formula(typed))
    if any(t.kind is Kind.STRUCTURED for t in tokens):
        return "structured reference"
    name = tokens[0].text.upper()
    if name not in SPECS:
        return "not in the registry"
    bare = name.removeprefix("_XLFN.").removeprefix("_XLWS.")
    if bare in _REFERENCE_ARGUMENTS:
        return "a value for a reference"
    return "LAMBDA parameter" if bare == "LAMBDA" else f"unexplained: {typed}"


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_what_the_formula_bar_refuses_is_refused(platform):
    # Of the formulas Excel refused, every one is refused here but the kinds _TAKEN lists,
    # strictly: a call with the wrong number of arguments always is
    taken: dict[str, int] = {}
    for typed, saved in _evidence(platform):
        if saved == "REJECTED":
            try:
                xlrecalc.file_formula(typed, dynamic=False)
            except xlrecalc.FormulaError:
                continue
            kind = _kind(typed)
            taken[kind] = taken.get(kind, 0) + 1
    assert taken == _TAKEN


@pytest.mark.parametrize(
    ("text", "reason"),
    [
        ("=SUM()", "SUM with 0 arguments"),
        ("=abs(1,)", "ABS with 2 arguments"),
        ("=IF(1)", "IF with 1 argument"),
        ("=confidence.t(1,1)", "CONFIDENCE.T with 2 arguments"),
        ("=IFS(A1,1,A2)", "IFS with 3 arguments (they come in pairs)"),
        ("=SUM(1,NOW(2))", "NOW with 1 argument"),
    ],
)
def test_a_call_with_the_wrong_count_is_refused(text, reason):
    with pytest.raises(xlrecalc.FormulaError, match=re.escape(reason)):
        xlrecalc.file_formula(text)


@pytest.mark.parametrize(
    "text",
    [
        "=IF(,,)",  # missing arguments count
        "=SUM({1,2,3},(A1,A2))",  # an array's and a union's commas are not the call's
        "=LAMBDA(x,x+1)(2)",  # the call of a LAMBDA's result
        "=BYCOL(A1:B2)",  # the formula bar takes one argument
        "=myname(1,2,3)",  # a defined name, or a function the registry lacks
        "=_xll.ADDIN.RATE(1,2)",  # an add-in's function
    ],
)
def test_a_call_with_a_count_excel_takes_is_not_refused(text):
    xlrecalc.file_formula(text)


def _typed() -> list[tuple[str, str, str | None]]:
    # Capture typed_completion (Excel for Windows): each input typed with Enter, alerts on, and
    # what Excel did: stored (the formula it stored), or a box offering a correction or refusing
    path = CAPTURES / "windows" / "typed_completion.tsv"
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        if line and not line.startswith("#"):
            _key, typed, outcome, stored, _job, _digest = line.split("\t")
            out.append((ast.literal_eval(typed), outcome, ast.literal_eval(stored)))
    return out


TYPED = _typed()


@pytest.mark.parametrize(("typed", "outcome", "stored"), TYPED, ids=[t[0] for t in TYPED])
def test_no_correction_is_made(typed, outcome, stored):
    # What Excel stored as typed is taken; what it completed without asking (=SUM(A1:A3 stored as
    # =SUM(A1:A3)), offered to correct or refused is refused, and the cell keeps what it held
    from tests.xlsx_files import package

    if outcome == "stored" and stored == typed:
        assert xlrecalc.file_formula(typed) == typed[1:]
        return
    with pytest.raises(xlrecalc.FormulaError):
        xlrecalc.file_formula(typed)
    book = xlrecalc.load(io.BytesIO(package('<row r="1"><c r="A1"><v>1</v></c></row>')))
    with pytest.raises(xlrecalc.FormulaError):
        book.set_formula("B1", typed)
    assert book.formula("Data!B1") is None
    assert book.value("Data!B1") is None


def _excel_completes(typed: str) -> str | None:
    """What Excel's formula bar stores, without asking, for a formula typed left open; or None.

    The rule the capture's completed rows share: the formula begins with a function call (after
    minus signs, if any), whose opening parenthesis is its only one outside strings, with
    something after it, and the formula with ``)`` added is well formed. The package makes no
    such correction: this states Excel's rule, for the departure's statement only.
    """
    from xlrecalc._formula import FormulaSyntaxError, TokenizeError, parse, tokenize
    from xlrecalc._grammar._tokens import Kind

    try:
        tokens = tokenize(typed[1:])
    except TokenizeError:
        return None
    opens = [k for k, t in enumerate(tokens) if t.kind is Kind.OPEN]
    if len(opens) != 1 or any(t.kind is Kind.CLOSE for t in tokens):
        return None
    k = opens[0]
    if k == 0 or tokens[k - 1].kind is not Kind.FUNCTION or tokens[k + 1].kind is Kind.END:
        return None
    if any(t.kind is not Kind.OPERATOR or t.text != "-" for t in tokens[: k - 1]):
        return None
    try:
        parse(typed[1:] + ")")
    except (FormulaSyntaxError, TokenizeError):
        return None
    return typed + ")"


@pytest.mark.parametrize(("typed", "outcome", "stored"), TYPED, ids=[t[0] for t in TYPED])
def test_the_rule_holds_for_every_row(typed, outcome, stored):
    # Completed rows (=SUM(A1:A3, =-SUM(A1) follow the rule; every row with a box breaks it: a
    # second parenthesis (=ROUND(PI(),2, =SUM(A1,MAX(B1, =ROUND(PI()), or not well formed once
    # closed (=SUM(A1+, =SUM({1,2)
    completed = stored if outcome == "stored" and stored != typed else None
    assert _excel_completes(typed) == completed


def test_the_capture_holds_the_departure():
    # Excel adds the parenthesis to =SUM(A1:A3 without asking; the package refuses it
    rows = {typed: (outcome, stored) for typed, outcome, stored in TYPED}
    assert rows["=SUM(A1:A3"] == ("stored", "=SUM(A1:A3)")
    assert sum(o == "stored" and s != t for t, o, s in TYPED) == 28  # ARCHITECTURE §5.2
    assert sum(o != "stored" for _t, o, _s in TYPED) == 32


def _marker_rows() -> list[tuple[str, str, str | None]]:
    out = []
    text = (CAPTURES / "marker_typed.tsv").read_text(encoding="utf-8")
    for line in text.splitlines():
        if line.strip() and not line.startswith("#"):
            typed, stored, cm, *_ = (ast.literal_eval(x) for x in line.split("\t"))
            out.append((typed, stored, cm))
    return out


@pytest.mark.excel
@pytest.mark.parametrize("row", _marker_rows(), ids=lambda r: r[0][:40])
def test_the_text_is_excels_for_the_mark_excel_gives(row):
    typed, stored, cm = row
    assert xlrecalc.file_formula(typed, dynamic=cm is not None) == stored


def test_the_default_is_the_dynamic_form():
    assert xlrecalc.file_formula("=ifna(a1,0)") == "_xlfn.IFNA(A1,0)"
    assert xlrecalc.file_formula("=SUM(@A1:A3)") == "SUM(_xlfn.SINGLE(A1:A3))"
    assert xlrecalc.file_formula("=@A1:A3", dynamic=False) == "A1:A3"
    assert xlrecalc.file_formula("= 1 + 2 ") == " 1 + 2"  # as Excel stores it (formula_bar)


@pytest.mark.parametrize(
    "text",
    ["SUM(1)", "=SUM(", "=1+", "=SUM(\t1)", "=SUM( )", "=#SPILL!", "=#CALC!", 5],
)
def test_the_refusals_are_set_formulas(text):
    from tests.xlsx_files import package

    with pytest.raises(xlrecalc.FormulaError):
        xlrecalc.file_formula(text)  # type: ignore[arg-type]
    book = xlrecalc.load(io.BytesIO(package('<row r="1"><c r="A1"><v>1</v></c></row>')))
    with pytest.raises(xlrecalc.FormulaError):
        book.set_formula("B1", text)  # type: ignore[arg-type]


def test_it_is_the_text_set_formula_stores(tmp_path):
    # Workbook.set_formula then save: each cell's <f> is file_formula's text for the mark the
    # cell got
    from tests.xlsx_files import package

    path = tmp_path / "book.xlsx"
    path.write_bytes(
        package("".join(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c></row>' for r in (1, 2, 3)))
    )
    typed = ["=ifna(A1,0)", "=SUM(@A1:A3)", "=@A1:A3", "=A1:A3*2", "=sequence(2)", "= 1 + 2 "]
    book = xlrecalc.load(path)
    for k, text in enumerate(typed, 1):
        book.set_formula(f"C{k * 3}", text)
    out = tmp_path / "out.xlsx"
    book.save(out)
    with zipfile.ZipFile(out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    for k, text in enumerate(typed, 1):
        cell = re.search(rf'<c r="C{k * 3}"([^>]*)>(.*?)</c>', sheet, re.S)
        assert cell, text
        f = re.search(r"<f\b[^>]*>(.*?)</f>", cell.group(2), re.S)
        assert f, text
        stored = f.group(1).replace("&quot;", '"').replace("&amp;", "&").replace("&lt;", "<")
        marked = 'cm="' in cell.group(1)
        assert stored == xlrecalc.file_formula(text, dynamic=marked), (text, marked)


def test_it_is_public():
    assert "file_formula" in xlrecalc.__all__
