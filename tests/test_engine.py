"""The evaluator (ARCHITECTURE.md §7): loading, the trust rule, scheduling, the report."""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

from tests.xlsx_files import package
from xlrecalc import recalculate
from xlrecalc._engine import Engine, node
from xlrecalc._functions import REGISTRY, SPECS, function
from xlrecalc._load import load, refused_in_file
from xlrecalc._values import BLANK, ErrorValue

NA = ErrorValue.NA


def cells(**sheet: object) -> Engine:
    return Engine.from_cells({"S": dict(sheet)})


def value(engine: Engine, ref: str) -> object:
    from xlrecalc._formula._template import cell_axes

    r, c = cell_axes(ref, 0, 0)
    return engine.get(0, r.value, c.value)


# The text "#N/A" and the error #N/A stay distinct (§4.2) -------------------------------------


def test_text_and_error_in_operators():
    e = cells(A1="#N/A", A2="=NA()", B1='=A1="#N/A"', B2='=A2="#N/A"', B3="=A1=A2")
    e.recalculate()
    assert value(e, "B1") is True
    assert value(e, "B2") == NA
    assert isinstance(value(e, "B2"), ErrorValue)
    assert value(e, "B3") == NA
    assert isinstance(value(e, "B3"), ErrorValue)


def test_text_and_error_in_match_and_countif():
    e = cells(
        A1="#N/A",
        A2="=NA()",
        A3=1,
        B1='=MATCH("#N/A",A1:A3,0)',
        B2='=COUNTIF(A1:A3,"#N/A")',
        B3="=COUNTIF(A1:A3,A1)",
        B4='=COUNTIF(A1:A3,"*")',
        B5="=MATCH(NA(),A1:A3,0)",
    )
    e.recalculate()
    assert value(e, "B1") == 1.0  # MATCH finds the text only
    assert value(e, "B2") == 1.0  # the criterion "#N/A" counts the error, not the text
    assert value(e, "B3") == 1.0
    assert value(e, "B4") == 1.0  # the text is text, the error is not
    assert value(e, "B5") == NA


# Loading and the trust rule (§7.4) -------------------------------------------------------------

ROWS = (
    '<row r="1"><c r="A1"><v>2</v></c><c r="B1"><f>A1*3</f><v>999</v></c>'
    '<c r="C1"><f>B1+1</f><v>777</v></c><c r="D1"><f>A1+1</f></c>'
    '<c r="E1"><f>D1*10</f><v>555</v></c></row>'
)


def test_cached_values_are_trusted():
    e = load(
        io.BytesIO(
            package(ROWS, workbook_extra='<fileVersion appName="xl"/><calcPr calcId="191029"/>')
        )
    )
    e.recalculate()
    assert value(e, "B1") == 999.0  # trusted: the file's cached value
    assert value(e, "C1") == 777.0
    assert value(e, "D1") == 3.0  # no cached value: computed
    assert value(e, "E1") == 30.0  # depends on a stale cell: computed


def test_full_calculation_on_load_or_on_request():
    e = load(io.BytesIO(package(ROWS)), recalc_on_load="full")
    e.recalculate()
    assert (value(e, "B1"), value(e, "C1")) == (6.0, 7.0)
    flagged = package(
        ROWS,
        sheets='<sheet name="Data" sheetId="1" r:id="rId1"/></sheets>'
        '<calcPr calcId="191029" fullCalcOnLoad="1"/><sheets>',
    )
    e = load(io.BytesIO(flagged))
    e.recalculate()
    assert (value(e, "B1"), value(e, "C1")) == (6.0, 7.0)


def test_volatile_formulas_are_always_stale():
    e = load(io.BytesIO(package('<row r="1"><c r="A1"><f>TODAY()</f><v>1</v></c></row>')))
    e.recalculate()
    assert value(e, "A1") > 45000


def test_shared_formulas_take_the_masters_template():
    rows = (
        '<row r="1"><c r="A1"><v>1</v></c>'
        '<c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2</f></c></row>'
        '<row r="2"><c r="A2"><v>2</v></c><c r="B2"><f t="shared" si="0"/></c></row>'
        '<row r="3"><c r="A3"><v>3</v></c><c r="B3"><f t="shared" si="0"/></c></row>'
    )
    e = load(io.BytesIO(package(rows)))
    e.recalculate()
    assert [value(e, f"B{r}") for r in (1, 2, 3)] == [2.0, 4.0, 6.0]
    assert len(e.templates) == 1


def test_refused_formulas_keep_their_cached_value():
    rows = (
        '<row r="1"><c r="A1"><f>#SPILL!</f><v>102</v></c><c r="B1"><f>A1+1</f></c>'
        '<c r="C1"><f>-\t1</f><v>5</v></c></row>'
    )
    e = load(io.BytesIO(package(rows)))
    e.recalculate()
    assert value(e, "A1") == 102.0
    assert value(e, "B1") == 103.0
    assert value(e, "C1") == 5.0
    assert set(e.report.refused) == {("Data", 1, 1), ("Data", 1, 3)}


def test_a_refused_formula_without_a_cached_value_is_blank():
    """As Excel's repair leaves it (capture repair_uncached)."""
    rows = '<row r="1"><c r="A1"><f>#SPILL!</f><v/></c><c r="B1"><f>ISBLANK(A1)</f></c></row>'
    e = load(io.BytesIO(package(rows)))
    e.recalculate()
    assert value(e, "A1") is BLANK
    assert value(e, "B1") is True


@pytest.mark.parametrize(
    ("text", "refused"),
    [
        ("1+1", False),
        ("#N/A", False),
        ("#SPILL!", True),
        ("#CALC!", True),
        ("A1#", True),
        ("-\t1", True),
        ("SUM( )", True),
        ("SUM()", False),
        ("SUM( A1 )", False),
        ("AREAS(1)", True),
        ('_xlfn.ISFORMULA("a")', True),
        ("_xlfn.FORMULATEXT({1,2})", True),
        ("AREAS(#N/A)", True),
        ("AREAS(A1)", False),
        ("_xlfn.ISFORMULA(#REF!)", False),
        ("_xlfn.FORMULATEXT((A1,B1))", False),
    ],
)
def test_refused_in_file(text, refused):
    assert (refused_in_file(text) is not None) is refused


def test_legacy_array_formulas_are_evaluated_and_fill_their_range():
    rows = (
        '<row r="1"><c r="A1"><f t="array" ref="A1:A3">B1:B2*2</f></c><c r="B1"><v>1</v></c>'
        '</row><row r="2"><c r="B2"><v>3</v></c></row>'
        '<row r="4"><c r="A4"><f t="array" ref="A4">SUM(B1:B2*2)</f></c></row>'
    )
    e = load(io.BytesIO(package(rows)))
    e.recalculate()
    assert [value(e, f"A{r}") for r in (1, 2, 3, 4)] == [2.0, 6.0, ErrorValue.NA, 8.0]
    assert not e.report.unsupported


# Scheduling and the report (§7.1, §7.2, §7.6) -------------------------------------------------


def test_long_chain_is_iterative():
    sheet = {"A1": 1}
    for r in range(2, 20001):
        sheet[f"A{r}"] = f"=A{r - 1}+1"
    e = Engine.from_cells({"S": sheet})
    e.recalculate()
    assert value(e, "A20000") == 20000.0


def test_circular_references_and_their_dependents_are_empty_text():
    e = cells(A1="=B1+1", B1="=C1+1", C1="=A1+1", D1="=A1*2", E1="=D1+F1", F1=1, G1="=F1+1")
    report = e.recalculate()
    on_or_after = {("S", 1, c) for c in (1, 2, 3, 4, 5)}
    assert report.circular == on_or_after
    for ref in ("A1", "B1", "C1", "D1", "E1"):
        assert value(e, ref) == ""
    assert value(e, "G1") == 2.0


def test_reading_a_cycle_first_settles_its_dependents():
    e = cells(A1="=A1+1", B1="=A1*2")
    assert value(e, "A1") == ""  # evaluates only what A1 needs, and finds the cycle
    assert value(e, "B1") == ""


def test_unsupported_functions_and_their_dependents():
    e = cells(A1="=NOSUCHFUNCTION(1)", B1="=A1+1", C1="=2")
    report = e.recalculate()
    assert value(e, "A1") == ErrorValue.NAME
    assert report.unsupported["NOSUCHFUNCTION"] >= 1
    assert {("S", 1, 1), ("S", 1, 2)} <= report.uncomputed
    assert ("S", 1, 3) not in report.uncomputed


def test_an_internal_error_is_contained():
    @function("_TESTBOOM", "number")
    def _boom(ctx, x):
        raise RuntimeError("boom")

    try:
        e = cells(A1="=_TESTBOOM(1)", B1="=1+1")
        report = e.recalculate()
        assert value(e, "A1") == ErrorValue.VALUE
        assert value(e, "B1") == 2.0
        assert "RuntimeError: boom" in report.exceptions[("S", 1, 1)]
    finally:
        REGISTRY.pop("_TESTBOOM")
        SPECS.pop("_TESTBOOM")  # generated suites (empty_args) read SPECS


def test_changing_a_value_recomputes_its_dependents():
    e = cells(A1=1, B1="=A1*2", C1="=B1+A1", D1="=7")
    e.recalculate()
    assert value(e, "C1") == 3.0
    e.set_value(0, 0, 0, 10.0)
    assert value(e, "C1") == 30.0
    assert value(e, "B1") == 20.0


def test_defined_names():
    e = cells(A1=5, A2=6, B1="=SUM(Data)", B2="=Rate*2")
    e.define_name("Data", "S!$A$1:$A$2")
    e.define_name("Rate", "0.5")
    e.recalculate()
    assert value(e, "B1") == 11.0
    assert value(e, "B2") == 1.0


def test_implicit_intersection_and_top_level_snapping():
    e = cells(A1=1, A2=2, A3=3, B2="=A:A*10", B3="=0.1+0.2-0.3", B4="=(0.1+0.2-0.3)")
    e.recalculate()
    assert value(e, "B2") == 20.0
    assert value(e, "B3") == 0.0
    assert value(e, "B4") == pytest.approx(5.55e-17)


def test_blank_results_are_zero():
    e = cells(B1="=A1", B2="=IF(TRUE,A1)")
    e.recalculate()
    assert value(e, "B1") == 0.0
    assert value(e, "A1") is BLANK


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        ("=SUMPRODUCT(--(A1:A3>0))", 3.0),  # an array argument: the range is an array
        ("=SUM((A1:A3)*2)", 2.0),  # elsewhere an operator takes the implicit intersection
        ("=IF(A:A>0,1)", 1.0),
        ("=SUM({1,2}*2)", 6.0),  # an array constant is an array anywhere
        ("=SUM(A1:A3)*2", 12.0),
        ("=INDEX(A1:A3*2,2)+1", 5.0),
        ("=SUM(A1:A3,-A1)", 5.0),
        ("=SUM(ABS({-1,-2}))", 3.0),  # a one-value function over an array, element by element
    ],
)
def test_legacy_formulas_over_ranges_and_arrays(formula, expected):
    """As Excel computes a legacy formula (capture arrays); the formula is in B1, row 1."""
    e = cells(A1=1, A2=2, A3=3, B1=formula)
    e.recalculate()
    assert value(e, "B1") == expected


def test_a_changed_formula_makes_its_dependents_stale_for_reads():
    e = cells(A1=2, B1="=A1*3", C1="=B1+1")
    assert value(e, "C1") == 7.0
    e.set_formula(0, 0, 1, "A1*10")
    assert value(e, "C1") == 21.0  # read directly, without recalculate()


# What is left gives an error by design: no condition met, no case matched, an array in one cell.
# TRIMRANGE gives a reference of four cells, which a legacy cell intersects: #VALUE! in Excel too.
# Excel for Mac does not know FILTERXML (#NAME?); its baseline is a value on Windows.
_BASELINE_IS_AN_ERROR = (
    "_xlfn.IFS(FALSE", "_xlfn.SWITCH(2,1", "TRANSPOSE(", "_xlfn.TRIMRANGE(", "_xlfn.FILTERXML(",
)  # fmt: skip


def test_refused_in_file_agrees_with_excel_on_empty_arguments():
    """Every formula with an empty argument Excel refused is refused, and none it computed."""
    captures = Path(__file__).parent / "captures"
    text = (captures / "empty_args_refused.tsv").read_text(encoding="utf-8")
    refused = [line for line in text.split("\n") if not line.startswith("# ")]
    assert [f for f in refused if f and refused_in_file(f) is None] == []
    rows = (captures / "empty_args.tsv").read_text(encoding="utf-8").split("\n")
    computed = [r.split("\t")[3] for r in rows if r.startswith("empty_args\t")]
    assert len(computed) > 500
    assert [f for f in computed if refused_in_file(f) is not None] == []


def test_refused_in_file_agrees_with_excel_on_database_arguments():
    """A database function's first argument must be a reference or ``#REF!``, as Excel requires."""
    captures = Path(__file__).parent / "captures"
    text = (captures / "database_refused.tsv").read_text(encoding="utf-8")
    refused = [line for line in text.split("\n") if not line.startswith("# ")]
    assert len([f for f in refused if f]) == 192
    assert [f for f in refused if f and refused_in_file(f) is None] == []
    rows = (captures / "database_family.tsv").read_text(encoding="utf-8").split("\n")
    computed = [
        r.split("\t")[3].replace("{1}", "B1") for r in rows if r.startswith("database_family\t")
    ]
    assert len(computed) > 1600
    assert [f for f in computed if refused_in_file(f) is not None] == []


def test_refused_in_file_agrees_with_excel_on_reference_arguments():
    """Where a criteria function, COUNTBLANK or SUBTOTAL takes a range, Excel takes a reference,
    #REF! or a call that can give one, and refuses the file for anything else; every formula of
    every captured suite opened, so none of them is refused."""
    captures = Path(__file__).parent / "captures"
    text = (captures / "reference_args.tsv").read_text(encoding="utf-8")
    rows = [line.rsplit("\t", 1) for line in text.split("\n") if line and not line.startswith("#")]
    assert len(rows) == 595
    assert [f for f, opened in rows if (refused_in_file(f) is None) != (opened == "opens")] == []
    windows = (captures / "windows" / "reference_args.tsv").read_text(encoding="utf-8")
    on_windows = [line.split("\t")[:2] for line in windows.split("\n") if line[:1] not in "#"]
    assert [tuple(r) for r in on_windows] == [tuple(r) for r in rows]  # the same on both
    opened = []
    for path in sorted(captures.glob("*.tsv")):
        for line in path.read_text(encoding="utf-8").split("\n"):
            fields = line.split("\t")
            if (
                len(fields) > 4
                and fields[0] == path.stem
                and _REFERENCE_FUNCTIONS.search(fields[3])
            ):
                opened.append(re.sub(r"\{\d+\}", "B1", fields[3]))  # an input cell
    assert len(opened) > 1000
    assert [f for f in opened if refused_in_file(f) is not None] == []


_REFERENCE_FUNCTIONS = re.compile(r"SUMIF|AVERAGEIF|COUNTIF|COUNTBLANK|MAXIFS|MINIFS|SUBTOTAL")


def test_a_lone_surrogate_is_written_as_excel_stores_it(tmp_path):
    """``MIDB`` can cut a character in two; the file holds ``_xDE00_``, as Excel saves it."""
    openpyxl = pytest.importorskip("openpyxl")
    book = openpyxl.Workbook()
    book.active["B1"] = "\U0001f600ab"
    book.active["A1"] = "=MIDB(B1,2,2)"
    source, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    book.save(source)
    recalculate(source, out, recalc_on_load="full")
    with zipfile.ZipFile(out) as written:
        assert "<v>_xDE00_a</v>" in written.read("xl/worksheets/sheet1.xml").decode("utf-8")


def test_every_empty_argument_row_has_a_baseline_that_is_no_error():
    """A row can only show what its empty argument does if the rest of the call is valid."""
    rows = (Path(__file__).parent / "captures" / "empty_args.tsv").read_text(encoding="utf-8")
    baselines = {}
    for row in rows.split("\n"):
        if row.startswith("empty_args\t"):
            fields = row.split("\t")
            if ",," not in fields[3] and "(," not in fields[3] and ",)" not in fields[3]:
                baselines.setdefault(fields[1], []).append((fields[3], fields[5], fields[6]))
    assert len(baselines) > 300
    errors = [
        f for rows in baselines.values() if all(r[1] == "e" for r in rows) for f, _, _ in rows
    ]
    assert [f for f in errors if not f.startswith(_BASELINE_IS_AN_ERROR)] == []


def test_a_workbook_qualified_name_against_excel():
    """``[0]!Rate`` is the workbook-level name, from any sheet (capture ``workbook_name``)."""
    engine = Engine.from_cells({"s": {"B1": 3.0, "B2": 4.0, "B3": 5.0}, "t": {"B1": 50.0}})
    engine.define_name("Rate", "s!$B$1")
    engine.define_name("Range", "s!$B$1:$B$3")
    engine.define_name("Rate", "t!$B$1", 1)
    lines = (Path(__file__).parent / "captures" / "workbook_name.tsv").read_text(encoding="utf-8")
    rows = [line.split("\t") for line in lines.splitlines() if not line.startswith("#")]
    assert len(rows) == 7
    for sheet, row, formula, *_ in rows:
        engine.set_formula(engine.sheet_index(sheet), int(row) - 1, 0, formula)
    engine.recalculate(full=True)
    for sheet, row, formula, _, kind, value in rows:
        got = engine.get(engine.sheet_index(sheet), int(row) - 1, 0)
        expected = ErrorValue(value) if kind == "e" else float(value)
        assert got == expected, (sheet, row, formula)
    assert not engine.report.uncomputed


def test_linest_with_several_regressors_is_computed():
    """Several x columns are fitted (capture linest_multi): an exact plane comes back as its
    coefficients, last column first; an x range of another size is #REF!."""
    e = Engine()
    s = e.add_sheet("s")
    for r, (a, b) in enumerate([(1, 2), (2, 1), (3, 4), (4, 3), (5, 6)]):
        for col, v in enumerate((a, b, 1 + 2 * a + 3 * b)):  # y = 1 + 2a + 3b
            e.sheets[s].set(r, col, float(v))
    for c in range(3):
        e.set_formula(s, c, 5, f"INDEX(LINEST(C1:C5,A1:B5),1,{c + 1})")
    e.set_formula(s, 3, 5, "INDEX(LINEST(C1:C5,A1:A5),1,1)")
    e.set_formula(s, 4, 5, "LINEST(C1:C5,A1:A4)")
    e.recalculate(full=True)
    for c, want in enumerate((3.0, 2.0, 1.0)):
        assert abs(e.get(s, c, 5) - want) < 1e-12
    assert e.get(s, 4, 5) == ErrorValue.REF
    assert not e.report.unsupported
    assert not e.report.uncomputed


def test_a_computed_database_criterion_selects_what_its_written_twin_selects():
    """A formula under a name the database lacks is evaluated per record: ``A2>3`` is ``>3``."""
    e = Engine()
    s = e.add_sheet("s")
    sheet = e.sheets[s]
    sheet.set(0, 0, "N")
    sheet.set(0, 1, "V")
    for i in range(5):
        sheet.set(1 + i, 0, float(i + 1))
        sheet.set(1 + i, 1, float(10 * (i + 1)))
    sheet.set(0, 3, "Big")
    e.set_formula(s, 1, 3, "A2>3")
    sheet.set(0, 4, "N")
    sheet.set(1, 4, ">3")
    e.set_formula(s, 0, 6, 'DSUM(A1:B6,"V",D1:D2)')
    e.set_formula(s, 1, 6, 'DSUM(A1:B6,"V",E1:E2)')
    e.recalculate(full=True)
    assert e.get(s, 0, 6) == e.get(s, 1, 6) == 90.0
    assert not e.report.unsupported


def test_a_name_in_another_workbook_is_reported_like_any_external_reference():
    """``[1]!Rate`` names another workbook's name; ``[1]Other!B2`` was already reported."""
    engine = Engine.from_cells({"S": {"A1": "=[1]!Rate/100", "A2": "=[1]Other!B2"}})
    engine.recalculate(full=True)
    assert engine.get(0, 0, 0) == engine.get(0, 1, 0) == ErrorValue.NAME
    assert engine.report.unsupported["external or 3-D reference"] == 2
    assert {str(c) for c in engine.report.uncomputed} == {"S!A1", "S!A2"}


def test_a_bare_prefixed_name_in_a_file_is_reported_with_its_fix(tmp_path):
    """A function written without the prefix Excel gives it in a file is a name Excel does not know.

    Excel shows #NAME? for each name it writes with a prefix, written so, whatever value the file
    caches (capture bare_names), and refuses the file for SORT and FILTER (captures dyn_*). The
    cell is computed, and the report names the cause and the prefix to write.
    """
    import xlrecalc
    from tests.xlsx_files import package

    cells = (
        '<c r="A1"><v>1</v></c>'
        '<c r="B1"><f>XLOOKUP(1,A1:A1,A1:A1)</f></c>'
        '<c r="C1"><f>TEXTJOIN(",",TRUE,A1)</f></c>'
        '<c r="D1"><f>_xlfn.XLOOKUP(1,A1:A1,A1:A1)</f></c>'
        '<c r="E1"><f>NOSUCHFN(A1)</f></c>'
        '<c r="F1"><f>SORT(A1:A1)</f><v>1</v></c>'
        '<c r="G1"><f>XLOOKUP(1,A1:A1,A1:A1)</f><v>5</v></c>'
    )
    path = tmp_path / "bare.xlsx"
    path.write_bytes(package(f'<row r="1">{cells}</row>'))
    report = xlrecalc.recalculate(path, tmp_path / "out.xlsx")
    assert report.unsupported == {
        "XLOOKUP written without the _xlfn. prefix Excel requires; Excel shows #NAME?": 2,
        "TEXTJOIN written without the _xlfn. prefix Excel requires; Excel shows #NAME?": 1,
        "NOSUCHFN": 1,
    }
    assert not report.from_kept
    assert report.uncomputed == {xlrecalc.CellRef("Data", 1, 5)}  # NOSUCHFN: no cached value
    assert report.refused == {
        xlrecalc.CellRef("Data", 1, 6): (
            "SORT written without Excel's file prefix (_xlfn._xlws.): Excel refuses the file"
        )
    }
    wb = xlrecalc.load(tmp_path / "out.xlsx")
    assert wb.value("D1") == 1.0
    assert [wb.value(c) for c in ("B1", "C1", "G1")] == [xlrecalc.ErrorValue.NAME] * 3


@pytest.mark.parametrize(
    ("kind", "extra", "parts"),
    [
        ("another program", "", {}),
        ("Excel", '<fileVersion appName="xl"/><calcPr calcId="191029"/>', {}),
        ("a VBA project", "", {"xl/vbaProject.bin": "VBA"}),
    ],
)
def test_a_bare_prefixed_name_is_excel_s_name_or_a_macro_s(kind, extra, parts):
    """A name Excel writes with a prefix, found without it: in a file another program wrote, the
    name Excel does not know (#NAME?, capture bare_names); in a file Excel saved, or one holding a
    VBA project, a macro's or an add-in's function by that name (Excel never writes its own bare),
    whose cached value is kept and reported as for any unknown function."""
    import io

    import xlrecalc
    from tests.xlsx_files import package

    cells = (
        '<c r="A1"><v>1</v></c>'
        '<c r="B1" t="e"><f>Concat("C",A1:A1,"Q")</f><v>#VALUE!</v></c>'
        '<c r="C1"><f>B1</f><v>0</v></c>'
    )
    data = package(f'<row r="1">{cells}</row>', workbook_extra=extra, extra_parts=parts)
    wb = xlrecalc.load(io.BytesIO(data))
    report = wb.recalculate(full=True)
    if kind == "another program":
        assert wb.value("B1") == xlrecalc.ErrorValue.NAME
        assert report.unsupported == {
            "CONCAT written without the _xlfn. prefix Excel requires; Excel shows #NAME?": 1
        }
        assert not report.from_kept
    else:
        assert wb.value("B1") == xlrecalc.ErrorValue.VALUE  # the file's value
        assert report.unsupported == {
            "CONCAT without the _xlfn. prefix in a file Excel saved: a macro's or an add-in's "
            "function, which keeps the file's value": 1
        }
        assert report.from_kept == {xlrecalc.CellRef("Data", 1, 2), xlrecalc.CellRef("Data", 1, 3)}


def test_number_literals_as_excel_takes_them_in_a_file():
    """A literal from 1E+308 up, or below 1E-309, makes Excel refuse the file; others are read as
    Excel reads them, 15 digits cut, a value below the smallest double as 0 (number_literals)."""
    import io

    from capture._file import text_escape

    from tests.test_captures import same
    from tests.xlsx_files import package
    from xlrecalc._load import load, refused_in_file
    from xlrecalc._values import ErrorValue

    lines = (Path(__file__).parent / "captures" / "number_literals.tsv").read_text("utf-8")
    rows = [line.split("\t") for line in lines.splitlines() if not line.startswith("#")]
    assert len(rows) >= 25
    for formula, outcome, _saved, value in rows:
        if outcome == "refused":
            assert refused_in_file(formula), formula
            continue
        assert refused_in_file(formula) is None, formula
        sheet = f'<row r="1"><c r="A1"><f>{text_escape(formula)}</f></c></row>'
        engine = load(io.BytesIO(package(sheet)))
        engine.recalculate()
        kind, _, text = value.partition(":")
        want = float(text) if kind == "n" else ErrorValue(text)
        assert same(engine.get(0, 0, 0), want), (formula, engine.get(0, 0, 0), want)


@pytest.mark.parametrize("others", [4, 40])  # a large stale set (store order), a small one
@pytest.mark.parametrize("first", ["B1", "B2"])
def test_stale_cells_are_evaluated_in_one_order_however_they_were_marked(
    first: str, others: int
) -> None:
    """Stale cells are evaluated in an order that depends only on which are stale: which cells
    pass a step limit, and the order of ``RAND``'s draws, do not depend on the order they became
    stale. B1 and B2 share a slot of the set's table, where it keeps the order they were added."""
    cells = {"A1": "1", "B1": "=A1+1", "B2": "=A1+2"}
    cells.update({f"C{r}": f"={r}" for r in range(1, others + 1)})
    engine = Engine.from_cells({"S": cells})
    engine.recalculate()
    computed: list[int] = []
    compute = engine._compute

    def spy(n: int) -> None:
        computed.append(n)
        compute(n)

    engine._compute = spy  # type: ignore[method-assign]
    nodes = {"B1": node(0, 0, 1), "B2": node(0, 1, 1)}
    engine.stale.clear()
    engine.stale.add(nodes[first])
    engine.stale.add(nodes["B2" if first == "B1" else "B1"])
    engine.recalculate()
    assert computed == [nodes["B1"], nodes["B2"]]


def _database(**extra: object) -> Engine:
    """A database in A1:B4 (K: 1, 2, 3; V: 10, 20, 30) and a computed criterion in D1:D2."""
    return cells(A1="K", B1="V", A2=1.0, A3=2.0, A4=3.0, B2=10.0, B3=20.0, B4=30.0, D1="Calc",
                 **extra)  # fmt: skip


def test_a_computed_criterion_moves_with_each_record():
    e = _database(D2="=A2>1", F1='=DSUM(A1:B4,"V",D1:D2)')
    report = e.recalculate()
    assert value(e, "F1") == 50.0
    assert not report.unsupported


def test_a_computed_criterion_reads_absolute_rows_where_they_are():
    """Capture database_family: an absolute row is read wherever it is, and an edit there
    reaches the call through the criteria cell."""
    e = _database(D2="=B2>H$1", H1=15.0, F1='=DSUM(A1:B4,"V",D1:D2)')
    report = e.recalculate()
    assert value(e, "F1") == 50.0
    assert not report.unsupported
    e.set_value(0, 0, 7, 25.0)  # H1
    e.recalculate()
    assert value(e, "F1") == 30.0


def test_a_moved_reference_outside_the_records_fails_the_record():
    """Capture database_family: beside the database, its header, or below it."""
    e = _database(D2="=H2>0", H2=1.0, H3=1.0, H4=1.0, F1='=DSUM(A1:B4,"V",D1:D2)',
                  E2="=A3<3", G1='=DSUM(A1:B4,"V",E1:E2)', E1="Calc")  # fmt: skip
    e.recalculate()
    assert value(e, "F1") == 0.0
    assert value(e, "G1") == 10.0  # A3, A4 for the first two records; A5 for the last fails


def test_a_computed_criterion_calling_a_name_is_reported():
    e = _database(D2="=B2>Limit", F1='=DSUM(A1:B4,"V",D1:D2)')
    e.define_name("Limit", "S!$H$1")
    report = e.recalculate()
    assert report.unsupported
    assert ("S", 1, 6) in report.uncomputed
