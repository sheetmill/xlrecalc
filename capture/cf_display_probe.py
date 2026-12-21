"""Which cells Excel marks under a conditional format's rule types, read from what it displays.

    uv run python -m capture.cf_display_probe build SUITE PATH   the workbook only
    uv run python -m capture.cf_display_probe run SUITE [...]    Excel for Mac's capture

``run`` writes ``tests/captures/SUITE.tsv``.

Suites (:data:`SUITES`):

- ``cf_duplicates``: ``duplicateValues`` (and ``uniqueValues``) over pairs of values of every kind:
  a number and its text, texts differing in case, by ``=``'s folding (``ß``/``ss``, ``æ``/``ae``)
  or an accent, numbers equal to 15 digits or not, logicals and their text, ``""`` and a blank,
  errors of one text and two pairs (rich values, as ``capture/error_pairs_probe.py`` makes them),
  long texts.
- ``cf_duplicate_ranges``: the same two rules over whole ranges (:data:`RANGES`), each cell's mark
  against its own count over the rule's range (:func:`predicted`): numbers either side of a
  15-digit rounding midpoint, patterns beside what they match, number and error texts, empty text
  beside blanks, one rule over two areas.
- ``cf_rule_types``: the text, blank, error and date rule types (``containsText``,
  ``notContainsText``, ``beginsWith``, ``endsWith``, ``containsBlanks``, ``notContainsBlanks``,
  ``containsErrors``, ``notContainsErrors``, ``timePeriod``) over cells of each kind, each once
  with the formula Excel writes for the type and once or more with that formula edited (``TRUE``,
  ``FALSE``, another text), which tells whether Excel follows the formula or the type.
- ``cf_cfvo``: two-color scales whose low point is a ``formula`` (or a ``num``, ``percent`` or
  ``percentile`` whose value is a formula) with absolute and relative references, over ranges at
  different anchors; the fill of each cell gives the value Excel used.

One workbook, one sheet (``cf``). Row 1 is the control: a rule ``TRUE`` over B1, ``FALSE`` over
C1; a reading counts only when B1 shows the format and C1 does not. A1 holds 500 (:data:`ONE`).
Each case is one row from row 2: column A holds its operand, its values run from column B, and
its one rule covers its value cells (or the ranges it names, ``{r}`` its row). A rule's format is
a red fill and bold (a color scale has its own colors). Values: a float a number, a ``str``
text, a ``bool`` a logical, ``None`` no cell, a ``str`` starting ``=`` a formula Excel computes
on opening, :class:`Rich` an error held as a rich value (``errorType``).

Read for every value cell: the fill Excel displays (``r,g,b``), whether the font it displays is
bold, and the cell's text. Excel for Mac reads through ``display format`` one cell at a time
(``cf_read.applescript``); the Windows job (``capture/job.py``) reads the same with
``read_format`` (``display``) and ``read`` (``text``). Both write the same columns.
"""

from __future__ import annotations

import datetime as dt
import sys
import tempfile
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

from capture import _cli

HERE = Path(__file__).resolve().parent
SHEET = "cf"
FIRST = 2
"""The column of a case's first value (B); column A holds its operand."""
TOP = 2
"""The row of the first case; row 1 is the control."""
RED = "FFFF0000"
_VAL = 770000
"""Where a ``cfvo``'s placeholder values start."""
ONE = 500.0
"""A1's value: what a relative reference evaluated at A1 reads (``cf_cfvo``)."""
COLUMNS = "case, group, rule, cell, value (repr), text shown, fill (r,g,b), bold, marked"


@dataclass(frozen=True)
class Rich:
    """An error a rich value holds: ``#VALUE!`` in the cell, ``errorType`` in the record."""

    error_type: int
    label: str

    def __repr__(self) -> str:
        return f"Rich({self.error_type}, {self.label!r})"


@dataclass(frozen=True)
class Case:
    """One row: its values, and one rule over them (``{r}`` the row, ``{c}`` the first value)."""

    group: str
    name: str
    values: tuple[Any, ...]
    rule: dict[str, Any]
    formulas: tuple[str, ...] = ()
    ranges: str | None = None
    operand: Any = None
    cells: dict[str, Any] = field(default_factory=dict)
    """Other cells of the row, by column letter (``{"M": 5.0}``): what a reference may read."""


NA, DIV, EMPTY, CALC = "=NA()", "=1/0", '=""', "=_xlfn._xlws.FILTER(1,FALSE)"
VALUE = '="a"+1'


# cf_duplicates ---------------------------------------------------------------------------------

PAIRS: tuple[tuple[str, tuple[Any, ...]], ...] = (
    ("number and its text", (1.0, "1")),
    ("text and number", ("1", 1.0)),
    ("case", ("a", "A")),
    ("ss and sharp s", ("ss", "ß")),
    ("ae and ash", ("ae", "æ")),
    ("e and e acute", ("e", "é")),
    ("trailing space", ("a", "a ")),
    ("text 1 and ' 1'", ("1", " 1")),
    ("text 1 and 1.0", ("1", "1.0")),
    ("number 1 and text 1.0", (1.0, "1.0")),
    ("1 and the next double", (1.0, 1.0000000000000002)),
    ("equal to 15 digits", (2.0, 2.000000000000001)),
    ("equal to 13 digits", (2.0, 2.0000000000001)),
    ("0.3 and 0.1+0.2", (0.3, "=0.1+0.2")),
    ("TRUE and its text", (True, "TRUE")),
    ("TRUE and 1", (True, 1.0)),
    ("FALSE and 0", (False, 0.0)),
    ("empty text and blank", (EMPTY, None, 5.0)),
    ("two blanks", (None, None, 5.0)),
    ("two empty texts", (EMPTY, EMPTY)),
    ("0 and blank", (0.0, None, 5.0)),
    ("0 and empty text", (0.0, EMPTY)),
    ("two #N/A", (NA, NA)),
    ("error #N/A and #DIV/0!", (NA, DIV)),
    ("text #N/A and the error", ("#N/A", NA)),
    ("error #CALC! 15 and 14", (Rich(14, "#CALC! 15"), CALC)),
    ("error #CALC! 14 value and computed", (Rich(13, "#CALC! 14"), CALC)),
    ("error #VALUE! 1 and 3", (Rich(1, "#VALUE! 1"), VALUE)),
    ("error #UNKNOWN! 19 and 12", (Rich(18, "#UNKNOWN! 19"), Rich(11, "#UNKNOWN! 12"))),
    ("long texts, equal", ("x" * 300, "x" * 300)),
    ("long texts, differ at 300", ("x" * 299 + "a", "x" * 299 + "b")),
    ("long texts, differ at 200", ("x" * 199 + "a" + "x" * 100, "x" * 199 + "b" + "x" * 100)),
    ("three of one text", ("a", "A", "b", "a")),
    ("date and its number", ("=DATE(2026,1,1)", 46023.0)),
    # Texts that read as numbers by other spellings, error texts, criteria's own forms.
    ("3 and '3E0'", (3.0, "3E0")),
    ("3 and '03'", (3.0, "03")),
    ("3 and '3 '", (3.0, "3 ")),
    ("3 and '$3'", (3.0, "$3")),
    ("3 and '300%'", (3.0, "300%")),
    ("3 and '1/3/1900'", (3.0, "1/3/1900")),
    ("text 1 and 01", ("1", "01")),
    ("text 1/1/2026 and the date", ("1/1/2026", "=DATE(2026,1,1)")),
    ("text TRUE and true", ("TRUE", "true")),
    ("text #n/a and the error", ("#n/a", NA)),
    ("text #DIV/0! and the error", ("#DIV/0!", DIV)),
    ("text #CALC! and the error", ("#CALC!", CALC)),
    ("text #N/A and text #n/a", ("#N/A", "#n/a")),
    ("wildcard a* and ab", ("a*", "ab")),
    ("wildcard a? and ab", ("a?", "ab")),
    ("escaped a~* and a*", ("a~*", "a*")),
    ("operator <2 and 1", ("<2", 1.0)),
    ("operator =a and a", ("=a", "a")),
    ("operator >a and b", (">a", "b")),
    ("operator <>x and y", ("<>x", "y")),
)
UNIQUE_PAIRS = (
    "number and its text",
    "case",
    "empty text and blank",
    "equal to 15 digits",
    "error #CALC! 15 and 14",
    "TRUE and its text",
    "text #N/A and the error",
    "text 1 and ' 1'",
    "wildcard a* and ab",
)


def _duplicates() -> list[Case]:
    cases = [Case("duplicateValues", n, v, {"type": "duplicateValues"}) for n, v in PAIRS]
    by_name = dict(PAIRS)
    cases += [Case("uniqueValues", n, by_name[n], {"type": "uniqueValues"}) for n in UNIQUE_PAIRS]
    return cases


# cf_duplicate_ranges ---------------------------------------------------------------------------

RANGES: tuple[tuple[str, tuple[Any, ...], str | None], ...] = (
    # Numbers: one 15-digit decimal each, neighbors either side of a rounding midpoint.
    ("15 digits, across a midpoint",
     (2.0000000000000044, 2.000000000000005, 2.0000000000000053, 2.000000000000006), None),
    ("15 digits, one alone", (2.000000000000004, 2.0000000000000053, 2.000000000000014), None),
    ("15 digits, neighbors apart", (2.0000000000000044, 2.0000000000000053, 3.0), None),
    ("0.3 four ways", (0.29999999999999993, 0.3, 0.30000000000000004, "=0.1+0.2"), None),
    # Patterns: a text holding *, ? or ~ counts what it matches.
    ("a* beside ab and a~*", ("a*", "ab", "a~*", "ac"), None),
    ("a? and a* beside ab", ("ab", "a?", "a*", "b"), None),
    ("a~*, a* and a~~*", ("a~*", "a*", "a~~*"), None),
    ("* beside text, empty text and a blank", ("*", "x", EMPTY, None, 1.0), None),
    # Kinds: number text, error text, empty text and blanks.
    ("1 five ways", ("1", 1.0, " 1", "1.0", "01", 2.0), None),
    ("error texts beside errors", ("#N/A", NA, "#n/a", DIV, "#DIV/0!"), None),
    ("empty text beside blanks", (EMPTY, None, None, 5.0), None),
    ("blanks beside numbers", (None, None, 5.0, 6.0), None),
    ("two empty texts and a blank", (EMPTY, EMPTY, None), None),
    ("ss, sharp s and case", ("ss", "ß", "SS", "s"), None),
    # Two areas: cells outside the rule's range are not counted.
    ("areas B:C and F:G", ("x", "y", "x", "y", "x", "z"), "B{r}:C{r} F{r}:G{r}"),
)  # fmt: skip
"""Whole ranges for ``duplicateValues`` and ``uniqueValues``: name, values, the rule's ranges
(``None``: the values' cells)."""


def _duplicate_ranges() -> list[Case]:
    return [
        Case(group, name, values, {"type": group}, ranges=ranges)
        for group in ("duplicateValues", "uniqueValues")
        for name, values, ranges in RANGES
    ]


def predicted(case: Case, values: list[Any], row: int, platform: str) -> list[bool]:
    """The cells a ``duplicateValues`` or ``uniqueValues`` case marks, by each cell's own count.

    ``values`` are the case's values as Excel holds them once open (a formula's result). A cell of
    the rule's range is a duplicate when ``xlrecalc.equal(..., rule="duplicates")`` counts more
    than one cell of the range, itself included, unique when it counts at most one; a blank, or a
    cell outside the range, is neither.
    """
    import xlrecalc

    refs = value_cells(case, row)
    inside = set(in_range(case, row))
    counted = [v for r, v in zip(refs, values, strict=True) if r in inside]
    out: list[bool] = []
    for ref, x in zip(refs, values, strict=True):
        if x is None or ref not in inside:
            out.append(False)
            continue
        count = sum(xlrecalc.equal(x, y, rule="duplicates", platform=platform) for y in counted)
        out.append(count > 1 if case.group == "duplicateValues" else count <= 1)
    return out


def in_range(case: Case, row: int) -> list[str]:
    """The case's value cells its rule's range covers, in order."""
    refs = value_cells(case, row)
    if not case.ranges:
        return refs
    areas = [area.split(":") for area in _fill(case.ranges, row).split()]
    return [r for r in refs if any(_between(r, first, last) for first, last in areas)]


def _between(ref: str, first: str, last: str) -> bool:
    """Whether a one-row cell lies in a one-row area (same row): by its column letters."""

    def col(r: str) -> int:
        n = 0
        for ch in r.rstrip("0123456789"):
            n = n * 26 + ord(ch) - 64
        return n

    return col(first) <= col(ref) <= col(last)


# cf_rule_types ---------------------------------------------------------------------------------

KINDS: tuple[Any, ...] = (
    "abc", "xABx", "ab", "ba", "zz", 12.0, 0.0, True, "3", "  ", EMPTY, None, NA, DIV,
)  # fmt: skip
"""Text (containing ``ab``, beginning, ending, equal to it, not), numbers, a logical, a number
as text, spaces, empty text, a blank and two errors."""

TEXT_FORMULAS = {
    "containsText": ("containsText", 'NOT(ISERROR(SEARCH("{t}",{c})))'),
    "notContainsText": ("notContains", 'ISERROR(SEARCH("{t}",{c}))'),
    "beginsWith": ("beginsWith", 'LEFT({c},LEN("{t}"))="{t}"'),
    "endsWith": ("endsWith", 'RIGHT({c},LEN("{t}"))="{t}"'),
}
"""Each text type's operator and the formula Excel writes for it (``{t}`` the text)."""

BLANK_FORMULAS = {
    "containsBlanks": "LEN(TRIM({c}))=0",
    "notContainsBlanks": "LEN(TRIM({c}))>0",
    "containsErrors": "ISERROR({c})",
    "notContainsErrors": "NOT(ISERROR({c}))",
}

PERIODS = {
    "today": "FLOOR({c},1)=TODAY()",
    "yesterday": "FLOOR({c},1)=TODAY()-1",
    "tomorrow": "FLOOR({c},1)=TODAY()+1",
    "last7Days": "AND(TODAY()-FLOOR({c},1)<=6,FLOOR({c},1)<=TODAY())",
    "thisWeek": "AND(TODAY()-ROUNDDOWN({c},0)<=WEEKDAY(TODAY())-1,"
    "ROUNDDOWN({c},0)-TODAY()<=7-WEEKDAY(TODAY()))",
    "lastWeek": "AND(TODAY()-ROUNDDOWN({c},0)>=(WEEKDAY(TODAY())),"
    "TODAY()-ROUNDDOWN({c},0)<(WEEKDAY(TODAY())+7))",
    "nextWeek": "AND(ROUNDDOWN({c},0)-TODAY()>(7-WEEKDAY(TODAY())),"
    "ROUNDDOWN({c},0)-TODAY()<(15-WEEKDAY(TODAY())))",
    "thisMonth": "AND(MONTH({c})=MONTH(TODAY()),YEAR({c})=YEAR(TODAY()))",
    "lastMonth": "AND(MONTH({c})=MONTH(EDATE(TODAY(),0-1)),YEAR({c})=YEAR(EDATE(TODAY(),0-1)))",
    "nextMonth": "AND(MONTH({c})=MONTH(EDATE(TODAY(),0+1)),YEAR({c})=YEAR(EDATE(TODAY(),0+1)))",
}
"""Each ``timePeriod`` and the formula Excel writes for it."""

PERIOD_DAYS = (-40, -32, -14, -8, -7, -6, -1, 0, 1, 6, 7, 8, 14, 32, 40)
DATES: tuple[Any, ...] = (
    *(f"=TODAY(){d:+d}" for d in PERIOD_DAYS),
    "=TODAY()+0.5",
    "=TODAY()-0.5",
    "abc",
    True,
    None,
    NA,
)
"""Days around the day of the run (``TODAY()`` on opening), a time of day, text, a logical, a
blank and an error."""


def _rule_types() -> list[Case]:
    cases: list[Case] = []
    for kind, (operator, formula) in TEXT_FORMULAS.items():
        rule = {"type": kind, "operator": operator, "text": "ab"}
        for label, text in (("as written", formula.replace("{t}", "ab")),
                            ("formula TRUE", "TRUE"), ("formula FALSE", "FALSE"),
                            ("formula's text zz", formula.replace("{t}", "zz"))):  # fmt: skip
            cases.append(Case("text", f"{kind} 'ab', {label}", KINDS, rule, (text,)))
    for kind, formula in BLANK_FORMULAS.items():
        for label, text in (("as written", formula), ("formula TRUE", "TRUE"),
                            ("formula FALSE", "FALSE")):  # fmt: skip
            cases.append(Case("blanks", f"{kind}, {label}", KINDS, {"type": kind}, (text,)))
    for period, formula in PERIODS.items():
        rule = {"type": "timePeriod", "timePeriod": period}
        cases.append(Case("period", f"{period}, as written", DATES, rule, (formula,)))
    for period in ("today", "lastWeek"):
        rule = {"type": "timePeriod", "timePeriod": period}
        for text in ("TRUE", "FALSE"):
            cases.append(Case("period", f"{period}, formula {text}", DATES, rule, (text,)))
    # A formula whose result is an error, for each type.
    for kind, (operator, _) in TEXT_FORMULAS.items():
        rule = {"type": kind, "operator": operator, "text": "ab"}
        cases.append(Case("text", f"{kind} 'ab', formula NA()", KINDS, rule, ("NA()",)))
    for kind in BLANK_FORMULAS:
        cases.append(Case("blanks", f"{kind}, formula NA()", KINDS, {"type": kind}, ("NA()",)))
    rule = {"type": "timePeriod", "timePeriod": "today"}
    cases.append(Case("period", "today, formula NA()", DATES, rule, ("NA()",)))
    cases.append(Case("clock", "TODAY() on opening", ("=TODAY()",), {"type": "expression"},
                      ("FALSE",)))  # fmt: skip
    return cases


# cf_cfvo ---------------------------------------------------------------------------------------

LOW, HIGH = "FFFFFFFF", "FFFF0000"
"""A scale's colors: white at its low point, red at its high point."""
SPREAD: tuple[Any, ...] = tuple(float(100 * k) for k in range(10))
"""A case's values, 0 to 900, in B to K."""
AROUND = {"A": 300.0, "L": 700.0, "M": 250.0}
"""Cells beside the values a reference may read: A the operand, L and M beyond the range."""


def _scale(name: str, low: tuple[str, str], ranges: str | None = None, *,
           values: tuple[Any, ...] = SPREAD, cells: dict[str, Any] | None = None,
           operand: Any = 300.0, high: tuple[str, str] = ("num", "900")) -> Case:  # fmt: skip
    rule = {"type": "colorScale", "cfvo": (low, high)}
    return Case("scale", name, values, rule, ranges=ranges, operand=operand,
                cells=dict(AROUND if cells is None else cells))  # fmt: skip


def _cfvo() -> list[Case]:
    return [
        _scale("num 0 (control)", ("num", "0")),
        _scale("num 300 (control)", ("num", "300")),
        _scale("formula $A$r", ("formula", "$A${r}")),
        _scale("formula A{r}, range B:K", ("formula", "A{r}")),
        _scale("formula A{r}, range D:K", ("formula", "A{r}"), "D{r}:K{r}"),
        _scale("formula M{r}, range D:K", ("formula", "M{r}"), "D{r}:K{r}"),
        _scale("formula A{r}, areas F:K then B:E", ("formula", "A{r}"), "F{r}:K{r} B{r}:E{r}"),
        _scale("formula A{r+1}, next row's A", ("formula", "A{r+1}")),
        _scale("formula AVERAGE(B{r}:K{r})", ("formula", "AVERAGE(B{r}:K{r})")),
        _scale("formula AVERAGE($B${r}:$K${r})", ("formula", "AVERAGE($B${r}:$K${r})")),
        _scale("formula 200+100", ("formula", "200+100")),
        _scale("formula text", ("formula", '"300"')),
        _scale("formula NA()", ("formula", "NA()")),
        _scale("formula a blank cell", ("formula", "N{r}")),
        _scale("num $A$r", ("num", "$A${r}")),
        _scale("num A{r}", ("num", "A{r}")),
        _scale("percent $A$r (A 50)", ("percent", "$A${r}"), operand=50.0),
        _scale("percentile $A$r (A 50)", ("percentile", "$A${r}"), operand=50.0),
        _scale("percent 50 (control)", ("percent", "50")),
        _scale("percentile 50 (control)", ("percentile", "50")),
        _scale("high formula $L$r", ("num", "0"), high=("formula", "$L${r}")),
        # Where a relative reference lands: A1 holds 500 (ONE), B1 and C1 are blank.
        _scale("formula $A$1", ("formula", "$A$1")),
        _scale("formula B{r}", ("formula", "B{r}")),
        _scale("formula C{r}", ("formula", "C{r}")),
        _scale("formula D{r}, range D:K", ("formula", "D{r}"), "D{r}:K{r}"),
        _scale("formula B{r}, range D:K", ("formula", "B{r}"), "D{r}:K{r}"),
        _scale("formula B{r}, areas F:K then B:E", ("formula", "B{r}"), "F{r}:K{r} B{r}:E{r}"),
        _scale("formula F{r}, areas F:K then B:E", ("formula", "F{r}"), "F{r}:K{r} B{r}:E{r}"),
        _scale("num B{r}", ("num", "B{r}")),
        _scale("percent 25+25", ("percent", "25+25")),
        _scale("percentile 25+25", ("percentile", "25+25")),
        _scale("percent $A$1/10 (A1 500)", ("percent", "$A$1/10")),
        _scale("percentile $A$1/10 (A1 500)", ("percentile", "$A$1/10")),
        _scale("percentile 50+0", ("percentile", "50+0")),
    ]


SUITES: dict[str, Callable[[], list[Case]]] = {
    "cf_duplicates": _duplicates,
    "cf_duplicate_ranges": _duplicate_ranges,
    "cf_rule_types": _rule_types,
    "cf_cfvo": _cfvo,
}


# The workbook ----------------------------------------------------------------------------------


def _letter(n: int) -> str:
    out = ""
    while n:
        n, rem = divmod(n - 1, 26)
        out = chr(65 + rem) + out
    return out


def _fill(text: str, row: int) -> str:
    return (
        text.replace("{r+1}", str(row + 1))
        .replace("{r}", str(row))
        .replace("{c}", f"{_letter(FIRST)}{row}")
    )


def value_cells(case: Case, row: int) -> list[str]:
    """The cells a case reads: its values, B onward."""
    return [f"{_letter(FIRST + i)}{row}" for i in range(len(case.values))]


def _ranges(case: Case, row: int) -> str:
    if case.ranges:
        return _fill(case.ranges, row)
    return f"{_letter(FIRST)}{row}:{_letter(FIRST + len(case.values) - 1)}{row}"


def describe(case: Case) -> str:
    """The rule as the capture's ``rule`` column gives it (``{r}`` and ``{c}`` unfilled)."""
    rule = ", ".join(f"{k}={v}" for k, v in case.rule.items())
    formulas = " ~ ".join(case.formulas)
    ranges = f"; ranges {case.ranges}" if case.ranges else ""
    return f"{rule}{'; ' + formulas if formulas else ''}{ranges}"


def box(suite: str) -> str:
    """The range every read covers: A1 to the last value cell."""
    cases = SUITES[suite]()
    width = max(len(c.values) for c in cases)
    return f"{SHEET}!A1:{_letter(FIRST + width - 1)}{TOP + len(cases) - 1}"


def build(suite: str, path: Path) -> Path:
    """The suite's workbook at ``path``."""
    import openpyxl
    from openpyxl.formatting.rule import ColorScale, FormatObject, Rule
    from openpyxl.styles import Font, PatternFill
    from openpyxl.styles.colors import Color
    from openpyxl.styles.differential import DifferentialStyle

    from capture.error_pairs_probe import rich_errors

    def dxf() -> DifferentialStyle:
        fill = PatternFill(fill_type="solid", start_color=RED, end_color=RED)
        return DifferentialStyle(font=Font(bold=True), fill=fill)

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = SHEET
    ws["A1"] = ONE
    for ref, formula in (("B1", "TRUE"), ("C1", "FALSE")):
        ws.conditional_formatting.add(ref, Rule(type="expression", formula=[formula], dxf=dxf()))
    rich: dict[str, int] = {}
    vals: list[str] = []
    for k, case in enumerate(SUITES[suite]()):
        row = TOP + k
        for col, value in case.cells.items():
            ws[f"{col}{row}"] = value
        if case.operand is not None:  # after the cells beside: the operand is column A's
            ws[f"A{row}"] = case.operand
        for ref, value in zip(value_cells(case, row), case.values, strict=True):
            if value is None:
                continue
            if isinstance(value, Rich):
                rich[ref] = value.error_type
                value = float(900 + len(rich))  # a placeholder rich_errors replaces
            ws[ref] = value
        kwargs: dict[str, Any] = {k: v for k, v in case.rule.items() if k != "cfvo"}
        if case.rule["type"] == "colorScale":
            stops = []
            for t, v in case.rule["cfvo"]:
                vals.append(_fill(v, row))  # written as a placeholder _exact replaces
                stops.append(FormatObject(type=t, val=float(_VAL + len(vals))))
            scale = ColorScale(cfvo=stops, color=[Color(rgb=LOW), Color(rgb=HIGH)])
            ws.conditional_formatting.add(
                _ranges(case, row), Rule(type="colorScale", colorScale=scale)
            )
            continue
        kwargs["formula"] = [_fill(f, row) for f in case.formulas]
        ws.conditional_formatting.add(_ranges(case, row), Rule(dxf=dxf(), **kwargs))
    numbers = {
        cell.coordinate: cell.value
        for line in ws.iter_rows()
        for cell in line
        if isinstance(cell.value, float) and cell.coordinate not in rich
    }
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.xlsx"
        wb.save(raw)
        exact = Path(tmp) / "exact.xlsx" if rich else path
        _exact(raw, exact, numbers, vals)
        if rich:
            rich_errors(exact, path, rich)
    return path


def _exact(raw: Path, path: Path, numbers: dict[str, float], vals: list[str]) -> None:
    """``raw`` as ``path``: each number cell's text its ``repr`` (openpyxl rounds some), and
    each ``cfvo`` placeholder ``_VAL + k`` the ``k``-th of ``vals`` (openpyxl takes only a
    number or a reference)."""
    import re
    import zipfile
    from xml.sax.saxutils import quoteattr

    def exact(m: re.Match[str]) -> str:
        value = numbers.get(m[1])
        return m[0] if value is None else f'<c r="{m[1]}" t="n"><v>{value!r}</v>'

    with zipfile.ZipFile(raw) as source, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                text = re.sub(r'<c r="([A-Z]+\d+)" t="n"><v>[^<]*</v>', exact, data.decode())
                for k, val in enumerate(vals, 1):
                    pattern = f'val="{_VAL + k}(?:\\.0)?"'  # a formula's written as a float
                    text, n = re.subn(pattern, f"val={quoteattr(val)}", text)
                    assert n == 1, pattern
                data = text.encode()
            out.writestr(info, data)


# Reading ---------------------------------------------------------------------------------------


def rows(suite: str, read: Callable[[str], tuple[str, str, str]]) -> list[str]:
    """One line per value cell, ``read(cell)`` giving its text, fill (``r,g,b``) and boldness.

    ``marked`` is 1 where the cell shows the control's red fill and bold, 0 where it shows
    neither, ``mixed`` otherwise; a color scale's cells are ``-`` (their fill is the reading).
    """
    on, off = read("B1"), read("C1")
    if not (on[1] == "255,0,0" and on[2] == "true" and off[1] != on[1] and off[2] == "false"):
        sys.exit(f"the control does not read: on {on}, off {off}")
    lines = []
    for k, case in enumerate(SUITES[suite]()):
        row = TOP + k
        for ref, value in zip(value_cells(case, row), case.values, strict=True):
            text, fill, bold = read(ref)
            if case.rule["type"] == "colorScale":
                marked = "-"
            elif fill == on[1] and bold == "true":
                marked = "1"
            elif fill != on[1] and bold == "false":
                marked = "0"
            else:
                marked = "mixed"
            shown = text.replace("\t", " ").replace("\n", " ")
            lines.append("\t".join([case.name, case.group, describe(case), ref, repr(value),
                                    shown, fill, bold, marked]))  # fmt: skip
    return lines


def windows_reader(
    display: list[list[dict[str, Any]]], texts: list[list[Any]]
) -> Callable[[str], tuple[str, str, str]]:
    """``rows``' reader over a job's ``read_format`` (display) and ``read`` (text) grids."""

    def read(ref: str) -> tuple[str, str, str]:
        col = 0
        letters = ref.rstrip("0123456789")
        for ch in letters:
            col = col * 26 + ord(ch) - 64
        r, c = int(ref[len(letters) :]) - 1, col - 1
        cell = display[r][c]
        color = int(cell["interior.color"])
        fill = f"{color & 255},{color >> 8 & 255},{color >> 16 & 255}"
        bold = "true" if cell["font.bold"] is True else "false"
        text = texts[r][c]
        return ("" if text is None else str(text)), fill, bold

    return read


def job_steps(suite: str) -> list[dict[str, Any]]:
    """The Windows job's steps for the suite's workbook."""
    span = box(suite)
    return [
        {"op": "open"},
        {"op": "read_format", "id": "display", "range": span,
         "props": ["interior.color", "font.bold"], "display": True},
        {"op": "read", "id": "text", "range": span, "props": ["text"]},
        {"op": "close", "save": False},
    ]  # fmt: skip


def header(suite: str) -> list[str]:
    """The lines under the suite's first line that say what it holds."""
    return [
        "# generator: capture/cf_display_probe.py (cases in SUITES; a rule's format is a red",
        "#   fill and bold; read from the format Excel displays, against the control row 1)",
        f"# columns: {COLUMNS}",
    ]


def run(suite: str) -> Path:
    """Excel for Mac: open the suite's workbook, read every value cell, write the capture."""
    from capture.cf_probe import read as cf_read
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    path = CONTAINER / f"xlrecalc_{suite}.xlsx"
    path.unlink(missing_ok=True)
    build(suite, path)
    cases = SUITES[suite]()
    refs = ["B1", "C1"] + [r for k, c in enumerate(cases) for r in value_cells(c, TOP + k)]
    try:
        fields = cf_read(path, [f"{SHEET}|{r}" for r in refs])
    finally:
        path.unlink(missing_ok=True)
    if isinstance(fields, str):
        sys.exit(f"Excel refused the workbook: {fields}")
    got = {r: tuple(fields[3 * i : 3 * i + 3]) for i, r in enumerate(refs)}
    lines = [
        f"# suite: {suite}",
        f"# excel: {excel_version()} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        *header(suite),
        *rows(suite, lambda ref: got[ref]),  # type: ignore[arg-type,return-value]
    ]
    out = CAPTURES / f"{suite}.tsv"
    out.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return out


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.cf_display_probe", __doc__)
    building = _cli.action(actions, "build", "build a suite's workbook only")
    building.add_argument("suite", metavar="SUITE")
    building.add_argument("path", type=Path, metavar="PATH")
    running = _cli.action(actions, "run", "Excel for Mac's capture of each suite")
    running.add_argument("suites", nargs="+", metavar="SUITE")
    args = parser.parse_args(argv)
    if args.action == "build":
        print(build(args.suite, args.path))
    else:
        for suite in args.suites:
            print(run(suite))


if __name__ == "__main__":
    main()
