"""The capture suites: cases whose results Excel computes (``capture/pipeline.py``).

Every case is written for this project. New cases go at the end of their suite so earlier case
numbers stay stable.
"""

from __future__ import annotations

import ast
import itertools
import math
import random
from collections.abc import Callable
from dataclasses import dataclass
from pathlib import Path

from capture.pipeline import EMPTY_TEXT, Case, FormulaInput, Input
from xlrecalc._grammar._prefixes import PREFIXES
from xlrecalc._values import ErrorValue

NA = ErrorValue.NA


@dataclass(frozen=True)
class Suite:
    cases: Callable[[], list[Case]]
    date1904: bool = False
    fixed: dict[str, Input] | None = None  # cells written once (lookup tables)


def _ulps(x: float, k: int) -> float:
    """``x`` moved ``k`` units in the last place (down for positive k)."""
    for _ in range(abs(k)):
        x = math.nextafter(x, -math.inf if k > 0 else math.inf)
    return x


# Number to text ----------------------------------------------------------------------------


def number_values() -> list[float]:
    values = [0.0, -0.0, 1.0, -1.0, 0.5, -0.5, 0.1 + 0.2, 1 / 3, 2 / 3, -2 / 3, 44927.5]
    values += [float(f"1e{e}") for e in range(-30, 31)]
    values += [float(f"1.23456789012345e{e}") for e in range(-25, 26)]
    values += [-float(f"1.23456789012345e{e}") for e in (-10, -5, 0, 5, 14, 15, 19, 20)]
    values += [float(f"1.2345678901234567e{e}") for e in (-20, -5, 0, 5, 14, 15, 16, 19, 20, 21)]
    values += [
        0.1234567890123455,
        0.1234567890123465,
        1234567890123455.0,
        999999999999999.5,
        9999999999999995.0,
        99999999999999.99,
        999999999999999.0,
        1e15 - 1,
        9.99999999999999e19,
        99999999999999990000.0,
        1.5e19,
        12345678901234567890.0,
        0.000001,
        0.0000001,
        1.5e-9,
        0.00012345678901234,
        0.000012345678901234,
        123.456,
        -123.456,
        5e-324,
        2.2250738585072014e-308,
        1.7976931348623157e308,
    ]
    return list(dict.fromkeys(values))


def number_text() -> list[Case]:
    cases = []
    for v in number_values():
        cases.append(Case("concat", '{1}&""', (v,)))
        cases.append(Case("text_general", 'TEXT({1},"General")', (v,)))
    for v in (True, False, None, EMPTY_TEXT, "text", NA):
        cases.append(Case("concat_other", '{1}&""', (v,)))
    cases += [
        Case("concat_formula", '0.1+0.2&""'),
        Case("concat_formula", '1/3&""'),
        Case("concat_formula", '(0.1+0.2-0.3)&""'),
        Case("concat_formula", 'DATE(2025,3,4)&""'),
    ]
    return cases


# Text to number ----------------------------------------------------------------------------

TEXTS = [
    "0", "1", "-1", "+1", "1.5", ".5", "1.", "1e3", "1E3", "1E+3", "1e-3", "-1.5E-3",
    "1,234", "1,234.5", "-1,234", "12,34", "1,2345", "1,,234", ",123", "123,", "1,234,567",
    "1 234", "  42  ", "\t42", "42\n", "0005", "-0", "00.50",
    "$5", "-$5", "$-5", "($5)", "(5)", "(-5)", "( 5 )", "$1,234.50", "$ 5",
    "5%", "50%", "-50%", "5 %", "%5", "$5%", "1e2%", "(5%)",
    "1/2", "1 1/2", "-1 1/2", "1 1/3", "0 1/2", "1/0",
    "3/4/2025", "3/4/25", "03/04/2025", "2025-03-04", "2025/3/4", "4-Mar-2025", "4-Mar-25",
    "Mar 4, 2025", "March 4, 2025", "4 March 2025", "March 4 2025", "3/4", "Mar-2025",
    "Mar 2025", "13/1/2025", "2/30/2025", "2/29/2024", "2/29/2023",
    "2/29/1900", "2/28/1900", "3/1/1900", "1/1/1900", "12/31/1899", "1/0/1900", "1/1/10000",
    "10:30", "10:30 AM", "10:30 PM", "10:30AM", "10:30 am", "10:30:15", "10:30:15.5",
    "10:30:15.123", "25:00", "24:00", "1:00:00 AM", "12:00 AM", "12:00 PM", "0:0", "10:61",
    "3/4/2025 10:30", "10:30 3/4/2025", "2025-03-04 10:30", "2025-03-04T10:30",
    "0x10", "1e309", "1e308", "123456789012345678", "0.12345678901234567",
    "12345678901234.567", "1234567890123456789012345",
    "TRUE", "FALSE", "true", " ", "abc", "1a", "a1", "1-2", "--1", "1d", "1f",
    "€5", "£5", "¥5", "Infinity", "NaN", "\u0661\u0662\u0663", "\uff11\uff12\uff13", "\u22125",
    "5-", "5+", "1.2.3", "1e", "e3",
]  # fmt: skip


def text_number() -> list[Case]:
    cases = []
    for s in TEXTS:
        cases.append(Case("value", "VALUE({1})", (s,)))
        cases.append(Case("implicit", "{1}+0", (s,)))
        cases.append(Case("datevalue", "DATEVALUE({1})", (s,)))
        cases.append(Case("timevalue", "TIMEVALUE({1})", (s,)))
    for v in (True, False, None, 1.5, NA, EMPTY_TEXT):
        cases.append(Case("value_other", "VALUE({1})", (v,)))
        cases.append(Case("implicit_other", "{1}+0", (v,)))
    return cases


# Comparison --------------------------------------------------------------------------------

KINDS: list[Input] = [1.0, 0.0, -1.0, "1", "a", "A", "b", EMPTY_TEXT, True, False, None, NA, "#N/A"]
ROUNDING_BASES = [0.3, 1 / 3, 123456.789, 3e-10, 1e20 / 3, 12345678901234.5, -0.7]


def compare() -> list[Case]:
    cases = []
    for a in KINDS:
        for b in KINDS:
            for op in ("=", "<>", "<", ">"):
                cases.append(Case(f"kinds{op}", f"{{1}}{op}{{2}}", (a, b)))
    for base in ROUNDING_BASES:
        others = [base * (1 + k * 1e-16) for k in range(1, 16)]
        others += [_ulps(base, k) for k in (-8, -4, -2, -1, 1, 2, 4, 8)]
        others += [float(f"{base:.15g}"), float(f"{base:.14g}"), float(f"{base:.16g}")]
        for other in dict.fromkeys(others):
            cases.append(Case("rounding=", "{1}={2}", (base, other)))
            cases.append(Case("rounding<", "{1}<{2}", (base, other)))
            cases.append(Case("rounding>", "{1}>{2}", (base, other)))
    cases += [
        Case("rounding_formula", "0.1+0.2=0.3"),
        Case("rounding_formula", "0.1+0.2-0.3=0"),
        Case("rounding_formula", "1/3*3=1"),
        Case("rounding_match", "MATCH(0.1+0.2,{1}:{1},0)", (0.3,)),
        Case("rounding_countif", "COUNTIF({1}:{1},0.1+0.2)", (0.3,)),
        Case("rounding_vlookup", "VLOOKUP(0.1+0.2,{1}:{1},1,FALSE)", (0.3,)),
    ]
    # The text "#N/A" and the error #N/A, in both orders in the range.
    for row in (("#N/A", NA, 1.0, "x"), (NA, "#N/A", 1.0, "x")):
        for formula in (
            'COUNTIF({1}:{4},"#N/A")',
            'COUNTIF({1}:{4},"=#N/A")',
            'COUNTIF({1}:{4},"<>#N/A")',
            'COUNTIF({1}:{4},"#n/a")',
            "COUNTIF({1}:{4},{1})",
            "COUNTIF({1}:{4},{2})",
            "COUNTIF({1}:{4},NA())",
            'MATCH("#N/A",{1}:{4},0)',
            "MATCH({1},{1}:{4},0)",
            "MATCH({2},{1}:{4},0)",
            "MATCH(NA(),{1}:{4},0)",
            'HLOOKUP("#N/A",{1}:{4},1,FALSE)',
            '_xlfn.XLOOKUP("#N/A",{1}:{4},{1}:{4},"none")',
            '{1}="#N/A"',
            '{2}="#N/A"',
            "ISNA({1})",
            "ISTEXT({1})",
            "ISERROR({2})",
            'SUMPRODUCT(--({1}:{4}="#N/A"))',
            'COUNTIF({1}:{4},"*")',
            'COUNTIF({1}:{4},"#*")',
        ):
            cases.append(Case("text_vs_error", formula, row))
    # Ranges holding only the text or only the error, to tell which one a criterion matches.
    for row in (("#N/A", 1.0), (NA, 1.0)):
        for formula in (
            'COUNTIF({1}:{2},"#N/A")',
            'COUNTIF({1}:{2},"<>#N/A")',
            "COUNTIF({1}:{2},NA())",
            'SUMIF({1}:{2},"#N/A",{2}:{2})',
            'MATCH("#N/A",{1}:{2},0)',
            'COUNTIF({1}:{2},"=")',
            'COUNTIF({1}:{2},"<>")',
        ):
            cases.append(Case("text_or_error", formula, row))
    for row in ((None, 1.0), (EMPTY_TEXT, 1.0), (" ", 1.0)):
        for formula in (
            'COUNTIF({1}:{2},"")',
            'COUNTIF({1}:{2},"=")',
            'COUNTIF({1}:{2},"<>")',
            "COUNTBLANK({1}:{2})",
            'MATCH("",{1}:{2},0)',
        ):
            cases.append(Case("blank_or_empty", formula, row))
    cases += [
        Case("case", 'MATCH("A",{1}:{2},0)', ("a", "A")),
        Case("case", 'COUNTIF({1}:{2},"A")', ("a", "A")),
        Case("case", "{1}={2}", ("straße", "STRASSE")),
        Case("case", "{1}<{2}", ("a", "B")),
        Case("case", "{1}<{2}", ("Z", "a")),
        Case("case", "{1}<{2}", ("a", "ä")),
        Case("case", "{1}<{2}", ("10", "9")),
    ]
    return cases


# Cancellation ------------------------------------------------------------------------------

CANCEL_BASES = [1.0, 0.1 + 0.2, 0.3, 123.456, 1e-5, 1e10, 1e15, 5e-300, -2.5]
CANCEL_ULPS = [0, 1, 2, 3, 4, 6, 8, 12, 16, 24, 32, 48, 64, 96, 128, 256, 512, 1024, 4096]


def cancellation() -> list[Case]:
    cases = []
    for a in CANCEL_BASES:
        for k in CANCEL_ULPS:
            b = _ulps(a, k)
            cases.append(Case("sub_top", "{1}-{2}", (a, b)))
            cases.append(Case("sub_nested", "({1}-{2})*1", (a, b)))
            cases.append(Case("add_top", "{1}+{2}", (a, -b)))
    cases += [
        Case("chain", "{1}+{2}-{3}", (0.1, 0.2, 0.3)),
        Case("chain", "({1}+{2})-{3}", (0.1, 0.2, 0.3)),
        Case("chain", "({1}+{2}-{3})", (0.1, 0.2, 0.3)),
        Case("chain", "-{3}+{1}+{2}", (0.1, 0.2, 0.3)),
        Case("chain", "{1}+{2}-{3}+0", (0.1, 0.2, 0.3)),
        Case("chain", "0+{1}+{2}-{3}", (0.1, 0.2, 0.3)),
        Case("chain", "SUM({1},{2},-{3})", (0.1, 0.2, 0.3)),
        Case("chain", "SUM({1}+{2}-{3})", (0.1, 0.2, 0.3)),
        Case("chain", "{1}+{2}-{3}=0", (0.1, 0.2, 0.3)),
        Case("chain", "IF(TRUE,{1}+{2}-{3})", (0.1, 0.2, 0.3)),
        Case("chain", "({1}+{2}-{3})*1", (0.1, 0.2, 0.3)),
        Case("chain", "{1}*3-{2}", (0.1, 0.30000000000000004)),
        Case("chain", "{1}-{2}", (0.30000000000000004, 0.3)),
    ]
    # The threshold: k ulps above and below, both operand orders, bases at both ends of a binade.
    for base in (1.0, 1.5, 1.9999999999999998, 0.3, 123.456, 1e15, 2.0**-1000):
        for k in range(5, 11):
            for b in (_ulps(base, k), _ulps(base, -k)):
                cases.append(Case("threshold", "{1}-{2}", (base, b)))
                cases.append(Case("threshold_reversed", "{2}-{1}", (base, b)))
    for x in (2.0**-1021, 2.0**-1022, 2.0**-1022 * 1.5):
        cases.append(Case("tiny", "{1}*1", (x,)))
        cases.append(Case("tiny", "{1}/2", (x,)))
        cases.append(Case("tiny", "{1}/4*4", (x,)))
    return cases


# Dates -------------------------------------------------------------------------------------

DATE_PARTS = [
    (1900, 1, 0), (1900, 1, 1), (1900, 2, 28), (1900, 2, 29), (1900, 3, 1), (1899, 12, 31),
    (1900, 0, 1), (1904, 1, 1), (1904, 1, 2), (2025, 3, 4), (9999, 12, 31), (10000, 1, 1),
]  # fmt: skip
SERIALS = [-1.0, 0.0, 1.0, 59.0, 60.0, 61.0, 1461.0, 2958465.0, 2958466.0, 60.5]


def dates() -> list[Case]:
    cases = [Case("date", "DATE({1},{2},{3})", tuple(map(float, p))) for p in DATE_PARTS]
    for s in SERIALS:
        for fn in ("YEAR", "MONTH", "DAY", "WEEKDAY"):
            cases.append(Case(fn.lower(), f"{fn}({{1}})", (s,)))
    for text in ("2/29/1900", "1/1/1900", "1/1/1904", "1/2/1904", "12/31/1903"):
        cases.append(Case("datevalue", "DATEVALUE({1})", (text,)))
    return cases


# Summation order and precision ---------------------------------------------------------------

SUMS: list[tuple[float, ...]] = [
    (0.1,) * 10,
    (1e16, 1.0, -1e16),
    (1.0, 1e100, 1.0, -1e100),
    (0.1, 0.2, 0.3),
    (1e16, 1.0, 1.0, 1.0, 1.0),
    (0.7, 0.1, 0.1, 0.1, 0.1, 0.1, 0.1, 0.1, 0.1, 0.1),
    (123456.789, 0.001, 0.001, 0.001, 0.001, 0.001, 0.001, 0.001, 0.001, 0.001),
    (3.0, 0.1, 0.1, 0.1, 0.1, 0.1, 0.1, 0.1, 0.1, -3.7),
]


def sums() -> list[Case]:
    cases = []
    for values in SUMS:
        n = len(values)
        last = f"{{{n}}}"
        cases.append(Case("sum_range", f"SUM({{1}}:{last})", values))
        cases.append(
            Case("sum_args", "SUM(" + ",".join(f"{{{k}}}" for k in range(1, n + 1)) + ")", values)
        )
        cases.append(
            Case("plus_chain", "+".join(f"{{{k}}}" for k in range(1, n + 1)) + "+0", values)
        )
        cases.append(Case("average", f"AVERAGE({{1}}:{last})", values))
    return cases


# Functions -------------------------------------------------------------------------------------

KINDS_ARG: list[Input] = [2.5, -2.5, 0.0, "3", "abc", True, False, None, EMPTY_TEXT, NA]
NUMBERS = [0.0, 1.0, -1.0, 2.5, -2.5, 0.5, 1e-10, 123456.789, 2.675, -2.675, 1.005, 1e15 + 0.5]
MIXED: tuple[Input, ...] = (1.0, 2.0, "3", True, None, "abc", 4.5, EMPTY_TEXT, 0.0, -1.5)
CRITERIA: list[Input] = [
    ">2", "<=2", "<>1", "1", 1.0, "3", "a*", "?bc", "ABC", "", "=", "<>", True, "TRUE",
    ">=abc", "<a", "~*", 4.5, "4.5", "-1.5",
]  # fmt: skip
TABLE = {
    "Z1": "a", "AA1": 1.0, "Z2": "b", "AA2": 2.0, "Z3": "c", "AA3": 3.0,
    "Z4": 1.0, "AA4": "one", "Z5": 2.0, "AA5": "two", "Z6": "B", "AA6": "upper b",
    "AC1": 1.0, "AD1": "x1", "AC2": 3.0, "AD2": "x3", "AC3": 5.0, "AD3": "x5",
    "AC4": 7.0, "AD4": "x7", "AC5": 9.0, "AD5": "x9",
    "AF1": 9.0, "AF2": 7.0, "AF3": 5.0, "AF4": 3.0, "AF5": 1.0,
}  # fmt: skip


def functions() -> list[Case]:
    cases: list[Case] = []
    add = cases.append
    for fn in ("ABS", "INT", "SQRT", "LN", "EXP", "ISNUMBER", "ISTEXT", "ISBLANK", "ISERROR",
               "ISERR", "ISNA", "ISLOGICAL", "NOT", "LEN", "TRIM", "UPPER", "LOWER", "VALUE",
               "YEAR", "MONTH", "DAY", "WEEKDAY"):  # fmt: skip
        for v in [*KINDS_ARG, *NUMBERS[3:8], 45720.75]:
            add(Case(fn.lower(), f"{fn}({{1}})", (v,)))
    for fn in ("ROUND", "ROUNDUP", "ROUNDDOWN"):
        for x in NUMBERS:
            for d in (0.0, 1.0, 2.0, -1.0, -2.0):
                add(Case(fn.lower(), f"{fn}({{1}},{{2}})", (x, d)))
        add(Case(fn.lower(), f"{fn}({{1}},{{2}})", ("2.5", True)))
        add(Case(fn.lower(), f"{fn}({{1}},{{2}})", (NA, 1.0)))
    for a, b in ((10.0, 3.0), (-10.0, 3.0), (10.0, -3.0), (5.5, 2.0), (1.0, 0.0), (1e10, 7.0),
                 (0.0, 0.0), (2.0, 0.5), (-8.0, 1.0 / 3), (0.0, -1.0), (10.0, 400.0)):  # fmt: skip
        add(Case("mod", "MOD({1},{2})", (a, b)))
        add(Case("power", "POWER({1},{2})", (a, b)))
    add(Case("pi", "PI()"))
    for fn in ("SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "PRODUCT", "COUNTBLANK"):
        add(Case(fn.lower(), f"{fn}({{1}}:{{10}})", MIXED))
        add(Case(fn.lower(), f"{fn}({{5}}:{{5}})", MIXED))
        if fn != "COUNTBLANK":
            add(Case(fn.lower(), f'{fn}({{1}},"3",TRUE)', MIXED))
            add(Case(fn.lower(), f'{fn}({{1}},"abc")', MIXED))
            add(Case(fn.lower(), f"{fn}({{1}}:{{3}},{{11}})", (*MIXED, NA)))
            add(Case(fn.lower(), f"{fn}({{4}},{{5}},{{8}})", MIXED))
    for c in CRITERIA:
        add(Case("countif", "COUNTIF({1}:{10},{11})", (*MIXED, c)))
        add(Case("sumif", "SUMIF({1}:{10},{11})", (*MIXED, c)))
        add(Case("sumif", "SUMIF({1}:{10},{11},{1}:{10})", (*MIXED, c)))
    add(Case("countifs", 'COUNTIFS({1}:{10},">0",{1}:{10},"<3")', MIXED))
    add(Case("sumifs", 'SUMIFS({1}:{10},{1}:{10},">0",{1}:{10},"<>2")', MIXED))
    add(Case("sumifs", 'SUMIFS({1}:{10},{1}:{9},">0")', MIXED))
    for cond in [*KINDS_ARG, "TRUE", "false", 1.0]:
        add(Case("if", 'IF({1},"yes","no")', (cond,)))
    add(Case("if", "IF(FALSE,1)"))
    add(Case("if", "IF(TRUE,,2)"))
    add(Case("if", "IF(FALSE,1,)"))
    add(Case("if", "IF(TRUE,{1})", (None,)))
    for fn in ("AND", "OR"):
        for args in ((True, True), (True, False), (1.0, 0.0), ("TRUE", True), ("x", True),
                     (None, True), (NA, True), (2.5, "abc")):  # fmt: skip
            add(Case(fn.lower(), f"{fn}({{1}},{{2}})", args))
            add(Case(fn.lower(), f"{fn}({{1}}:{{2}})", args))
    for v in KINDS_ARG:
        add(Case("iferror", 'IFERROR({1},"alt")', (v,)))
        add(Case("ifna", '_xlfn.IFNA({1},"alt")', (v,)))
    add(Case("iferror", 'IFERROR(1/0,"alt")'))
    add(Case("ifna", '_xlfn.IFNA(1/0,"alt")'))
    for v in KINDS_ARG:
        add(Case("concatenate", 'CONCATENATE({1},"|",{1})', (v,)))
    for text, n in (("hello", 2.0), ("hello", 0.0), ("hello", 10.0), ("hello", -1.0),
                    ("", 1.0), (12345.0, 2.0), (True, 2.0)):  # fmt: skip
        add(Case("left", "LEFT({1},{2})", (text, n)))
        add(Case("right", "RIGHT({1},{2})", (text, n)))
        add(Case("mid", "MID({1},2,{2})", (text, n)))
    add(Case("left", "LEFT({1})", ("hello",)))
    add(Case("mid", "MID({1},0,2)", ("hello",)))
    add(Case("mid", "MID({1},9,2)", ("hello",)))
    for needle, hay, start in (("l", "hello", 1.0), ("L", "hello", 1.0), ("l", "hello", 4.0),
                               ("", "hello", 3.0), ("z", "hello", 1.0), ("l", "hello", 9.0),
                               ("l", "hello", 0.0)):  # fmt: skip
        add(Case("find", "FIND({1},{2},{3})", (needle, hay, start)))
    add(Case("trim", "TRIM({1})", ("  a   b  ",)))
    for v in (1234.5, -1234.5, 0.5, 45720.75, "abc", True, None):
        for fmt in ("0.00", "#,##0", "0%", "yyyy-mm-dd", "General", "@", "0.0E+00", "mmm d"):
            add(Case("text", f'TEXT({{1}},"{fmt}")', (v,)))
    for y, m, d in ((2025.0, 3.0, 4.0), (2025.0, 14.0, 1.0), (2025.0, 0.0, 0.0),
                    (2024.0, 2.0, 30.0), (99.0, 1.0, 1.0), (2025.5, 3.7, 4.9),
                    (-1.0, 1.0, 1.0)):  # fmt: skip
        add(Case("date", "DATE({1},{2},{3})", (y, m, d)))
    for s in (45720.0, 45351.0, 1.0, 59.0, 60.0, 61.0):
        for k in (1.0, 2.0, 3.0, 11.0, 17.0, 4.0):
            add(Case("weekday", "WEEKDAY({1},{2})", (s, k)))
        for months in (0.0, 1.0, -1.0, 12.0, 1.5, -13.0):
            add(Case("eomonth", "EOMONTH({1},{2})", (s, months)))
            add(Case("edate", "EDATE({1},{2})", (s, months)))
    add(Case("edate", "EDATE(DATE(2024,1,31),1)"))
    add(Case("edate", "EDATE(DATE(1900,1,29),1)"))
    add(Case("eomonth", "EOMONTH(DATE(1900,1,15),1)"))
    # Lookups against the fixed tables: Z1:AA6 text and numbers, AC1:AD5 sorted ascending,
    # AF1:AF5 descending.
    for v in ("a", "B", "c", 1.0, 2.0, "zz", "b*", "?", "~*", True, None, NA, 4.0):
        add(Case("vlookup", "VLOOKUP({1},$Z$1:$AA$6,2,FALSE)", (v,)))
        add(Case("vlookup", "VLOOKUP({1},$Z$1:$AA$6,2,)", (v,)))
        add(Case("match", "MATCH({1},$Z$1:$Z$6,0)", (v,)))
        add(Case("hlookup", "HLOOKUP({1},{2}:{4},1,FALSE)", (v, "a", 1.0, "b")))
    for v in (0.0, 1.0, 2.0, 3.0, 6.0, 9.0, 10.0, "5", 5.5):
        add(Case("vlookup", "VLOOKUP({1},$AC$1:$AD$5,2)", (v,)))
        add(Case("vlookup", "VLOOKUP({1},$AC$1:$AD$5,2,TRUE)", (v,)))
        add(Case("match", "MATCH({1},$AC$1:$AC$5)", (v,)))
        add(Case("match", "MATCH({1},$AC$1:$AC$5,1)", (v,)))
        add(Case("match", "MATCH({1},$AF$1:$AF$5,-1)", (v,)))
    add(Case("vlookup", "VLOOKUP(1,$AC$1:$AD$5,3,FALSE)"))
    add(Case("vlookup", "VLOOKUP(1,$AC$1:$AD$5,0,FALSE)"))
    for r, c in ((1.0, 1.0), (2.0, 2.0), (6.0, 1.0), (7.0, 1.0), (0.0, 1.0), (1.0, 3.0)):
        add(Case("index", "INDEX($Z$1:$AA$6,{1},{2})", (r, c)))
    add(Case("index", "INDEX($Z$1:$Z$6,3)"))
    add(Case("index", "INDEX({1}:{4},3)", ("a", 1.0, "b", 2.0)))
    for i in (1.0, 2.0, 3.0, 0.0, 4.0, 2.9):
        add(Case("choose", 'CHOOSE({1},"x","y","z")', (i,)))
    add(Case("rows", "ROWS($Z$1:$AA$6)"))
    add(Case("columns", "COLUMNS($Z$1:$AA$6)"))
    add(Case("row", "ROW($Z$4)"))
    add(Case("column", "COLUMN($AA$4)"))
    add(Case("row", "ROW()"))
    add(Case("column", "COLUMN()"))
    add(Case("sumproduct", "SUMPRODUCT($AC$1:$AC$5,$AC$1:$AC$5)"))
    add(Case("sumproduct", "SUMPRODUCT({1}:{10},{1}:{10})", MIXED))
    add(Case("sumproduct", "SUMPRODUCT($AC$1:$AC$5,$Z$1:$Z$5)"))
    add(Case("sumproduct", "SUMPRODUCT($AC$1:$AC$5,$AC$1:$AC$4)"))
    for code in (1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0, 9.0, 10.0, 11.0, 109.0, 12.0):
        add(Case("subtotal", "SUBTOTAL({11},{1}:{10})", (*MIXED, code)))
    add(Case("subtotal", "SUBTOTAL(9,{1}:{2})", (1.0, FormulaInput("=SUBTOTAL(9,C1:C1)"))))
    add(Case("na", "NA()"))
    add(Case("true", "TRUE()"))
    # The SUMIF family over blanks, errors and the sheet's edge: which cells a walk may skip.
    for c in ("", "=", "<>", "<>1", "<>abc", "<=2", ">0"):
        add(Case("countifs", "COUNTIFS({1}:{10},{11})", (*MIXED, c)))
        add(Case("countifs", "COUNTIFS({1}:{10},{11},{1}:{10},{11})", (*MIXED, c)))
        add(Case("countifs", 'COUNTIFS({1}:{10},{11},{1}:{10},"<>2")', (*MIXED, c)))
        add(Case("countifs", 'COUNTIFS({1}:{9},{11},{2}:{10},">0")', (*MIXED, c)))
        add(Case("sumifs", "SUMIFS({1}:{10},{1}:{10},{11})", (*MIXED, c)))
        add(Case("sumifs", "SUMIFS({2}:{10},{1}:{9},{11})", (*MIXED, c)))
        add(Case("sumifs", 'SUMIFS({2}:{10},{1}:{9},{11},{2}:{10},"<>2")', (*MIXED, c)))
        add(Case("sumif", "SUMIF({1}:{9},{11},{2}:{10})", (*MIXED, c)))
    errors: tuple[Input, ...] = (1.0, NA, None, FormulaInput("=1/0"), 2.0)
    for c in ("<>1", ">0", "", "#N/A", "<>"):
        add(Case("sumif", "SUMIF({1}:{5},{6})", (*errors, c)))
        add(Case("sumif", "SUMIF({1}:{5},{6},{1}:{5})", (*errors, c)))
        add(Case("sumifs", "SUMIFS({1}:{5},{1}:{5},{6})", (*errors, c)))
        add(Case("countifs", "COUNTIFS({1}:{5},{6})", (*errors, c)))
    add(Case("sumif", 'SUMIF($Z$1:$AA$6,">0",$XFD$1)'))
    add(Case("sumif", 'SUMIF($Z$1:$AA$6,"<>z",$XFD$1)'))
    add(Case("sumif", 'SUMIF($AC$1:$AD$5,"<>",$XFD$1048576)'))
    add(Case("sumif", 'SUMIF($AC$1:$AD$5,">0",$AD$1048576)'))
    # An error in the key and in a number argument: which one a lookup gives.
    add(Case("vlookup", "VLOOKUP(1/0,$AC$1:$AD$5,NA())"))
    add(Case("vlookup", "VLOOKUP(1,$AC$1:$AD$5,NA())"))
    add(Case("hlookup", "HLOOKUP(1/0,$AC$1:$AD$5,NA())"))
    add(Case("hlookup", "HLOOKUP(1,$AC$1:$AD$5,NA())"))
    add(Case("match", "MATCH(1/0,$AC$1:$AC$5,NA())"))
    add(Case("match", "MATCH(1,$AC$1:$AC$5,NA())"))
    # INDEX's fourth argument, the area, over one range, two tables and an array.
    for area in (1.0, 2.0, 0.0, -1.0, 1.9, 0.5, 2.5, "1", "x", True, False, None, NA):
        add(Case("index", "INDEX($Z$1:$AA$6,2,2,{1})", (area,)))
        add(Case("index", "INDEX($AC$1:$AD$5,3,1,{1})", (area,)))
        add(Case("index", "INDEX({1,2;3,4},2,1,{1})", (area,)))
    for formula in (
        "INDEX($Z$1:$AA$6,2,2,1)", "INDEX($Z$1:$AA$6,2,2,2)", "INDEX($Z$1:$AA$6,2,2,)",
        "INDEX($Z$1:$AA$6,2,,1)", "INDEX($Z$1:$Z$6,3,,1)", "INDEX($AF$1:$AF$5,4,1,1)",
        "INDEX($AC$1:$AC$5,2,1,1.99)", "INDEX($AC$1:$AC$5,9,1,1)", "INDEX($AC$1:$AC$5,9,1,2)",
        "SUM(INDEX($AC$1:$AD$5,0,1,1))", "SUM(INDEX($AC$1:$AD$5,2,0,1))",
        "SUM($AC$1:INDEX($AC$1:$AD$5,3,1,1))", "ROWS(INDEX($AC$1:$AD$5,0,2,1))",
        "INDEX($AC$1:$AD$5,1/0,1,2)", "INDEX($AC$1:$AD$5,1,1,1/0)", "INDEX($AC$1:$AD$5,9,1,NA())",
        "INDEX({1,2;3,4},1,1,1)", "INDEX(5,1,1,1)", "INDEX(5,1,1,2)",
    ):  # fmt: skip
        add(Case("index", formula))
    # SUBTOTAL over a range holding errors: which codes count them, pass them over or give them
    for code in (1.0, 2.0, 3.0, 4.0, 9.0, 102.0, 103.0, 109.0):
        add(Case("subtotal", "SUBTOTAL({6},{1}:{5})", (*errors, code)))
    return cases


# Number literals in formulas ------------------------------------------------------------------

LITERALS = [
    "0.1234567890123456",
    "0.12345678901234567",
    "0.123456789012345678",
    "0.99999999999999999",
    "0.9999999999999999",
    "1.0000000000000009",
    "1.00000000000000000001",
    "123456789012345678",
    "12345678901234567890",
    "9007199254740993",
    "1234567890123456.7",
    "2.6749999999999999",
    "1.234567890123456789E+20",
    "1.2345678901234567E-300",
    "0.000000000000000012345678901234567",
    "3.14159265358979323846",
    "0.123456789012345",
    "0.30000000000000004",
]
LITERAL_CONTEXTS = ["{x}", "-{x}", "{x}*1", "SUM({x})", "SUM({{{x},0}})", "IF(TRUE,{x})", '{x}&""']


def literals() -> list[Case]:
    return [
        Case(f"literal:{context}", context.format(x=x))
        for context in LITERAL_CONTEXTS
        for x in LITERALS
    ]


# N and LOOKUP -----------------------------------------------------------------------------------


def n_lookup() -> list[Case]:
    cases = [Case("n", "N({1})", (v,)) for v in KINDS_ARG]
    cases += [
        Case("n", "N(AA1:AA3)"),
        Case("n", "N(Z1:Z3)"),
        Case("n", "N({1,2})"),
        Case("n", "SUM(N({1,2}))"),
        Case("n", "N(1/0)"),
        Case("n", "N(DATE(2024,1,2))"),
    ]
    keys = [0.0, 1.0, 2.0, 4.0, 5.0, 9.0, 100.0, "3", True, "a", None, NA]
    cases += [Case("lookup", "LOOKUP({1},AC1:AC5,AD1:AD5)", (k,)) for k in keys]
    cases += [Case("lookup", "LOOKUP({1},AC1:AC5)", (k,)) for k in keys]
    cases += [
        Case("lookup", 'LOOKUP("b",Z1:Z3,AA1:AA3)'),
        Case("lookup", 'LOOKUP("bb",Z1:Z3,AA1:AA3)'),
        Case("lookup", 'LOOKUP("zz",Z1:Z3)'),
        Case("lookup", 'LOOKUP("A",Z1:Z3,AA1:AA3)'),
        Case("lookup", 'LOOKUP("0",Z1:Z3,AA1:AA3)'),
        Case("lookup", "LOOKUP(4,AC1:AD5)"),
        Case("lookup", "LOOKUP(2,{1,2,3;4,5,6})"),
        Case("lookup", "LOOKUP(2,{1,2;3,4})"),
        Case("lookup", 'LOOKUP(4,{1,3,5},{"a","b","c"})'),
        Case("lookup", "LOOKUP(7,AC1:AC5,AD1:AD3)"),
        Case("lookup", "LOOKUP(4,AC1:AC5,AE1:AI1)"),
        Case("lookup", "LOOKUP(4,AC1:AC5,{1,2,3,4,5})"),
        Case("lookup", "LOOKUP(1,Z4:Z6)"),
        Case("lookup", "LOOKUP(2,Z4:AA6)"),
        Case("lookup", "LOOKUP(4,AC1:AC5,AD1)"),
        Case("lookup", "LOOKUP(4,AC1)"),
    ]
    return cases


# Financial functions: annuities, cash flows, depreciation -------------------------------------

FIN_TABLE: dict[str, Input] = {
    # cash flows and their dates
    "AK1": -10000.0, "AK2": 3000.0, "AK3": 4200.0, "AK4": 6800.0, "AK5": 1500.0,
    "AL1": 39448.0, "AL2": 39508.0, "AL3": 39751.0, "AL4": 39859.0, "AL5": 39904.0,
    # flows with text, a logical, a blank and an empty text among them
    "AM1": -100.0, "AM2": "abc", "AM3": True, "AM5": 50.0, "AM6": EMPTY_TEXT, "AM7": 30.0,
    # dates out of order, with fractions, and as text
    "AN1": 39448.0, "AN2": 39400.0, "AN3": 39751.0, "AN4": 39859.0, "AN5": 39904.0,
    "AO1": 39448.75, "AO2": 39508.5, "AO3": 39751.25, "AO4": 39859.99, "AO5": 39904.1,
    "AP1": 39448.0, "AP2": "2/1/2008", "AP3": 39751.0, "AP4": 39859.0, "AP5": 39904.0,
    # three flows (a size mismatch), an error among flows, all positive, a date before 1900
    "AQ1": -500.0, "AQ2": 200.0, "AQ3": 400.0,
    "AR1": -500.0, "AR2": NA, "AR3": 400.0, "AR4": 100.0, "AR5": 100.0,
    "AS1": 500.0, "AS2": 200.0, "AS3": 400.0, "AS4": 100.0, "AS5": 100.0,
    "AT1": 39448.0, "AT2": -1.0, "AT3": 39751.0, "AT4": 39859.0, "AT5": 39904.0,
}  # fmt: skip

FIN_RATES = [0.05, 0.1 / 12, 0.0, -0.5, -1.0, -1.5, 1e-10, 2.5, 1e-300]
# (nper, pv or pmt, fv, type); None is an omitted argument
FIN_TERMS: list[tuple[float, float, float | None, float | None]] = [
    (10.0, 1000.0, None, None),
    (360.0, -200000.0, 0.0, 0.0),
    (12.0, -500.0, 5000.0, 1.0),
    (2.5, 100.0, -50.0, 0.0),
    (0.0, 1000.0, 0.0, 0.0),
    (-5.0, 1000.0, 0.0, 1.0),
    (10.0, 1000.0, 0.0, 2.0),
    (10.0, 1000.0, 0.0, 0.5),
    (10.0, 1000.0, 0.0, -1.0),
    (1000.0, 1.0, 0.0, 0.0),
]


def _call(name: str, args: list[str | None]) -> str:
    while args and args[-1] is None:
        args.pop()
    return f"{name}({','.join('' if a is None else a for a in args)})"


def finance() -> list[Case]:
    cases: list[Case] = []
    add = cases.append
    for fn in ("PV", "FV", "PMT"):
        for rate in FIN_RATES:
            for nper, x, fv, kind in FIN_TERMS:
                args = [
                    "{1}",
                    "{2}",
                    "{3}",
                    None if fv is None else "{4}",
                    None if kind is None else "{5}",
                ]
                inputs = tuple(v for v in (rate, nper, x, fv, kind) if v is not None)
                add(Case(fn.lower(), _call(fn, args), inputs))
    for rate in FIN_RATES:
        for pmt, pv, fv, kind in [
            (-100.0, 1000.0, None, None), (-100.0, 1000.0, 0.0, 1.0), (100.0, 1000.0, 0.0, 0.0),
            (-1000.0, 1000.0, 0.0, 0.0), (0.0, 1000.0, -2000.0, 0.0), (0.0, 1000.0, 0.0, 0.0),
            (-50.0, -1000.0, 5000.0, 0.0), (-100.0, 1000.0, 0.0, 3.0), (-1e-3, 1000.0, 0.0, 0.0),
        ]:  # fmt: skip
            args = [
                "{1}",
                "{2}",
                "{3}",
                None if fv is None else "{4}",
                None if kind is None else "{5}",
            ]
            inputs = tuple(v for v in (rate, pmt, pv, fv, kind) if v is not None)
            add(Case("nper", _call("NPER", args), inputs))
    for fn in ("IPMT", "PPMT"):
        for rate in (0.05, 0.1 / 12, 0.0, -0.5, -1.0, 2.5):
            for per, nper, pv, fv, kind in [
                (1.0, 10.0, 1000.0, None, None), (1.0, 10.0, 1000.0, 0.0, 1.0),
                (2.0, 10.0, 1000.0, 0.0, 1.0), (10.0, 10.0, 1000.0, 500.0, 0.0),
                (5.5, 10.0, 1000.0, 0.0, 0.0), (0.0, 10.0, 1000.0, 0.0, 0.0),
                (11.0, 10.0, 1000.0, 0.0, 0.0), (10.5, 10.0, 1000.0, 0.0, 0.0),
                (0.5, 10.0, 1000.0, 0.0, 0.0), (180.0, 360.0, -200000.0, 0.0, 0.0),
                (1.0, 2.5, 100.0, -50.0, 0.0), (3.0, 10.0, 1000.0, 0.0, 2.0),
            ]:  # fmt: skip
                args = [
                    "{1}",
                    "{2}",
                    "{3}",
                    "{4}",
                    None if fv is None else "{5}",
                    None if kind is None else "{6}",
                ]
                inputs = tuple(v for v in (rate, per, nper, pv, fv, kind) if v is not None)
                add(Case(fn.lower(), _call(fn, args), inputs))
    # argument kinds, one position at a time
    base = {"PV": (0.05, 10.0, 100.0), "FV": (0.05, 10.0, 100.0), "PMT": (0.05, 10.0, 1000.0),
            "NPER": (0.05, -100.0, 1000.0), "SLN": (1000.0, 100.0, 5.0)}  # fmt: skip
    for fn, args3 in base.items():
        for pos in range(3):
            for v in KINDS_ARG:
                inputs = tuple(v if i == pos else a for i, a in enumerate(args3))
                add(Case(fn.lower(), f"{fn}({{1}},{{2}},{{3}})", inputs))
    for v in KINDS_ARG:
        add(Case("pmt", "PMT(0.05,10,1000,0,{1})", (v,)))
        add(Case("ipmt", "IPMT(0.05,{1},10,1000)", (v,)))
    add(Case("pmt", "PMT({0.05,0.1},10,1000)"))
    add(Case("pmt", "SUM(PMT({0.05,0.1},10,1000))"))
    add(Case("pv", "PV(0.05,10,,1000)"))
    add(Case("pv", "PV(0.05,10,100,,1)"))
    # NPV
    for rate in (0.1, 0.0, -0.5, -1.0, -1.5, 1e-10, 10.0):
        add(Case("npv", "NPV({1},AK1:AK5)", (rate,)))
        add(Case("npv", "NPV({1},AK1,AK2,AK3:AK5)", (rate,)))
        add(Case("npv", "NPV({1},-10000,3000,4200,6800,1500)", (rate,)))
    for v in KINDS_ARG:
        add(Case("npv", "NPV(0.1,{1},100)", (v,)))
        add(Case("npv", "NPV({1},100,200)", (v,)))
    cases += [
        Case("npv", "NPV(0.1,AM1:AM7)"),
        Case("npv", "NPV(0.1,AR1:AR5)"),
        Case("npv", "NPV(0.1,AU1:AU5)"),
        Case("npv", 'NPV(0.1,"5",TRUE,100)'),
        Case("npv", "NPV(0.1,{100,200;300,400})"),
        Case("npv", 'NPV(0.1,{100,"a",TRUE,200})'),
        Case("npv", "NPV(0.1,100,,200)"),
        Case("npv", "NPV(0.1,AK1:AK5,AQ1:AQ3)"),
        Case("npv", "NPV(AK1:AK2,100)"),
        Case("npv", "NPV(0.05,1E+300,1E+300)"),
        Case("npv", "NPV(0.05,AK1:AK5)+AK1"),
    ]
    # XNPV
    for rate in (0.09, 0.0, -0.5, -0.99, -1.0, -1.5, 1e-10, 5.0):
        add(Case("xnpv", "XNPV({1},AK1:AK5,AL1:AL5)", (rate,)))
    cases += [
        Case("xnpv", "XNPV(0.09,AK1:AK5,AN1:AN5)"),
        Case("xnpv", "XNPV(0.09,AK1:AK5,AO1:AO5)"),
        Case("xnpv", "XNPV(0.09,AK1:AK5,AP1:AP5)"),
        Case("xnpv", "XNPV(0.09,AK1:AK5,AT1:AT5)"),
        Case("xnpv", "XNPV(0.09,AQ1:AQ3,AL1:AL5)"),
        Case("xnpv", "XNPV(0.09,AR1:AR5,AL1:AL5)"),
        Case("xnpv", "XNPV(0.09,AS1:AS5,AL1:AL5)"),
        Case("xnpv", "XNPV(0.09,AM1:AM5,AL1:AL5)"),
        Case("xnpv", "XNPV(0.09,AK1,AL1)"),
        Case("xnpv", "XNPV(0.09,AK1:AK2,AL1:AL2)"),
        Case("xnpv", "XNPV(0.09,{-1000,500,700},{39448,39600,39800})"),
        Case("xnpv", "XNPV(0.09,{-1000,500,700},{39448,39300,39800})"),
        Case("xnpv", 'XNPV("0.09",AK1:AK5,AL1:AL5)'),
        Case("xnpv", 'XNPV("abc",AK1:AK5,AL1:AL5)'),
        Case("xnpv", "XNPV(TRUE,AK1:AK5,AL1:AL5)"),
        Case("xnpv", "XNPV(0.09,AK1:AK5,AL1:AL5)+0"),
        Case("xnpv", "XNPV(0.09,AK1:AK5,{39448,39508,39751,39859,39904})"),
        Case("xnpv", "XNPV(0.09,AK1:AK5,AL1:AL4)"),
        Case("xnpv", "XNPV(0.09,AK1:AK5,AL1:AP1)"),
    ]
    # SLN and VDB
    lives = [(10000.0, 1000.0, 5.0), (1000.0, 0.0, 0.5), (1000.0, 2000.0, 3.0),
             (1000.0, 100.0, 0.0), (-1000.0, 100.0, 3.0), (1000.0, 100.0, -3.0)]  # fmt: skip
    for cost, salvage, life in lives:
        add(Case("sln", "SLN({1},{2},{3})", (cost, salvage, life)))
    for cost, salvage, life in [(2400.0, 300.0, 10.0), (10000.0, 1000.0, 5.0), (1000.0, 0.0, 3.0)]:
        spans = [(0.0, 1.0), (0.0, 0.5), (1.0, 2.0), (0.5, 1.5), (0.0, life), (2.0, 4.5),
                 (life - 1, life), (3.0, 3.0), (2.0, 1.0), (0.0, life + 1),
                 (-1.0, 1.0)]  # fmt: skip
        for start, end in spans:
            for factor, switch in [
                (None, None),
                (1.5, None),
                (2.0, True),
                (3.0, False),
                (1.0, None),
            ]:
                args = ["{1}", "{2}", "{3}", "{4}", "{5}",
                        None if factor is None and switch is None else "{6}",
                        None if switch is None else "{7}"]  # fmt: skip
                vals: list[Input] = [cost, salvage, life, start, end]
                if factor is not None or switch is not None:
                    vals.append(2.0 if factor is None else factor)
                if switch is not None:
                    vals.append(switch)
                add(Case("vdb", _call("VDB", args), tuple(vals)))
    cases += [
        Case("vdb", "VDB(1000,2000,5,0,1)"),
        Case("vdb", "VDB(1000,100,0,0,1)"),
        Case("vdb", "VDB(1000,100,5,0,1,0)"),
        Case("vdb", "VDB(1000,100,5,0,1,-1)"),
        Case("vdb", "VDB(-1000,100,5,0,1)"),
        Case("vdb", "VDB(1000,-100,5,0,1)"),
        Case("vdb", "VDB(1000,100,2.5,0,2.5)"),
        Case("vdb", "VDB(1000,100,5.5,1.25,3.75,2.5)"),
        Case("vdb", 'VDB(1000,100,5,0,1,2,"x")'),
        Case("vdb", "VDB(1000,100,5,0,1,2,2)"),
        Case("vdb", "VDB(1000,0,1,0,1)"),
        Case("vdb", "VDB(1000,100,5,1,1.0001)"),
    ]
    # VDB with fractional start and end periods, near the end of a life and earlier, with and
    # without the switch to straight line: a corpus call (78714.55552 over 15 years at 1.5 from
    # 14.43) and a second set of values.
    for cost, salvage, life, factor, starts in (
        (78714.55552, 0.0, 15.0, 1.5, (14.43013698630137, 14.0, 13.5, 13.2, 10.7, 7.3, 0.5, 0.25)),
        (10000.0, 500.0, 7.0, 2.0, (0.3, 2.6, 5.5, 6.2)),
        (10000.0, 500.0, 7.0, 1.25, (0.3, 2.6, 5.5, 6.2)),
    ):
        for start in starts:
            ends = sorted(
                {min(life, start + 1), min(life, start + 0.5), life, max(start, life - 0.1)}
            )
            for end in ends:
                for switch in ("", ",FALSE", ",TRUE"):
                    cases.append(
                        Case(
                            "vdb",
                            f"VDB({cost!r},{salvage!r},{life!r},{start!r},{end!r},{factor!r}{switch})",
                        )
                    )
    cases += _vdb_switch_cases()
    return cases


def _vdb_switch_cases() -> list[Case]:
    """VDB from fractional starts around the switch to straight line, on two assets.

    For each start s: from 0 to s, from s to the end of the life, from s to the next whole
    period, from the previous whole period to s, and from 0 to s without the switch; and each
    asset's whole periods, one at a time and from 0.
    """
    cases: list[Case] = []
    assets = (
        (10000.0, 500.0, 7.0, 2.0, (4.3, 4.7, 5.1, 5.2, 5.3, 5.4, 5.5, 5.6, 5.7, 5.8, 5.9, 6.5)),
        (25000.0, 2000.0, 9.0, 1.75, (5.3, 5.7, 6.1, 6.3, 6.5, 6.7, 6.9, 7.4, 8.2)),
    )
    for cost, salvage, life, factor, starts in assets:
        head = f"VDB({cost!r},{salvage!r},{life!r},"
        for k in range(int(life)):
            cases.append(Case("vdb", f"{head}{k},{k + 1},{factor!r})"))
            cases.append(Case("vdb", f"{head}0,{k + 1},{factor!r})"))
        for start in starts:
            low, high = math.floor(start), math.ceil(start)
            for a, b, tail in (
                (0, start, ""),
                (start, life, ""),
                (start, high, ""),
                (low, start, ""),
                (0, start, ",TRUE"),
            ):
                cases.append(Case("vdb", f"{head}{a!r},{b!r},{factor!r}{tail})"))
    return cases


# Iterative financial functions: IRR, XIRR, RATE --------------------------------------------------

_FLOWS: dict[str, list[Input]] = {
    "BA": [-10000.0, 3000.0, 4200.0, 6800.0, 1500.0],
    "BB": [-70000.0, 12000.0, 15000.0, 18000.0, 21000.0, 26000.0],
    "BC": [-100.0, 230.0, -132.0],  # two rates: 10% and 20%
    "BD": [100.0, 200.0, 300.0],  # no sign change
    "BE": [-1000.0, 0.0, 0.0, 0.0, 1.0],
    "BF": [-1.0, 1e10],
    "BG": [-1000.0, 999.0],
    "BH": [-1000.0, 1100.0],
    "BI": [-100.0] + [0.0] * 10 + [200.0],
    "BJ": [1000.0, -500.0, -600.0],
    "BK": [-100.0, "abc", True, None, 50.0, 70.0],
    "BL": [-100.0, NA, 120.0],
    "BM": [-5000.0] + [1000.0] * 10,
    "BN": [-1000.0, 300.0, 300.0, 300.0, 300.0],
    "BO": [-1e-10, 1.5e-10],
    "BP": [-1000.0, 2000.0, -1000.0],  # a double root at 0
    "BQ": [-100.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 110.0],
    "BR": [-1000.0, 5000.0, -6000.0, 2000.0],
}
_DATES: dict[str, list[Input]] = {
    "BU": [39448.0, 39508.0, 39751.0, 39859.0, 39904.0],
    "BV": [39448.0, 39813.0, 40178.0, 40543.0, 40909.0, 41274.0],
    "BW": [39448.0, 39449.0, 39450.0],
    "BX": [39448.0, 39448.0, 39813.0],
    "BY": [39448.0, 39813.0, 39500.0, 40178.0, 40543.0],
    "BZ": [39448.0, 43000.0],
    "CA": [39448.0, 39448.5, 39449.7],
}
ITER_TABLE: dict[str, Input] = {
    f"{col}{i}": v
    for table in (_FLOWS, _DATES)
    for col, values in table.items()
    for i, v in enumerate(values, 1)
    if v is not None
}


def _rng(col: str, table: dict[str, list[Input]]) -> str:
    return f"{col}1:{col}{len(table[col])}"


IRR_GUESSES = [0.1, 0.0, -0.5, 0.5, 2.0, -0.99, -1.0, 10.0, 1e-10, -0.9, 0.15]


def iterative() -> list[Case]:
    cases: list[Case] = []
    add = cases.append
    for col in _FLOWS:
        add(Case("irr", f"IRR({_rng(col, _FLOWS)})"))
    for col in ("BA", "BC", "BE", "BJ", "BP", "BR", "BF", "BG"):
        for g in IRR_GUESSES:
            add(Case("irr", f"IRR({_rng(col, _FLOWS)},{{1}})", (g,)))
    for v in KINDS_ARG:
        add(Case("irr", "IRR(BA1:BA5,{1})", (v,)))
    cases += [
        Case("irr", "IRR({-100,60,60})"),
        Case("irr", "IRR({-100;60;60})"),
        Case("irr", "IRR({-100,60;60,10})"),
        Case("irr", 'IRR({-100,"a",TRUE,60,60})'),
        Case("irr", "IRR(BA1)"),
        Case("irr", "IRR(-100)"),
        Case("irr", "IRR((BA1:BA2,BA3:BA5))"),
        Case("irr", "IRR(BA1:BB5)"),
        Case("irr", "IRR(BA1:BA5)*1"),
        Case("irr", "IRR(BA1:BA5,)"),
        Case("irr", "IRR({-1000,100,100,100,100,100,100,100,100,100,100,100,100})"),
        Case("irr", "IRR({-1000,1,1,1,1})"),
        Case("irr", "IRR({-1,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,0,1000000})"),
    ]
    pairs = [("BA", "BU"), ("BB", "BV"), ("BC", "BW"), ("BC", "BX"), ("BA", "BY"), ("BF", "BZ"),
             ("BC", "CA"), ("BG", "BZ"), ("BH", "BZ"), ("BD", "BW"), ("BJ", "BW")]  # fmt: skip
    for f, d in pairs:
        n = min(len(_FLOWS[f]), len(_DATES[d]))
        add(Case("xirr", f"XIRR({f}1:{f}{n},{d}1:{d}{n})"))
    for g in IRR_GUESSES:
        add(Case("xirr", "XIRR(BA1:BA5,BU1:BU5,{1})", (g,)))
        add(Case("xirr", "XIRR(BC1:BC3,BW1:BW3,{1})", (g,)))
    for v in KINDS_ARG:
        add(Case("xirr", "XIRR(BA1:BA5,BU1:BU5,{1})", (v,)))
    cases += [
        Case("xirr", "XIRR(BA1:BA5,BU1:BU4)"),
        Case("xirr", "XIRR(BK1:BK5,BU1:BU5)"),
        Case("xirr", "XIRR(BL1:BL3,BU1:BU3)"),
        Case("xirr", "XIRR(AK1:AK5,AP1:AP5)"),
        Case("xirr", "XIRR(AK1:AK5,AT1:AT5)"),
        Case("xirr", "XIRR(AK1:AK5,AO1:AO5)"),
        Case("xirr", "XIRR({-1000,600,600},{39448,39813,40178})"),
        Case("xirr", "XIRR({-1000,600,600},{39448,39300,40178})"),
        Case("xirr", "XIRR(BA1:BA5,BU1:BU5)*1"),
        Case("xirr", "XIRR(BN1:BN5,BU1:BU5)"),
        Case("xirr", "XIRR(BA1,BU1)"),
        Case("xirr", "XIRR(BA1:BA2,BU1:BU2)"),
    ]
    terms: list[tuple[float, float, float, float | None, float | None]] = [
        (48.0, -200.0, 8000.0, None, None),
        (10.0, -100.0, 1000.0, None, None),
        (360.0, -1000.0, 200000.0, 0.0, 0.0),
        (12.0, 0.0, -1000.0, 2000.0, 0.0),
        (5.0, 100.0, 1000.0, 0.0, 0.0),
        (2.5, -100.0, 200.0, 0.0, 0.0),
        (48.0, -200.0, 8000.0, 0.0, 1.0),
        (10.0, -100.0, 900.0, 100.0, 0.0),
        (1.0, -110.0, 100.0, 0.0, 0.0),
        (0.0, -100.0, 1000.0, 0.0, 0.0),
        (-10.0, -100.0, 1000.0, 0.0, 0.0),
        (600.0, -100.0, 1000.0, 0.0, 0.0),
        (10.0, -1000.0, 1000.0, 0.0, 0.0),
        (10.0, 0.0, 0.0, 0.0, 0.0),
        (36.0, -300.0, 10000.0, -500.0, 0.5),
        (10.0, -100.0, 1000.0, 0.0, 2.0),
        (4.0, 0.0, -1000.0, 1e9, 0.0),
    ]
    for n, pmt, pv, fv, kind in terms:
        args = ["{1}", "{2}", "{3}", None if fv is None else "{4}", None if kind is None else "{5}"]
        inputs = tuple(v for v in (n, pmt, pv, fv, kind) if v is not None)
        add(Case("rate", _call("RATE", args), inputs))
    for g in (0.1, 0.0, -0.5, 1.0, 10.0, -0.99, -1.0, 1e-10, 0.5):
        add(Case("rate", "RATE(48,-200,8000,0,0,{1})", (g,)))
        add(Case("rate", "RATE(12,0,-1000,2000,0,{1})", (g,)))
        add(Case("rate", "RATE(5,100,1000,0,0,{1})", (g,)))
    for pos in range(3):
        for v in KINDS_ARG:
            inputs = tuple(v if i == pos else a for i, a in enumerate((48.0, -200.0, 8000.0)))
            add(Case("rate", "RATE({1},{2},{3})", inputs))
    for v in KINDS_ARG:
        add(Case("rate", "RATE(48,-200,8000,0,0,{1})", (v,)))
    cases += [
        Case("rate", "RATE(48,-200,8000,,,0.2)"),
        Case("rate", "RATE({48,24},-200,8000)"),
        Case("rate", "RATE(48,-200,8000)*12"),
    ]
    cases += _odd_flow_cases()
    return cases


def _odd_column(k: int) -> str:
    """Columns CC, CD, ... for the odd cash flows (clear of the iterative suite's tables)."""
    n = 2 * 26 + 2 + k  # CC is the 81st column, 0-based 80
    first, second = divmod(n + 26, 26)
    return chr(64 + first) + chr(65 + second)


_ODD = ErrorValue
_ODD_SET1 = [-10000.0, 3000.0, 4200.0, 6800.0, 1500.0]  # BA's flows, dates BU
_ODD_SET2 = [-70000.0, 12000.0, 15000.0, 18000.0, 21000.0, 26000.0]  # BB's flows, dates BV
_ODD_DATES1 = [39448.0, 39508.0, 39751.0, 39859.0, 39904.0]
_ODD_DATES2 = [39448.0, 39813.0, 40178.0, 40543.0, 40909.0, 41274.0]


def _odd_variants() -> list[tuple[str, list[Input], str]]:
    """(kind, values, dates column) for each cash flow holding an error, a text or a blank."""
    out: list[tuple[str, list[Input], str]] = []

    def put(base: list[float], at: int, value: Input, dates: str) -> None:
        values: list[Input] = list(base)
        values[at] = value
        out.append(("flow", values, dates))

    middle: list[Input] = [_ODD.DIV0, _ODD.NAME, _ODD.REF, _ODD.NA, "abc", "5", None, True]
    for v in middle:
        put(_ODD_SET1, 2, v, "BU")
    for at in (0, 4):
        for v in (_ODD.DIV0, "abc", None):
            put(_ODD_SET1, at, v, "BU")
    two: list[Input] = list(_ODD_SET1)
    two[1], two[3] = _ODD.NA, _ODD.DIV0  # two errors: which one is the result
    out.append(("flow", two, "BU"))
    for v in [_ODD.DIV0, _ODD.NAME, _ODD.NA, "xyz", "7", None, False]:
        put(_ODD_SET2, 1, v, "BV")
    for v in (_ODD.REF, "xyz", None):
        put(_ODD_SET2, 5, v, "BV")
    for v in (_ODD.DIV0, "abc", None):
        dates: list[Input] = list(_ODD_DATES1)
        dates[2] = v
        out.append(("dates", dates, "BA"))
    for v in (_ODD.NA, "xyz", None):
        dates = list(_ODD_DATES2)
        dates[3] = v
        out.append(("dates", dates, "BB"))
    return out


ODD_FLOW_TABLE: dict[str, Input] = {
    f"{_odd_column(k)}{i}": v
    for k, (_, values, _d) in enumerate(_odd_variants())
    for i, v in enumerate(values, 1)
    if v is not None
}


def _odd_flow_cases() -> list[Case]:
    """IRR, NPV, MIRR and XIRR over cash flows or dates holding an error, a text or a blank."""
    cases: list[Case] = []
    for k, (kind, values, other) in enumerate(_odd_variants()):
        col = _odd_column(k)
        rng = f"{col}1:{col}{len(values)}"
        if kind == "dates":
            cases.append(Case("xirr", f"XIRR({other}1:{other}{len(values)},{rng})"))
            continue
        cases += [
            Case("irr", f"IRR({rng})"),
            Case("irr", f"IRR({rng},0.2)"),
            Case("npv", f"NPV(0.1,{rng})"),
            Case("mirr", f"MIRR({rng},0.1,0.12)"),
            Case("xirr", f"XIRR({rng},{other}1:{other}{len(values)})"),
        ]
    return cases


# Bonds and day counts ---------------------------------------------------------------------------


def _serial(y: int, m: int, d: int) -> float:
    import datetime as dt

    return float((dt.date(y, m, d) - dt.date(1899, 12, 30)).days)


DAY_COUNT_DATES = [
    _serial(*ymd)
    for ymd in [
        (2023, 1, 31), (2023, 2, 28), (2024, 2, 28), (2024, 2, 29), (2024, 3, 31), (2023, 3, 30),
        (2023, 12, 31), (2024, 1, 1), (2020, 2, 29), (2021, 2, 28), (2023, 5, 31), (2023, 6, 30),
        (2025, 8, 15), (2030, 11, 30),
    ]
]  # fmt: skip
BOND_DATES = [
    (_serial(2008, 2, 15), _serial(2017, 11, 15)),
    (_serial(2023, 1, 31), _serial(2026, 7, 31)),
    (_serial(2024, 2, 29), _serial(2034, 8, 31)),
    (_serial(2023, 3, 10), _serial(2023, 9, 1)),
    (_serial(2023, 11, 30), _serial(2024, 2, 29)),
    (_serial(2021, 6, 15), _serial(2051, 6, 15)),
]


def bonds_more() -> list[Case]:
    """Accrued interest, maturity and odd-period bonds, French depreciation, EUROCONVERT."""
    d = _serial
    cases: list[Case] = []
    add = cases.append
    bases = (0.0, 1.0, 2.0, 3.0, 4.0)
    # ACCRINT: issue, first interest, settlement; a short and a long first period, settlement in
    # the first period and several periods on, end-of-month dates.
    accrint = [
        (d(2023, 1, 15), d(2023, 7, 15), d(2023, 4, 10)),
        (d(2023, 1, 15), d(2023, 7, 15), d(2024, 10, 1)),
        (d(2022, 11, 30), d(2023, 2, 28), d(2023, 2, 1)),
        (d(2022, 11, 30), d(2023, 5, 31), d(2025, 1, 31)),
        (d(2024, 2, 29), d(2024, 8, 31), d(2024, 6, 30)),
        (d(2023, 3, 1), d(2023, 3, 31), d(2023, 3, 15)),
    ]
    for issue, first, settle in accrint:
        for freq in (1.0, 2.0, 4.0):
            for basis in bases:
                add(Case("accrint", "ACCRINT({1},{2},{3},0.05,1000,{4},{5})",
                         (issue, first, settle, freq, basis)))  # fmt: skip
            add(Case("accrint", "ACCRINT({1},{2},{3},0.05,1000,{4},0,FALSE)",
                     (issue, first, settle, freq)))  # fmt: skip
    cases += [
        Case("accrint", "ACCRINT(44927,45107,44900,0.05,1000,2)"),
        Case("accrint", "ACCRINT(44927,45107,45000,0,1000,2)"),
        Case("accrint", "ACCRINT(44927,45107,45000,-0.05,1000,2)"),
        Case("accrint", "ACCRINT(44927,45107,45000,0.05,0,2)"),
        Case("accrint", "ACCRINT(44927,45107,45000,0.05,1000,3)"),
        Case("accrint", "ACCRINT(44927,45107,45000,0.05,1000,2,5)"),
        Case("accrint", "ACCRINT(44927,45107,45000,0.05,1000,2,0,0)"),
        Case("accrint", "ACCRINT(44927,45107,45000,0.05,,2)"),
        Case("accrint", "ACCRINT(44927.7,45107.2,45000.9,0.05,1000,2.9,1.5)"),
        Case("accrint", 'ACCRINT("1/1/2023","6/30/2023","3/15/2023",0.05,1000,2)'),
        Case("accrint", "ACCRINT(44927,44927,45000,0.05,1000,2)"),
        Case("accrint", "ACCRINT(44927,45107,44927,0.05,1000,2)"),
    ]
    # ACCRINTM: issue and settlement (maturity).
    accrintm = (
        (d(2023, 1, 15), d(2023, 7, 15)), (d(2022, 11, 30), d(2025, 2, 28)),
        (d(2024, 2, 29), d(2024, 3, 1)), (d(2020, 1, 31), d(2030, 1, 31)),
    )  # fmt: skip
    for issue, settle in accrintm:
        for basis in bases:
            add(Case("accrintm", "ACCRINTM({1},{2},0.05,1000,{3})", (issue, settle, basis)))
    cases += [
        Case("accrintm", "ACCRINTM(44927,45000,0.05,)"),  # three arguments: Excel refuses
        Case("accrintm", "ACCRINTM(45000,44927,0.05,1000)"),
        Case("accrintm", "ACCRINTM(44927,44927,0.05,1000)"),
        Case("accrintm", "ACCRINTM(44927,45000,0,1000)"),
        Case("accrintm", "ACCRINTM(44927,45000,0.05,0)"),
        Case("accrintm", "ACCRINTM(44927,45000,0.05,1000,5)"),
    ]
    # PRICEMAT and YIELDMAT: settlement, maturity, issue.
    mat = [
        (d(2023, 3, 15), d(2023, 11, 3), d(2022, 11, 8)),
        (d(2023, 2, 28), d(2026, 2, 28), d(2022, 11, 30)),
        (d(2024, 2, 29), d(2024, 3, 31), d(2024, 2, 29)),
        (d(2023, 6, 30), d(2033, 12, 31), d(2021, 1, 31)),
    ]
    for settle, maturity, issue in mat:
        for basis in bases:
            add(Case("pricemat", "PRICEMAT({1},{2},{3},0.061,0.061,{4})",
                     (settle, maturity, issue, basis)))  # fmt: skip
            add(Case("pricemat", "PRICEMAT({1},{2},{3},0.05,0.08,{4})",
                     (settle, maturity, issue, basis)))  # fmt: skip
            add(Case("yieldmat", "YIELDMAT({1},{2},{3},0.0625,100.0123,{4})",
                     (settle, maturity, issue, basis)))  # fmt: skip
            add(Case("yieldmat", "YIELDMAT({1},{2},{3},0.05,93.5,{4})",
                     (settle, maturity, issue, basis)))  # fmt: skip
    for f in ("PRICEMAT", "YIELDMAT"):
        third = "0.061" if f == "PRICEMAT" else "100"
        cases += [
            Case(f.lower(), f"{f}(45000,44927,44800,0.05,{third})"),
            Case(f.lower(), f"{f}(45000,45200,45100,0.05,{third})"),
            Case(f.lower(), f"{f}(45000,45200,44800,-0.05,{third})"),
            Case(f.lower(), f"{f}(45000,45200,44800,0.05,-1)"),
            Case(f.lower(), f"{f}(45000,45200,44800,0,{third})"),
            Case(f.lower(), f"{f}(45000,45200,44800,0.05,{third},5)"),
            Case(f.lower(), f"{f}(45000,45000,44800,0.05,{third})"),
        ]
    # ODDFPRICE and ODDFYIELD: settlement, maturity, issue, first coupon (short and long first
    # periods); ODDLPRICE and ODDLYIELD: settlement, maturity, last interest.
    oddf = [
        (d(2008, 11, 11), d(2021, 3, 1), d(2008, 10, 15), d(2009, 3, 1)),
        (d(2023, 2, 1), d(2028, 6, 30), d(2023, 1, 15), d(2023, 6, 30)),
        (d(2023, 2, 1), d(2028, 6, 30), d(2022, 3, 15), d(2023, 6, 30)),
        (d(2024, 3, 1), d(2026, 2, 28), d(2024, 2, 29), d(2024, 8, 31)),
    ]
    for settle, maturity, issue, first in oddf:
        for freq in (1.0, 2.0, 4.0):
            for basis in bases:
                add(Case("oddfprice", "ODDFPRICE({1},{2},{3},{4},0.0785,0.0625,100,{5},{6})",
                         (settle, maturity, issue, first, freq, basis)))  # fmt: skip
                add(Case("oddfyield", "ODDFYIELD({1},{2},{3},{4},0.0575,84.5,100,{5},{6})",
                         (settle, maturity, issue, first, freq, basis)))  # fmt: skip
    oddl = [
        (d(2008, 2, 7), d(2008, 6, 15), d(2007, 10, 15)),
        (d(2023, 2, 1), d(2023, 9, 30), d(2022, 12, 31)),
        (d(2023, 2, 1), d(2024, 3, 15), d(2022, 12, 31)),
        (d(2024, 3, 1), d(2024, 5, 31), d(2024, 2, 29)),
    ]
    for settle, maturity, last in oddl:
        for freq in (1.0, 2.0, 4.0):
            for basis in bases:
                add(Case("oddlprice", "ODDLPRICE({1},{2},{3},0.0375,0.0405,100,{4},{5})",
                         (settle, maturity, last, freq, basis)))  # fmt: skip
                add(Case("oddlyield", "ODDLYIELD({1},{2},{3},0.0375,99.875,100,{4},{5})",
                         (settle, maturity, last, freq, basis)))  # fmt: skip
    for f, args in (
        ("ODDFPRICE", "{s},{m},{i},{f},0.0785,0.0625,100,2"),
        ("ODDFYIELD", "{s},{m},{i},{f},0.0575,84.5,100,2"),
    ):
        odd_edges = (
            (45000, 46000, 45100, 45200), (45000, 46000, 44900, 44950),
            (45000, 44990, 44900, 45100), (45000, 46000, 44900, 46100),
        )  # fmt: skip
        for s_, m_, i_, f_ in odd_edges:
            add(Case(f.lower(), f"{f}({args.format(s=s_, m=m_, i=i_, f=f_)})"))
        three = args.format(s=45000, m=46000, i=44900, f=45100).removesuffix(",2") + ",3"
        add(Case(f.lower(), f"{f}({three})"))  # a frequency of 3
    for f, tail in (("ODDLPRICE", "0.0375,0.0405,100"), ("ODDLYIELD", "0.0375,99.875,100")):
        for s_, m_, l_ in ((45000, 45100, 45050), (45000, 45100, 45200), (45000, 44990, 44900)):
            add(Case(f.lower(), f"{f}({s_},{m_},{l_},{tail},2)"))
        add(Case(f.lower(), f"{f}(45000,45100,44900,{tail},3)"))
        add(Case(f.lower(), f"{f}(45000,45100,44900,{tail},2,5)"))
    # AMORDEGRC and AMORLINC: the documented example, every period and basis, lives that change
    # AMORDEGRC's coefficient (rate 0.4, 0.25, 0.15, 0.1), salvage above cost, a purchase on the
    # first period's end.
    for f in ("AMORDEGRC", "AMORLINC"):
        for rate in (0.4, 0.25, 0.15, 0.1):
            for period in range(0, 12):
                add(Case(f.lower(), f"{f}(2400,39679,39813,300,{period},{rate},1)"))
        for basis in (0.0, 1.0, 2.0, 3.0, 4.0, 5.0):
            add(Case(f.lower(), f"{f}(2400,39679,39813,300,1,0.15,{basis})"))
        cases += [
            Case(f.lower(), f"{f}(2400,39679,39813,3000,1,0.15,1)"),
            Case(f.lower(), f"{f}(2400,39813,39813,300,0,0.15,1)"),
            Case(f.lower(), f"{f}(2400,39679,39813,300,1.7,0.15,1)"),
            Case(f.lower(), f"{f}(2400,39679,39813,300,-1,0.15,1)"),
            Case(f.lower(), f"{f}(2400,39679,39813,300,1,0,1)"),
            Case(f.lower(), f"{f}(0,39679,39813,0,1,0.15,1)"),
            Case(f.lower(), f"{f}(2400,39679,39600,300,1,0.15,1)"),
            Case(f.lower(), f"{f}(2400,39679,39813,300,1,0.15)"),
        ]
    cases += [
        Case("euroconvert", 'EUROCONVERT(1,"EUR","DEM")'),
        Case("euroconvert", 'EUROCONVERT(1.2,"FRF","DEM",TRUE,3)'),
        Case("euroconvert", 'ISERROR(EUROCONVERT(1,"EUR","DEM"))'),
    ]
    # ACCRINT with issue inside an earlier quarter of a long first period, whose 90 days differ
    # from the 91 of the period ending on the first interest date; settlement before and after
    # the first interest date.
    for settle in (d(2023, 2, 1), d(2024, 2, 1)):
        for method in ("TRUE", "FALSE"):
            add(Case("accrint", f"ACCRINT({{1}},{{2}},{{3}},0.05,1000,4,1,{method})",
                     (d(2022, 3, 15), d(2023, 6, 30), settle)))  # fmt: skip
    # ODDFPRICE and ODDFYIELD: a first period exactly E long with issue after the period's start
    # (basis 2: 180 actual days); issue on the period's start with a shorter first period (basis
    # 3, 90 days against 91.25); a first coupon off maturity's coupon dates on the 30th of a
    # month whose maturity is the 15th.
    odd_more = (
        (d(2024, 1, 20), d(2026, 7, 16), d(2024, 1, 18), d(2024, 7, 16), 2.0, 2.0),
        (d(2022, 12, 15), d(2025, 2, 28), d(2022, 11, 30), d(2023, 2, 28), 4.0, 3.0),
        (d(2023, 2, 1), d(2028, 6, 15), d(2023, 1, 15), d(2023, 6, 30), 2.0, 0.0),
    )
    for inputs in odd_more:
        add(Case("oddfprice", "ODDFPRICE({1},{2},{3},{4},0.0785,0.0625,100,{5},{6})", inputs))
        add(Case("oddfyield", "ODDFYIELD({1},{2},{3},{4},0.0575,84.5,100,{5},{6})", inputs))
    return cases


def bonds() -> list[Case]:
    cases: list[Case] = []
    add = cases.append
    for a in DAY_COUNT_DATES:
        for b in DAY_COUNT_DATES:
            add(Case("days360", "DAYS360({1},{2})", (a, b)))
            add(Case("days360", "DAYS360({1},{2},TRUE)", (a, b)))
    for a in DAY_COUNT_DATES:
        for b in DAY_COUNT_DATES:
            for basis in (0.0, 1.0, 2.0, 3.0, 4.0):
                add(Case("yearfrac", "YEARFRAC({1},{2},{3})", (a, b, basis)))
    cases += [
        Case("yearfrac", "YEARFRAC(44927,45000)"),
        Case("yearfrac", "YEARFRAC(44927,45000,5)"),
        Case("yearfrac", "YEARFRAC(44927,45000,-1)"),
        Case("yearfrac", "YEARFRAC(44927,45000,1.9)"),
        Case("yearfrac", "YEARFRAC(44927.9,45000.2,1)"),
        Case("yearfrac", 'YEARFRAC("1/1/2023","3/15/2023",1)'),
        Case("yearfrac", "YEARFRAC(-1,45000)"),
        Case("yearfrac", "YEARFRAC(1,59,1)"),
        Case("yearfrac", "YEARFRAC(1,61,1)"),
        Case("yearfrac", "YEARFRAC(36526,73051,1)"),
        Case("days360", "DAYS360(44927.9,45000.2)"),
        Case("days360", 'DAYS360("1/31/2023","3/31/2023")'),
        Case("days360", "DAYS360(-1,45000)"),
        Case("days360", "DAYS360(1,61)"),
        Case("days360", "DAYS360(44927,45000,2)"),
    ]
    coup = ("COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD")
    for s, m in BOND_DATES:
        for freq in (1.0, 2.0, 4.0):
            for basis in (0.0, 1.0, 2.0, 3.0, 4.0):
                for fn in coup:
                    add(Case(fn.lower(), f"{fn}({{1}},{{2}},{{3}},{{4}})", (s, m, freq, basis)))
                add(Case("price", "PRICE({1},{2},{3},{4},{5},{6},{7})",
                         (s, m, 0.0575, 0.065, 100.0, freq, basis)))  # fmt: skip
                add(Case("yield", "YIELD({1},{2},{3},{4},{5},{6},{7})",
                         (s, m, 0.0575, 95.04287, 100.0, freq, basis)))  # fmt: skip
                add(Case("duration", "DURATION({1},{2},{3},{4},{5},{6})",
                         (s, m, 0.08, 0.09, freq, basis)))  # fmt: skip
                add(Case("mduration", "MDURATION({1},{2},{3},{4},{5},{6})",
                         (s, m, 0.08, 0.09, freq, basis)))  # fmt: skip
    s, m = BOND_DATES[0]
    for rate, yld, red in [(0.0, 0.065, 100.0), (0.0575, 0.0, 100.0), (0.0575, -0.01, 100.0),
                           (0.0575, 0.065, 0.0), (-0.01, 0.065, 100.0), (0.0575, 0.065, 105.0),
                           (0.2, 0.5, 100.0), (0.0575, 10.0, 100.0)]:  # fmt: skip
        add(Case("price", "PRICE({1},{2},{3},{4},{5},2,0)", (s, m, rate, yld, red)))
    for rate, pr, red in [(0.0575, 100.0, 100.0), (0.0575, 50.0, 100.0), (0.0575, 200.0, 100.0),
                          (0.0, 95.0, 100.0), (0.0575, 0.0, 100.0), (0.0575, 95.0, 0.0),
                          (0.2, 30.0, 100.0), (0.0575, 1.0, 100.0)]:  # fmt: skip
        add(Case("yield", "YIELD({1},{2},{3},{4},{5},2,0)", (s, m, rate, pr, red)))
    for fn, args in [("PRICE", "{1},{2},0.0575,0.065,100"), ("YIELD", "{1},{2},0.0575,95,100"),
                     ("MDURATION", "{1},{2},0.08,0.09"), ("DURATION", "{1},{2},0.08,0.09"),
                     ("COUPNUM", "{1},{2}"), ("COUPDAYS", "{1},{2}")]:  # fmt: skip
        for tail in (",2", ",3", ",2,5", ",2,-1", ",2.9,0", ",2,0.5"):
            add(Case(fn.lower(), f"{fn}({args}{tail})", (s, m)))
        add(Case(fn.lower(), f"{fn}({args},2)", (m, s)))
        add(Case(fn.lower(), f"{fn}({args},2)", (s, s)))
        add(Case(fn.lower(), f"{fn}({args},2)", (s + 0.7, m + 0.2)))
        add(Case(fn.lower(), f"{fn}({args},2)", ("2/15/2008", m)))
        add(Case(fn.lower(), f"{fn}({args},2)", (True, m)))
    cases += [
        Case("price", "PRICE(39493,43054,0.0575,0.065,100,2)"),
        Case("yield", "YIELD(39493,43054,0.0575,95.04287,100,2)"),
        Case("mduration", "MDURATION(39493,43054,0.08,0.09,2)"),
        Case("price", "PRICE(39493,39494,0.0575,0.065,100,2,0)"),
        Case("yield", "YIELD(39493,39494,0.0575,99.99,100,2,0)"),
        Case("yield", "YIELD(39493,39600,0.0575,99,100,2,1)"),
        Case("mduration", "MDURATION(39493,43054,0.08,-0.5,2,0)"),
        Case("mduration", "MDURATION(39493,43054,-0.08,0.09,2,0)"),
    ]
    # A settlement whose coupon period would begin before 1900, and a logical maturity.
    for fn, args in [("PRICE", "{1},{2},0.0575,0.065,100"), ("YIELD", "{1},{2},0.0575,95,100"),
                     ("MDURATION", "{1},{2},0.08,0.09"), ("DURATION", "{1},{2},0.08,0.09"),
                     ("COUPNUM", "{1},{2}"), ("COUPDAYS", "{1},{2}")]:  # fmt: skip
        for inputs in ((1.0, m), (100.0, m), (s, True)):
            add(Case(fn.lower(), f"{fn}({args},2)", inputs))
    return cases


# Working days and time parts ----------------------------------------------------------------

WORK_TABLE: dict[str, Input] = {
    # holidays: a weekday, a Saturday, a duplicate, a text date, a fraction, a blank, text
    "CB1": _serial(2024, 1, 1), "CB2": _serial(2024, 1, 6), "CB3": _serial(2024, 1, 1),
    "CB4": "1/15/2024", "CB5": _serial(2024, 2, 19) + 0.75, "CB7": "x",
    "CC1": _serial(2024, 1, 1), "CC2": _serial(2024, 1, 15), "CC3": _serial(2024, 12, 25),
    "CD1": _serial(2024, 1, 1), "CD2": NA,
}  # fmt: skip
WORK_STARTS = [
    _serial(2023, 12, 29), _serial(2024, 1, 5), _serial(2024, 1, 6), _serial(2024, 1, 7),
    _serial(2024, 1, 1), _serial(2024, 2, 19) + 0.5,
]  # fmt: skip
WEEKENDS: list[Input] = [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 11.0, 12.0, 13.0, 14.0, 15.0, 16.0,
                         17.0, 0.0, 8.0, 18.0, "0000011", "1000001", "1111110", "1111111",
                         "0000000", "000001", "00000a1", "abc", True, None, 1.5]  # fmt: skip


def workdays() -> list[Case]:
    cases: list[Case] = []
    add = cases.append
    for s in WORK_STARTS:
        for days in (0.0, 1.0, -1.0, 5.0, -5.0, 10.0, 2.7, -2.7, 260.0, -260.0):
            add(Case("workday", "WORKDAY({1},{2})", (s, days)))
            add(Case("workday", "WORKDAY({1},{2},CB1:CB5)", (s, days)))
        for e in WORK_STARTS:
            add(Case("networkdays", "NETWORKDAYS({1},{2})", (s, e + 30)))
            add(Case("networkdays", "NETWORKDAYS({1},{2},CC1:CC3)", (s, e + 30)))
            add(Case("networkdays", "NETWORKDAYS({1},{2})", (e + 30, s)))
    for w in WEEKENDS:
        for name in ("WORKDAY.INTL", "_xlfn.WORKDAY.INTL"):
            add(Case("workday.intl", f"{name}({{1}},7,{{2}})", (WORK_STARTS[0], w)))
        for name in ("NETWORKDAYS.INTL", "_xlfn.NETWORKDAYS.INTL"):
            add(Case("networkdays.intl", f"{name}({{1}},{{2}},{{3}})",
                     (WORK_STARTS[0], WORK_STARTS[0] + 40, w)))  # fmt: skip
    for s in WORK_STARTS:
        add(Case("workday.intl", "WORKDAY.INTL({1},-9,7,CB1:CB5)", (s,)))
        add(Case("networkdays.intl", "NETWORKDAYS.INTL({1},{2},11,CC1:CC3)", (s, s + 400)))
    for v in KINDS_ARG:
        add(Case("workday", "WORKDAY({1},3)", (v,)))
        add(Case("workday", "WORKDAY(45292,{1})", (v,)))
        add(Case("networkdays", "NETWORKDAYS({1},45320)", (v,)))
        add(Case("networkdays", "NETWORKDAYS(45292,45320,{1})", (v,)))
    cases += [
        Case("workday", "WORKDAY(45292,3,CB7)"),
        Case("workday", "WORKDAY(45292,3,CD1:CD2)"),
        Case("workday", "WORKDAY(45292,3,{45293,45294})"),
        Case("workday", "WORKDAY(-1,3)"),
        Case("workday", "WORKDAY(2958465,1)"),
        Case("workday", "WORKDAY(1,-1)"),
        Case("workday", "WORKDAY(45292,{1,2})"),
        Case("networkdays", "NETWORKDAYS(45292,45320,CB7)"),
        Case("networkdays", "NETWORKDAYS(45292,45320,CD1:CD2)"),
        Case("networkdays", "NETWORKDAYS(45292,45292)"),
        Case("networkdays", "NETWORKDAYS(45293,45293)"),
        Case("networkdays", "NETWORKDAYS(-1,45320)"),
        Case("networkdays", "NETWORKDAYS(0,10)"),
        Case("networkdays", 'NETWORKDAYS("1/1/2024","2/1/2024")'),
    ]
    times: list[Input] = [0.0, 0.5, 0.75, 0.999999, 0.9999999999, 45000.25, 1 / 3, 2 / 3,
                          0.5 + 1 / 86400 * 0.4999, 0.5 + 1 / 86400 * 0.5, 0.5 + 0.5 / 1440,
                          -0.5, 2958465.99999, 2958466.0, "12:30:45", "3:15 PM",
                          "25:00", "1/2/2024 6:07:08", True, "abc", None, EMPTY_TEXT, NA,
                          0.4999999999999999, 0.041666666666666664]  # fmt: skip
    for fn in ("HOUR", "MINUTE", "SECOND"):
        for v in times:
            add(Case(fn.lower(), f"{fn}({{1}})", (v,)))
    return cases


# Statistics -----------------------------------------------------------------------------------

_STAT_COLUMNS: dict[str, list[Input]] = {
    "DA": [2.0, 4.0, 4.0, 4.0, 5.0, 5.0, 7.0, 9.0],
    "DB": [1.0, "3", True, None, "abc", 4.5, EMPTY_TEXT, 0.0, -1.5, False],
    "DC": [1e9 + 0.1, 1e9 + 0.2, 1e9 + 0.3, 1e9 + 0.4],
    "DD": [1.0, 2.0, 3.0, 4.0, 5.0, 6.0],
    "DE": [2.1, 3.9, 6.2, 7.8, 10.1, 12.2],
    "DF": [5.0, 5.0, 5.0, 5.0, 5.0, 5.0],
    "DG": [1.0, NA, 3.0],
    "DH": [7.0],
    "DI": [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7],
    "DJ": [10.0, 20.0, 20.0, 30.0, 5.0, 20.0],
    "DK": [1.0, "x", 3.0, None, 5.0, True],
    "DL": [3.0, 1.0, 4.0, 1.0, 5.0, 9.0, 2.0, 6.0],
    "DM": [1e-300, 2e-300, 3e-300],
    "DN": [1e300, 1e300, -1e300],
}
STAT_TABLE: dict[str, Input] = {
    f"{col}{i}": v
    for col, values in _STAT_COLUMNS.items()
    for i, v in enumerate(values, 1)
    if v is not None
}


def _col(col: str) -> str:
    return f"{col}1:{col}{len(_STAT_COLUMNS[col])}"


def statistics() -> list[Case]:
    cases: list[Case] = []
    add = cases.append
    aggregates = ("STDEV", "STDEVP", "_xlfn.STDEV.S", "_xlfn.STDEV.P", "VAR", "VARP",
                  "_xlfn.VAR.S", "_xlfn.VAR.P", "AVERAGEA", "MINA", "MAXA", "MEDIAN", "SUMSQ",
                  "STDEVA", "STDEVPA", "VARA", "VARPA")  # fmt: skip
    for fn in aggregates:
        tag = fn.removeprefix("_xlfn.").lower()
        for col in ("DA", "DB", "DC", "DG", "DH", "DI", "DK", "DL", "DM", "DN"):
            add(Case(tag, f"{fn}({_col(col)})"))
        cases += [
            Case(tag, f"{fn}(2,4,4,4,5,5,7,9)"),
            Case(tag, f'{fn}(1,"3",TRUE)'),
            Case(tag, f"{fn}({{1,2;3,4}})"),
            Case(tag, f'{fn}({{1,"a",TRUE,2}})'),
            Case(tag, f"{fn}(DA1:DA4,DL1:DL3,10)"),
            Case(tag, f"{fn}(1)"),
            Case(tag, f'{fn}("abc",1,2)'),
            Case(tag, f"{fn}(DA1:DA8*1)"),
        ]
        for v in KINDS_ARG:
            add(Case(tag, f"{fn}({{1}},1,2)", (v,)))
    for x, y in (("DD", "DE"), ("DD", "DF"), ("DD", "DD"), ("DA", "DL"), ("DC", "DA")):
        add(Case("correl", f"CORREL({x}1:{x}6,{y}1:{y}6)"))
    cases += [
        Case("correl", "CORREL(DD1:DD6,DE1:DE5)"),
        Case("correl", "CORREL(DK1:DK6,DD1:DD6)"),
        Case("correl", "CORREL(DG1:DG3,DD1:DD3)"),
        Case("correl", "CORREL({1,2,3},{2,4,7})"),
        Case("correl", "CORREL(DH1,DH1)"),
        Case("correl", "CORREL(DD1:DD2,DE1:DE2)"),
    ]
    for args in ("DE1:DE6,DD1:DD6", "DE1:DE6", "DE1:DE6,DD1:DD6,FALSE", "DE1:DE6,DD1:DD6,TRUE,TRUE",
                 "DF1:DF6,DD1:DD6", "DE1:DE6,DD1:DD6,TRUE,FALSE"):  # fmt: skip
        add(Case("linest", f"LINEST({args})"))
        for r, c in ((1, 2), (2, 1), (2, 2), (3, 1), (3, 2), (4, 1), (4, 2), (5, 1), (5, 2)):
            add(Case("linest", f"INDEX(LINEST({args}),{r},{c})"))
    cases += [
        Case("linest", "INDEX(LINEST({1,2,4},{1,2,3}),1,1)"),
        Case("linest", "LINEST(DE1:DE6,DD1:DD5)"),
        Case("linest", "LINEST(DK1:DK6,DD1:DD6)"),
        Case("linest", "INDEX(LINEST(DC1:DC4,DD1:DD4,TRUE,TRUE),3,1)"),
    ]
    for fn in ("RANK", "_xlfn.RANK.EQ", "_xlfn.RANK.AVG"):
        tag = fn.removeprefix("_xlfn.").lower()
        for v in (20.0, 10.0, 30.0, 5.0, 25.0, 20.5):
            add(Case(tag, f"{fn}({{1}},DJ1:DJ6)", (v,)))
            add(Case(tag, f"{fn}({{1}},DJ1:DJ6,1)", (v,)))
        cases += [
            Case(tag, f"{fn}(3,DK1:DK6)"),
            Case(tag, f"{fn}(3,DK1:DK6,-1)"),
            Case(tag, f"{fn}(1,DG1:DG3)"),
            Case(tag, f'{fn}("20",DJ1:DJ6)'),
            Case(tag, f"{fn}(TRUE,DK1:DK6)"),
        ]
    zs = [-40.0, -38.5, -10.0, -5.0, -3.0, -1.5, -1.0, -0.5, -1e-10, 0.0, 0.5, 1.0, 1.96, 3.0,
          5.0, 8.3, 10.0, 40.0, 0.6744897501960817, -2.3263478740408408]  # fmt: skip
    for z in zs:
        add(Case("normsdist", "NORMSDIST({1})", (z,)))
        add(Case("norm.s.dist", "_xlfn.NORM.S.DIST({1},TRUE)", (z,)))
        add(Case("norm.s.dist", "_xlfn.NORM.S.DIST({1},FALSE)", (z,)))
    normals = [(42.0, 40.0, 1.5), (0.0, 0.0, 1.0), (100.0, 0.0, 1.0), (-3.0, 1.0, 2.0),
               (1.0, 1.0, 1e-10), (1.0, 1.0, 0.0), (1.0, 1.0, -1.0), (5.0, 2.0, 1e10)]  # fmt: skip
    for x, mean, sd in normals:
        for cum in ("TRUE", "FALSE"):
            add(Case("normdist", f"NORMDIST({{1}},{{2}},{{3}},{cum})", (x, mean, sd)))
            add(Case("norm.dist", f"_xlfn.NORM.DIST({{1}},{{2}},{{3}},{cum})", (x, mean, sd)))
    ps = [1e-300, 1e-10, 0.001, 0.02425, 0.025, 0.1, 0.3, 0.5, 0.6, 0.908789, 0.97575, 0.975,
          0.999, 1 - 1e-10, 0.0, 1.0, -0.1, 1.5]  # fmt: skip
    for p in ps:
        add(Case("normsinv", "NORMSINV({1})", (p,)))
        add(Case("norm.s.inv", "_xlfn.NORM.S.INV({1})", (p,)))
        add(Case("norminv", "NORMINV({1},40,1.5)", (p,)))
        add(Case("norm.inv", "_xlfn.NORM.INV({1},40,1.5)", (p,)))
    for v in KINDS_ARG:
        add(Case("normsdist", "NORMSDIST({1})", (v,)))
        add(Case("norminv", "NORMINV({1},0,1)", (v,)))
        add(Case("normdist", "NORMDIST(1,0,1,{1})", (v,)))
    cases += [
        Case("norminv", "NORMINV(0.5,0,0)"),
        Case("norminv", "NORMINV(0.5,0,-1)"),
        Case("normsdist", "NORMSDIST({-1,0,1})"),
        Case("normsdist", "SUM(NORMSDIST({-1,1}))"),
    ]
    return cases


# The rest of the most used: TRANSPOSE, ADDRESS, REPT, RAND, the D functions, REPLACE, CHAR ------

MISC_TABLE: dict[str, Input] = {
    # a database: a header row and six records
    "DP1": "Part", "DQ1": "Weight", "DR1": "Days", "DS1": "Score",
    "DP2": "Bolt", "DQ2": 17.0, "DR2": 21.0, "DS2": 15.0,
    "DP3": "Nut", "DQ3": 11.0, "DR3": 10.0, "DS3": 11.0,
    "DP4": "Gear", "DQ4": 15.0, "DR4": 16.0, "DS4": 8.0,
    "DP5": "Bolt", "DQ5": 13.0, "DR5": 12.0, "DS5": 12.0,
    "DP6": "Nut", "DQ6": 7.0, "DR6": 9.0, "DS6": 6.0,
    "DP7": "Boltcutter", "DQ7": 6.0, "DR7": 5.0, "DS7": "n/a",
    # criteria ranges
    "DU1": "Part", "DU2": "Bolt",
    "DV1": "Weight", "DV2": ">10",
    "DW1": "Part", "DX1": "Weight", "DW2": "Bolt", "DX2": ">10",
    "DY1": "Part", "DY2": "Bolt", "DY3": "Nut",
    "DZ1": "Part", "DZ2": "=Bolt",
    "EA1": "Part", "EA2": "B*",
    "EB1": "Weight",
    "EC1": "Nope", "EC2": "x",
    "ED1": "Calc", "ED2": FormulaInput("=DQ2>DR2"),
    "EE1": "Weight", "EF1": "Weight", "EE2": ">10", "EF2": "<16",
    "EG1": "part", "EG2": "nut",
    # cells for TRANSPOSE
    "EI1": 1.0, "EJ1": 2.0, "EK1": 3.0, "EI2": "a", "EJ2": True, "EK2": NA,
}  # fmt: skip
CRITERIA_RANGES = ["DU1:DU2", "DV1:DV2", "DW1:DX2", "DY1:DY3", "DZ1:DZ2", "EA1:EA2", "EB1:EB2",
                   "EC1:EC2", "ED1:ED2", "EE1:EF2", "EG1:EG2"]  # fmt: skip


def misc() -> list[Case]:
    cases: list[Case] = []
    add = cases.append
    cases += [
        Case("transpose", "TRANSPOSE(EI1:EK2)"),
        Case("transpose", "INDEX(TRANSPOSE(EI1:EK2),3,1)"),
        Case("transpose", "INDEX(TRANSPOSE(EI1:EK2),2,2)"),
        Case("transpose", "ROWS(TRANSPOSE(EI1:EK2))"),
        Case("transpose", "COLUMNS(TRANSPOSE(EI1:EK2))"),
        Case("transpose", "SUM(TRANSPOSE(EI1:EK1))"),
        Case("transpose", "SUMPRODUCT(TRANSPOSE(EI1:EK1)*{1;2;3})"),
        Case("transpose", "INDEX(TRANSPOSE({1,2,3}),2,1)"),
        Case("transpose", "TRANSPOSE(5)"),
        Case("transpose", 'TRANSPOSE("x")'),
        Case("transpose", "INDEX(TRANSPOSE(EI1:EK2),2,3)"),
        Case("transpose", "INDEX(TRANSPOSE(EI1:EI2),1,2)"),
    ]
    for r, c in ((1.0, 1.0), (5.0, 3.0), (1048576.0, 16384.0), (0.0, 1.0), (1.0, 16385.0),
                 (2.9, 27.9), (100.0, 702.0), (100.0, 703.0)):  # fmt: skip
        add(Case("address", "ADDRESS({1},{2})", (r, c)))
        for kind in (1.0, 2.0, 3.0, 4.0, 0.0, 5.0):
            add(Case("address", "ADDRESS({1},{2},{3})", (r, c, kind)))
            add(Case("address", "ADDRESS({1},{2},{3},FALSE)", (r, c, kind)))
    for sheet in ("Sheet1", "My Sheet", "", "it's", "A1", "[b]x", "Résumé", "1x", "TRUE"):
        add(Case("address", "ADDRESS(2,3,1,TRUE,{1})", (sheet,)))
        add(Case("address", "ADDRESS(2,3,4,FALSE,{1})", (sheet,)))
    for v in KINDS_ARG:
        add(Case("address", "ADDRESS({1},2)", (v,)))
        add(Case("address", "ADDRESS(2,2,1,{1})", (v,)))
    for text, n in (("ab", 3.0), ("ab", 0.0), ("ab", 2.9), ("ab", -1.0), ("", 5.0),
                    ("x", 32767.0), ("x", 32768.0), ("ab", 16384.0), ("ab", 16383.5), (1.5, 2.0),
                    (True, 2.0), ("é", 3.0)):  # fmt: skip
        add(Case("rept", "REPT({1},{2})", (text, n)))
        add(Case("rept", "LEN(REPT({1},{2}))", (text, n)))
    cases += [
        Case("rand", "AND(RAND()>=0,RAND()<1)"),
        Case("rand", "ISNUMBER(RAND())"),
        Case("randbetween", "RANDBETWEEN(3,3)"),
        Case("randbetween", "RANDBETWEEN(5,1)"),
        Case("randbetween", "RANDBETWEEN(1.5,2.5)"),
        Case("randbetween", "RANDBETWEEN(2.5,2.7)"),
        Case("randbetween", "AND(RANDBETWEEN(1,6)>=1,RANDBETWEEN(1,6)<=6)"),
        Case("randbetween", "RANDBETWEEN(-2.5,-2.2)"),
        Case("randbetween", 'RANDBETWEEN("a",2)'),
        Case("randbetween", "INT(RANDBETWEEN(1,10))=RANDBETWEEN(4,4)+0*RAND()-4+RANDBETWEEN(1,1)"),
    ]
    fields = ['"Score"', "4", '"Days"', '"score"', "0", "5", '"Nope"', "DS1", "2.9", "TRUE"]
    for fn in ("DSUM", "DAVERAGE", "DCOUNT", "DMAX", "DMIN"):
        for crit in CRITERIA_RANGES:
            add(Case(fn.lower(), f'{fn}(DP1:DS7,"Score",{crit})'))
        for field in fields:
            add(Case(fn.lower(), f"{fn}(DP1:DS7,{field},DY1:DY3)"))
        cases += [
            Case(fn.lower(), f'{fn}(DP1:DS7,"Part",DU1:DU2)'),
            Case(fn.lower(), f'{fn}(DP1:DS1,"Score",DU1:DU2)'),
            Case(fn.lower(), f'{fn}(DP1:DS7,"Score",DU1)'),
            Case(fn.lower(), f'{fn}(DP2:DS7,"Score",DU1:DU2)'),
        ]
    cases += [Case("dcount", "DCOUNT(DP1:DS7,,DY1:DY3)"), Case("dsum", "DSUM(DP1:DS7,,DY1:DY3)")]
    for old, start, num, new in (("abcdef", 2.0, 3.0, "XY"), ("abcdef", 1.0, 0.0, "Z"),
                                 ("abcdef", 7.0, 2.0, "Z"), ("abcdef", 10.0, 2.0, "Z"),
                                 ("abcdef", 0.0, 1.0, "Z"), ("abcdef", 2.0, -1.0, "Z"),
                                 ("abcdef", 2.9, 1.9, "Z"), ("abc", 2.0, 100.0, ""),
                                 (12345.0, 2.0, 2.0, 0.0), ("", 1.0, 1.0, "x"),
                                 (True, 1.0, 1.0, "x"), ("abc", 32768.0, 1.0, "x")):  # fmt: skip
        add(Case("replace", "REPLACE({1},{2},{3},{4})", (old, start, num, new)))
    for n in [float(i) for i in range(0, 257)] + [1.5, 65.9, -1.0, 1e10]:
        add(Case("char", "CHAR({1})", (n,)))
    for v in KINDS_ARG:
        add(Case("char", "CHAR({1})", (v,)))
    for text in ("A", "abc", "", "é", "€", "ÿ", " ", "1", "\u2603", "\U0001f600"):
        add(Case("code", "CODE({1})", (text,)))
    add(Case("code", "CODE(CHAR(200))"))
    add(Case("code", "CODE(TRUE)"))
    add(Case("code", "CODE(65)"))
    return cases


# TEXT, DOLLAR, FIXED --------------------------------------------------------------------------

TEXT_VALUES: list[Input] = [
    0.0, 1.0, -1.0, 1234.5678, -1234.5678, 0.5, 0.125, 2.675, 1e15, 123456789012.345, 1e-7,
    45292.75, 0.999999, 60.0, 1.5e20, -0.0001, 12.0, 0.05, 3.14159265358979, 45000.0001,
    "abc", True, None, NA,
]  # fmt: skip
TEXT_FORMATS = [
    "0", "0.00", "#,##0", "#,##0.00", "0%", "0.0%", "0.00E+00", "##0.0E+0", "# ?/?",
    "# ??/??", "$#,##0.00_);($#,##0.00)", "mm/dd/yyyy", "dddd, mmmm d, yyyy", "h:mm AM/PM",
    "[h]:mm:ss", "General", "@", "0;-0;\"zero\"", "[Red]0.0", "*-0", "0_)", "00000",
    "\"Total: \"0", "yyyy-mm-dd hh:mm:ss.000", "mmm-yy", "d-mmm", "0.0,,\"M\"", "#,##0,",
    "[<1000]0;[>=1000]#,##0", "?.??", "0.00e+00", "", "0.0.0", "General;General;General",
    "#.##", ".00", "0 \"days\"", "[$€-2] #,##0.00", "mm:ss.0",
]  # fmt: skip


def textfmt() -> list[Case]:
    cases: list[Case] = []
    add = cases.append
    for fmt in TEXT_FORMATS:
        for v in TEXT_VALUES:
            add(Case("text", "TEXT({1},{2})", (v, fmt)))
    for v in KINDS_ARG:
        add(Case("text", "TEXT(12.5,{1})", (v,)))
    cases += [
        Case("text", "TEXT(5,0)"),
        Case("text", "TEXT(5.5,0.0)"),
        Case("text", 'TEXT(-5,"0;0")'),
        Case("text", 'TEXT(0,";;;")'),
        Case("text", 'TEXT("12","0.00")'),
        Case("text", 'TEXT("1/2/2024","yyyy")'),
        Case("text", 'TEXT({1.5,2.5},"0")'),
        Case("text", 'TEXT(1234.5,"#,##0.00 ")'),
    ]
    numbers = [0.0, 1.0, -1.0, 1234.5678, -1234.5678, 0.5, 2.675, -2.675, 1.005, 1e15,
               123456789012.345, 1e-10, 9.995, 1.5e20, -0.004, 999999.995, 0.125]  # fmt: skip
    for fn in ("DOLLAR", "FIXED"):
        for x in numbers:
            add(Case(fn.lower(), f"{fn}({{1}})", (x,)))
            for d in (0.0, 1.0, 3.0, -1.0, -2.0, 2.9, -2.9, 10.0, 127.0, 128.0):
                add(Case(fn.lower(), f"{fn}({{1}},{{2}})", (x, d)))
        for v in KINDS_ARG:
            add(Case(fn.lower(), f"{fn}({{1}})", (v,)))
            add(Case(fn.lower(), f"{fn}(1234.5,{{1}})", (v,)))
    for x in numbers:
        add(Case("fixed", "FIXED({1},2,TRUE)", (x,)))
        add(Case("fixed", "FIXED({1},-1,TRUE)", (x,)))
    for v in KINDS_ARG:
        add(Case("fixed", "FIXED(1234.5,1,{1})", (v,)))
    cases += [Case("fixed", "FIXED(1234.5,,TRUE)"), Case("dollar", "DOLLAR(1234.5,)")]
    # A format of a quoted "#" alone: literal text, not a run of # (xlformat 0.3's TEXT).
    cases += [Case("text", 'TEXT(1,"""#""")'), Case("text", 'TEXT(-1,"""#""")')]
    return cases


# Rounding: ties, near-ties and 15- to 17-digit values ------------------------------------------


def rounding_values() -> list[float]:
    ties = [0.5, 1.5, 2.5, 0.05, 0.15, 0.25, 0.35, 1.005, 2.675, 0.125, 0.285, 1.115, 10.235,
            1234.5675, 0.045, 8.345, 1.0005, 5.55, 0.0005, 99.995, 12345.6785, 2.5e-7,
            123456789.125, 1e15 + 0.5, 4.35, 0.615]  # fmt: skip
    values = list(ties)
    for x in (2.675, 1.005, 0.285, 8.345, 99.995, 0.615):
        values += [math.nextafter(x, math.inf), math.nextafter(x, -math.inf)]
    values += [1.23456789012345, 0.1 + 0.2, 1 / 3, 2 / 3, 123.456789012345678, 7.0, 0.0,
               1e-300, 9.99999999999999e20, 5e-11]  # fmt: skip
    return values + [-v for v in values[:20]]


def rounding() -> list[Case]:
    cases = []
    for fn in ("ROUND", "ROUNDUP", "ROUNDDOWN"):
        for x in rounding_values():
            for d in (-2.0, -1.0, 0.0, 1.0, 2.0, 3.0, 4.0, 6.0, 10.0):
                cases.append(Case(fn.lower(), f"{fn}({{1}},{{2}})", (x, d)))
    return cases


MODERN_TABLE: dict[str, Input] = {
    **{f"Z{i}": v for i, v in enumerate((3.0, 1.0, 2.0, 2.0, 5.0, 8.0, -1.0, 2.5), 1)},
    **{f"AA{i}": v for i, v in enumerate((1.0, "x", True, None, 2.0, EMPTY_TEXT, 4.0, False), 1)},
    **{f"AB{i}": v for i, v in enumerate((1.0, NA, 2.0, 3.0), 1)},
    **{
        f"AC{i}": v
        for i, v in enumerate(("apple", "Banana", "cherry", "apple", EMPTY_TEXT, "date"), 1)
    },
    **{f"AD{i}": 10.0 * i for i in range(1, 7)},
    **{f"AE{i}": "abcdef"[i - 1] for i in range(1, 7)},
    **{f"AF{i}": 2.0 * i - 1 for i in range(1, 7)},
    **{f"AG{i}": 13.0 - 2.0 * i for i in range(1, 7)},
    "AI1": 1.0,
    "AJ1": 2.0,
    "AK1": 3.0,
    "AI2": "one",
    "AJ2": "two",
    "AK2": "three",
    "AL1": ",",
    "AL2": ";",
    "AD8": None,
    "AC8": "blank return",
    "AF8": 100.0,
}
_NUM, _MIX, _ERR, _TXT = "$Z$1:$Z$8", "$AA$1:$AA$8", "$AB$1:$AB$4", "$AC$1:$AC$6"
_RET, _RET2, _ASC, _DESC, _NONE = (
    "$AD$1:$AD$6",
    "$AD$1:$AE$6",
    "$AF$1:$AF$6",
    "$AG$1:$AG$6",
    "$AH$1:$AH$5",
)
_CONDS: list[Input] = [">2", "<=2", "<>1", "1", "", "=", "<>", "x", "a*", 1.0, 2.0, True, ">100"]
_F = "_xlfn."


def _criteria_rows(add: Callable[[Case], None]) -> None:
    for c in _CONDS:
        for r in (_NUM, _MIX, _TXT):
            add(Case("averageif", f"AVERAGEIF({r},{{1}})", (c,)))
            add(Case("averageifs", f"AVERAGEIFS({r},{r},{{1}})", (c,)))
            add(Case("maxifs", f"{_F}MAXIFS({r},{r},{{1}})", (c,)))
            add(Case("minifs", f"{_F}MINIFS({r},{r},{{1}})", (c,)))
        add(Case("averageif", f"AVERAGEIF({_TXT},{{1}},{_RET})", (c,)))
        add(Case("averageifs", f"AVERAGEIFS({_RET},{_TXT},{{1}})", (c,)))
        add(Case("averageifs", f'AVERAGEIFS({_RET},{_TXT},{{1}},{_ASC},">3")', (c,)))
        add(Case("maxifs", f"{_F}MAXIFS({_RET},{_TXT},{{1}})", (c,)))
        add(Case("maxifs", f'{_F}MAXIFS({_RET},{_TXT},{{1}},{_ASC},">3")', (c,)))
        add(Case("minifs", f"{_F}MINIFS({_RET},{_TXT},{{1}})", (c,)))
        add(Case("minifs", f'{_F}MINIFS({_RET},{_TXT},{{1}},{_ASC},">3")', (c,)))
    for name, f in (
        ("averageifs", "AVERAGEIFS"),
        ("maxifs", f"{_F}MAXIFS"),
        ("minifs", f"{_F}MINIFS"),
    ):
        add(Case(name, f'{f}({_ERR},{_ERR},">0")'))
        add(Case(name, f'{f}({_ERR},{_ERR},"<>")'))
        add(Case(name, f'{f}({_ERR},{_ERR},"#N/A")'))
        add(Case(name, f'{f}($AD$1:$AD$5,{_TXT},"a*")'))
        add(Case(name, f'{f}({_NONE},{_NONE},"")'))
        add(Case(name, f'{f}({_MIX},{_NUM},">0")'))
    add(Case("averageif", f'AVERAGEIF({_ERR},">0")'))
    add(Case("averageif", f'AVERAGEIF({_ERR},"<>")'))
    add(Case("averageif", f'AVERAGEIF({_ERR},"#N/A")'))
    add(Case("averageif", f'AVERAGEIF({_NONE},"")'))
    add(Case("averageif", f'AVERAGEIF({_TXT},"a*",$AD$3)'))
    add(Case("averageif", f'AVERAGEIF({_TXT},"a*",$XFD$1)'))
    add(Case("averageif", f'AVERAGEIF({_NUM},">0",$AD$1:$AD$2)'))


def _order_rows(add: Callable[[Case], None]) -> None:
    ks: list[Input] = [1.0, 2.0, 8.0, 9.0, 0.0, -1.0, 1.5, 2.9, "2", True, None, "x", NA]
    for fn in ("LARGE", "SMALL"):
        for k in ks:
            add(Case(fn.lower(), f"{fn}({_NUM},{{1}})", (k,)))
        for arg in (
            _MIX,
            _ERR,
            _NONE,
            _TXT,
            "{1,2,3}",
            '{1,"a",TRUE,4}',
            "{1;2;3}",
            "5",
            '"a"',
            '"5"',
            "TRUE",
            "1/0",
            "$Z$1",
            "$AH$1",
            f"({_NUM},{_ASC})",
        ):
            add(Case(fn.lower(), f"{fn}({arg},1)"))
    ps: list[Input] = [
        0.0,
        0.1,
        0.25,
        1.0 / 3,
        0.5,
        0.75,
        0.9,
        0.99,
        1.0,
        -0.1,
        1.1,
        "0.5",
        True,
        False,
        None,
        "x",
        NA,
        1e-10,
        0.123456789,
    ]
    for fn, name in (("PERCENTILE", "percentile"), (f"{_F}PERCENTILE.INC", "percentile.inc")):
        for k in ps:
            add(Case(name, f"{fn}({_NUM},{{1}})", (k,)))
            add(Case(name, f"{fn}({_ASC},{{1}})", (k,)))
        for arg in (
            _MIX,
            _ERR,
            _NONE,
            _TXT,
            "{1,2,3,4}",
            '{1,"a",TRUE,4}',
            "5",
            '"a"',
            "TRUE",
            "1/0",
            "$Z$1",
            "{0.1,0.2,0.3,0.7}",
        ):
            add(Case(name, f"{fn}({arg},0.3)"))
    qs: list[Input] = [0.0, 1.0, 2.0, 3.0, 4.0, 5.0, -1.0, 1.9, 0.5, "2", True, None, "x", NA]
    for fn, name in (("QUARTILE", "quartile"), (f"{_F}QUARTILE.INC", "quartile.inc")):
        for q in qs:
            add(Case(name, f"{fn}({_NUM},{{1}})", (q,)))
        for arg in (_MIX, _ERR, _NONE, "{1,2,3,4}", "5", '"a"', "1/0"):
            add(Case(name, f"{fn}({arg},1)"))
    for fn, name in (("MODE", "mode"), (f"{_F}MODE.SNGL", "mode.sngl")):
        for args in (
            _NUM,
            _MIX,
            _ERR,
            _NONE,
            _TXT,
            _ASC,
            "1,2,2,3",
            "1,2,3",
            "1,1,2,2",
            "2,2,1,1",
            "{1,2,2}",
            "{1,2,3}",
            '"a",1,1',
            "TRUE,1,1",
            '"1",1',
            "1,,1",
            ",1,1",
            f"{_NUM},{_ASC}",
            "1/0,1,1",
            "1,1,1/0",
            "5",
            '"a"',
            "TRUE",
            '{1,"a",1}',
            "2.5,2.5,0.1,0.1",
            "$Z$3:$Z$4,$Z$3",
        ):
            add(Case(name, f"{fn}({args})"))


def _branch_rows(add: Callable[[Case], None]) -> None:
    f = f"{_F}IFS"
    for args in (
        "TRUE,1",
        "FALSE,1",
        "FALSE,1,TRUE,2",
        "TRUE,1,TRUE,2",
        '1>2,"a",1<2,"b"',
        "FALSE,1/0,TRUE,2",
        "TRUE,1/0,TRUE,2",
        "1/0,1,TRUE,2",
        "FALSE,1,1/0,2",
        '"TRUE",1',
        '"x",1',
        '"false",1,TRUE,2',
        "0,1,2,3",
        "$AH$1,1,TRUE,2",
        '"",1,TRUE,2',
        f"TRUE,{_NUM}",
        f"{_NUM}>2,1",
        "TRUE,$AH$1",
        'TRUE,""',
        "{TRUE,FALSE},1",
        "{FALSE,TRUE},1,TRUE,2",
        "FALSE,1,TRUE,$Z$1",
        "NA(),1",
        "ISNA(NA()),NA()",
    ):
        add(Case("ifs", f"{f}({args})"))
    f = f"{_F}SWITCH"
    for args in (
        '1,1,"a"',
        '2,1,"a"',
        '2,1,"a","d"',
        '2,1,"a",2,"b"',
        '"A","a",1',
        '1,"1",1',
        '"1",1,1',
        'TRUE,1,"x"',
        'TRUE,TRUE,"x"',
        '$AH$1,0,"z","n"',
        '$AH$1,"","e","n"',
        '$AH$1,$AH$2,"b","n"',
        '0,$AH$1,"b","n"',
        "1/0,1,2,3",
        "1,1/0,2,3",
        "1,2,1/0,1,4",
        "1,1,4,2,1/0",
        "1,2,3,1/0",
        "1,1,1/0",
        "NA(),NA(),1,2",
        f"$Z$2,{_NUM},1,2",
        f"{_NUM},1,2,3",
        '{1,2},1,"a","z"',
        '1,{1,2},"a","z"',
        "1,1,$Z$1",
        "1,2,3,$Z$1",
        '1.5,1.5,"y"',
        '"a*","apple",1,2',
        '"apple","a*",1,2',
    ):
        add(Case("switch", f"{f}({args})"))


def _text_rows(add: Callable[[Case], None]) -> None:
    tj, cc = f"{_F}TEXTJOIN", f"{_F}CONCAT"
    values = [
        '"a"',
        '"a","b"',
        "1.5",
        "1E+20",
        "0.1+0.2",
        "TRUE",
        "$AH$1",
        '"",""',
        "1/0",
        _TXT,
        _NUM,
        _MIX,
        _ERR,
        _NONE,
        "{1,2;3,4}",
        '"a",$AH$1,"b"',
        "$AI$1:$AK$2",
        '"a",,"b"',
        "1234567.891",
        "-0.5",
        "45720.5",
        "NA()",
    ]
    for v in values:
        add(Case("concat", f"{cc}({v})"))
        for ignore in ("TRUE", "FALSE"):
            add(Case("textjoin", f'{tj}(",",{ignore},{v})'))
    for delim in (
        '""',
        '" - "',
        "1",
        "TRUE",
        "$AH$1",
        "1/0",
        "$AL$1:$AL$2",
        '{",",";"}',
        "{1,2}",
        "$AL$1",
    ):
        add(Case("textjoin", f'{tj}({delim},TRUE,"a","b","c")'))
        add(Case("textjoin", f'{tj}({delim},FALSE,"a","","c","d")'))
    for ignore in ("1", "0", '"x"', '"TRUE"', "$AH$1", "1/0", "$AL$1", "{TRUE,FALSE}"):
        add(Case("textjoin", f'{tj}(",",{ignore},"a","","b")'))
    for n in (32767, 32768):
        add(Case("concat", f'LEN({cc}(REPT("a",{n - 1}),"b"))'))
        add(Case("textjoin", f'LEN({tj}("",TRUE,REPT("a",{n - 1}),"b"))'))
    add(Case("concat", f'{cc}(REPT("a",32767),REPT("a",32767))'))
    add(Case("textjoin", f'{tj}(",",TRUE,REPT("a",32767),"b")'))


def _lookup_rows(add: Callable[[Case], None]) -> None:
    xl, xm = f"{_F}XLOOKUP", f"{_F}XMATCH"
    keys: list[Input] = [
        "apple",
        "APPLE",
        "banana",
        "a*",
        "?pple",
        "zzz",
        "",
        None,
        "~*",
        1.0,
        True,
        NA,
    ]
    for k in keys:
        add(Case("xlookup", f"{xl}({{1}},{_TXT},{_RET})", (k,)))
        add(Case("xmatch", f"{xm}({{1}},{_TXT})", (k,)))
        add(Case("xlookup", f'{xl}({{1}},{_TXT},{_RET},"none")', (k,)))
        for mode in (2.0, -1.0, 1.0):
            add(Case("xlookup", f"{xl}({{1}},{_TXT},{_RET},,{mode:g})", (k,)))
            add(Case("xmatch", f"{xm}({{1}},{_TXT},{mode:g})", (k,)))
        for search in (-1.0, 2.0, -2.0):
            add(Case("xlookup", f"{xl}({{1}},{_TXT},{_RET},,0,{search:g})", (k,)))
            add(Case("xmatch", f"{xm}({{1}},{_TXT},0,{search:g})", (k,)))
    for k in (0.0, 1.0, 4.0, 5.0, 100.0, -1.0, 11.0, 12.0, "5", True, None):
        for mode in (0.0, -1.0, 1.0, 2.0):
            for search in (1.0, -1.0, 2.0, -2.0):
                add(Case("xlookup", f"{xl}({{1}},{_ASC},{_RET},,{mode:g},{search:g})", (k,)))
                add(Case("xmatch", f"{xm}({{1}},{_ASC},{mode:g},{search:g})", (k,)))
                add(Case("xmatch", f"{xm}({{1}},{_DESC},{mode:g},{search:g})", (k,)))
    for args in (
        f"3,{_ASC},{_RET},,3",
        f"3,{_ASC},{_RET},,0,0",
        f"3,{_ASC},{_RET},,0,3",
        f"3,{_ASC},$AD$1:$AD$5",
        f"3,{_ASC},$AD$1:$AE$1",
        f"99,{_ASC},{_RET},1/0",
        f"3,{_ASC},{_RET},1/0",
        f"1/0,{_ASC},{_RET}",
        f"3,{_ASC},{_RET2}",
        f"99,{_ASC},{_RET2}",
        '99,{0},{1},""',
        "2,$AI$1:$AK$1,$AI$2:$AK$2",
        '9,$AI$1:$AK$1,$AI$2:$AK$2,"n"',
        "2,$AI$1:$AK$1,$AI$1:$AK$2",
        "2,{1,2,3},{4,5,6}",
        "2,{1;2;3},{4;5;6}",
        "2,{1,2,3},{4;5;6}",
        '"blank return",$AC$8,$AD$8',
        f'3,{_ASC},{_RET},,"x"',
        f'3,{_ASC},{_RET},,0,"x"',
        f"3,{_ASC},{_RET},,0.5",
        f"3,{_ASC},{_RET},,1.9",
        f"3,{_ASC},{_RET},,TRUE",
        f"3,{_ASC},{_RET},,",
        f"3,{_ASC},{_RET},,,",
        f"99,{_ASC},{_RET},,,",
        "3,5,5",
        "5,5,6",
        '"a","a","b"',
        f"3,$AF$1:$AG$6,{_RET}",
        f'{_NUM},{_ASC},{_RET},"n"',
        f"$Z$1,{_ASC},{_RET}",
        f'$AH$1,$AH$1:$AH$5,{_RET},"n"',
    ):
        add(Case("xlookup", f"{xl}({args})"))
    for args in (
        f"3,{_ASC},3",
        f"3,{_ASC},0,0",
        f"3,{_ASC},0,3",
        "2,$AI$1:$AK$1",
        "2,{1,2,3}",
        "2,{1;2;3}",
        "3,$AF$1:$AG$6",
        "5,5",
        '"a","a"',
        f"{_NUM},{_ASC}",
        "1/0,{1,2}",
        f'3,{_ASC},"x"',
        f"3,{_ASC},0.5",
        f"3,{_ASC},1.9",
        f"3,{_ASC},,",
        f"3,{_ASC},,-1",
        f"$AH$1,{_NONE}",
        "1,$AA$1:$AA$8",
        "#N/A,$AB$1:$AB$4",
    ):
        add(Case("xmatch", f"{xm}({args})"))
    add(Case("xlookup", f"SUM({xl}(3,{_ASC},{_RET}):$AD$6)"))
    add(Case("xlookup", f"{xl}(3,{_ASC},{_RET})+1"))
    add(Case("xlookup", f"ROW({xl}(5,{_ASC},{_RET}))"))
    add(Case("xlookup", f"SUM({xl}(3,{_ASC},{_RET2}))"))
    add(Case("xlookup", f"INDEX({xl}(5,{_ASC},{_RET2}),1,2)"))
    add(Case("xlookup", f"COUNTA({xl}(3,{_ASC},{_RET2}))"))


def modern() -> list[Case]:
    cases: list[Case] = []
    _criteria_rows(cases.append)
    _order_rows(cases.append)
    _branch_rows(cases.append)
    _text_rows(cases.append)
    _lookup_rows(cases.append)
    # How text compares: every pair of these characters, then words around the ones that sort oddly.
    chars = list("~!_-'\"#$%&()*,./:;?@[\\]^`{|}+<=>09aAzZ ")
    for i, x in enumerate(chars):
        for y in chars[i + 1 :]:
            cases.append(Case("compare_text", "{1}<{2}", (x, y)))
    for x, y in (
        ("a-b", "ab"),
        ("a-b", "aa"),
        ("a-b", "ac"),
        ("a'b", "ab"),
        ("a'b", "aa"),
        ("a'b", "ac"),
        ("ab", "a b"),
        ("a b", "aa"),
        ("a_b", "ab"),
        ("a_b", "aa"),
        ("a~", "ab"),
        ("-a", "a"),
        ("-a", "b"),
        ("co-op", "coop"),
        ("coop", "co-op"),
        ("e", "é"),
        ("é", "f"),
        ("z", "é"),
        ("ae", "æ"),
        ("ß", "ss"),
        ("10", "9"),
        ("a10", "a9"),
        ("", " "),
        (" ", "!"),
    ):
        cases.append(Case("compare_text", "{1}<{2}", (x, y)))
        cases.append(Case("compare_text", "{1}={2}", (x, y)))
    return cases


_GUESSES: list[float] = [-0.99, -0.9, -0.5, -0.2, -0.1, -0.01, 0.0, 0.001, 0.01, 0.05,
                         0.1, 0.2, 0.3, 0.5, 1.0, 2.0, 5.0, 10.0, 100.0, 1000.0]  # fmt: skip
_FLOW_SHAPES: list[tuple[float, ...]] = [
    (-100.0, 110.0),
    (-100.0, 200.0),
    (-100.0, 50.0),
    (-100.0, 60.0, 60.0),
    (-1000.0, 100.0, 100.0, 100.0, 1100.0),
    (-1000.0, 300.0, 400.0, 500.0, 200.0, 100.0),
    (-100.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 10.0, 110.0),
    (-1.0, 2.5, -1.5),  # two roots, 0 and 0.5
    (-1000.0, 5000.0, -6000.0, 2000.0),  # several roots
    (-100.0, 230.0, -132.0),  # two roots, 0.1 and 0.2
    (1.0, 1.0, 1.0),  # no root
    (-1.0, -1.0, -1.0),  # no root
    (-1e6, 3e5, 3e5, 3e5, 3e5),
    (-1e-6, 3e-7, 3e-7, 3e-7, 3e-7),
    (-100.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 0.0, 200.0),
]
_RATE_SHAPES: list[tuple[float, float, float, float, float]] = [
    (12.0, -100.0, 1000.0, 0.0, 0.0),
    (12.0, -100.0, 1000.0, 0.0, 1.0),
    (360.0, -500.0, 100000.0, 0.0, 0.0),
    (10.0, 0.0, -100.0, 200.0, 0.0),
    (5.0, -100.0, 0.0, 600.0, 0.0),
    (2.0, -60.0, 100.0, 0.0, 0.0),
    (1.0, 0.0, -100.0, 110.0, 0.0),
    (24.0, -50.0, 1000.0, -200.0, 0.0),
    (12.0, 100.0, 1000.0, 0.0, 0.0),  # no root
    (0.5, -10.0, 100.0, 0.0, 0.0),
    (120.0, -1.0, 100.0, 0.0, 0.0),
    (3.0, -1e6, 2.5e6, 0.0, 0.0),
]
_XIRR_DATES = [39814.0 + 365.0 * k for k in range(5)]  # 2009 on: no leap day until 2012
_XIRR_SHAPES: list[tuple[tuple[float, ...], tuple[float, ...]]] = [
    ((-100.0, 110.0), (39814.0, 40179.0)),
    ((-100.0, 200.0), (39814.0, 40179.0)),
    ((-100.0, 50.0), (39814.0, 40179.0)),
    ((-100.0, 60.0, 60.0), (39814.0, 40179.0, 40544.0)),
    ((-1000.0, 300.0, 400.0, 500.0), (39814.0, 39900.0, 40100.0, 40400.0)),
    ((-1.0, 2.5, -1.5), (39814.0, 40179.0, 40544.0)),
    ((-100.0, 230.0, -132.0), (39814.0, 40179.0, 40544.0)),
    ((1.0, 1.0), (39814.0, 40179.0)),
    ((-100.0, 110.0), (39814.0, 39815.0)),
    ((-100.0, 110.0), (39814.0, 43000.0)),
]
# Flows with a double root at 0.1: Newton halves the error each step, so where a guess 2^k away
# turns into #NUM! shows the number of iterations and the stopping test.
_DOUBLE_ROOT = (-1.0, 2.2, -1.21)


def iteration() -> list[Case]:
    cases: list[Case] = []
    add = cases.append
    for flows in _FLOW_SHAPES:
        n = len(flows)
        for g in _GUESSES:
            add(Case("irr", f"IRR({{1}}:{{{n}}},{{{n + 1}}})", (*flows, g)))
    for nper, pmt, pv, fv, when in _RATE_SHAPES:
        for g in _GUESSES:
            add(Case("rate", "RATE({1},{2},{3},{4},{5},{6})", (nper, pmt, pv, fv, when, g)))
    for flows, dates in _XIRR_SHAPES:
        n = len(flows)
        f = f"XIRR({{1}}:{{{n}}},{{{n + 1}}}:{{{2 * n}}},{{{2 * n + 1}}})"
        for g in _GUESSES:
            add(Case("xirr", f, (*flows, *dates, g)))
    for k in range(-44, 5):
        for sign in (1.0, -1.0):
            g = 0.1 + sign * 2.0**k
            if g > -1:
                add(Case("irr double root", "IRR({1}:{3},{4})", (*_DOUBLE_ROOT, g)))
                add(Case("xirr double root", "XIRR({1}:{3},{4}:{6},{7})",
                         (*_DOUBLE_ROOT, *_XIRR_DATES[:3], g)))  # fmt: skip
                add(Case("rate double root", "RATE(2,2.2,-1,-1.21,0,{1})", (g,)))
    settle, maturity = 39814.0, 43466.0  # 2009-01-01 to 2019-01-01
    for frequency in (1.0, 2.0, 4.0):
        for basis in (0.0, 1.0, 3.0):
            for coupon in (0.0, 0.01, 0.05, 0.1, 0.5):
                for price in (10.0, 50.0, 90.0, 100.0, 110.0, 200.0, 1000.0):
                    add(Case("yield", "YIELD({1},{2},{3},{4},100,{5},{6})",
                             (settle, maturity, coupon, price, frequency, basis)))  # fmt: skip
    return cases


# Criteria and lookup keys that are blank, as a cell or as an empty text --------------------------

# T holds 0, 5, a blank, the empty text, text, 0 again, a logical and an error; U is what sums.
CRITERIA_TABLE: dict[str, Input] = {
    "T1": 0.0, "T2": 5.0, "T4": "", "T5": "a", "T6": 0.0, "T7": True, "T8": ErrorValue.NA,
    "U1": 1.0, "U2": 2.0, "U3": 4.0, "U4": 8.0, "U5": 16.0, "U6": 32.0, "U7": 64.0, "U8": 128.0,
    "X1": "", "X2": 0.0, "W1": "a",
    # AA and AB: keys and values, the value of key 1 blank; AC1:AD1 and AC2:AD2 the same across
    "AA1": 1.0, "AA2": 2.0, "AB2": 5.0, "AC1": 1.0, "AD1": 2.0, "AD2": 5.0,
    # AE: a number and the texts and forms that spell it; AF: 2**k beside each, so a sum names
    # the cells matched; AG1 the number 3, AG2 the text "3", AG3 the date 2026-01-01.
    **dict(zip((f"AE{k}" for k in range(1, 15)), (
        3.0, "3", " 3", "3.0", "03", "3E0", "3 ", "1/3/1900", True, "TRUE", 46023.0, "1/1/2026",
        "$3", "300%",
    ), strict=True)),
    **{f"AF{k}": float(2 ** (k - 1)) for k in range(1, 15)},
    "AG1": 3.0, "AG2": "3", "AG3": 46023.0,
}  # fmt: skip
"""The ``criteria`` suite's fixed cells."""

NUMBER_KEYS = (
    "3", "$AG$1", '"3"', "$AG$2", '">2"', '"=3"', '"<>3"', '"<4"', '">=3"', '"3.0"', "TRUE",
    '"TRUE"', '"1/1/2026"', "$AG$3", '">46000"',
)  # fmt: skip
"""Criteria a number meets, given as a number, a cell, a text and with an operator."""


def criteria() -> list[Case]:
    # Y1 is never written: a blank cell. X1 is the empty text, X2 is 0.
    range_t, range_u = "$T$1:$T$8", "$U$1:$U$8"
    keys = ["$Y$1", "$X$1", "$X$2", '""', '"="', '"<>"', "0", '"0"', '"=0"', "$W$1"]
    cases: list[Case] = []
    for key in keys:
        cases += [
            Case("countif", f"COUNTIF({range_t},{key})"),
            Case("sumif", f"SUMIF({range_t},{key},{range_u})"),
            Case("sumif_own", f"SUMIF($U$1:$U$8,{key})"),
            Case("averageif", f"AVERAGEIF({range_t},{key},{range_u})"),
            Case("countifs", f"COUNTIFS({range_t},{key})"),
            Case("sumifs", f"SUMIFS({range_u},{range_t},{key})"),
            Case("averageifs", f"AVERAGEIFS({range_u},{range_t},{key})"),
            Case("maxifs", f"_xlfn.MAXIFS({range_u},{range_t},{key})"),
            Case("minifs", f"_xlfn.MINIFS({range_u},{range_t},{key})"),
        ]
    cases += [
        Case("whole_column", "COUNTIF($T:$T,$Y$1)"),
        Case("all_blank", "COUNTIF($Z$1:$Z$9,$Y$1)"),
        Case("all_blank_sum", "SUMIF($Z$1:$Z$9,$Y$1,$U$1:$U$8)"),
        Case("second_criterion", 'COUNTIFS($T$1:$T$8,$Y$1,$U$1:$U$8,">0")'),
        Case("an_offset", "COUNTIF($T$1:$T$8,OFFSET($Y$1,0,0))"),
        Case("an_index", "COUNTIF($T$1:$T$8,INDEX($Y$1:$Y$2,1))"),
        Case("computed_blank", "COUNTIF($T$1:$T$8,IF(TRUE,$Y$1))"),
        Case("match_exact", "MATCH($Y$1,$T$1:$T$8,0)"),
        Case("match_sorted", "MATCH($Y$1,$T$1:$T$2,1)"),
        Case("vlookup", "VLOOKUP($Y$1,$T$1:$U$8,2,FALSE)"),
        Case("hlookup", "HLOOKUP($Y$1,$T$1:$U$1,1,FALSE)"),
        Case("xlookup", "_xlfn.XLOOKUP($Y$1,$T$1:$T$8,$U$1:$U$8)"),
        Case("xmatch", "_xlfn.XMATCH($Y$1,$T$1:$T$8)"),
    ]
    # What a lookup gives when it finds a blank cell.
    found = "VLOOKUP(1,$AA$1:$AB$2,2,FALSE)"
    cases += [
        Case("found_blank", found),
        Case("found_blank", f"ISBLANK({found})"),
        Case("found_blank", f"ISNUMBER({found})"),
        Case("found_blank", f"ISTEXT({found})"),
        Case("found_blank", f"ISLOGICAL({found})"),
        Case("found_blank", f"ISERROR({found})"),
        Case("found_blank", f"{found}+1"),
        Case("found_blank", f'{found}&""'),
        Case("found_blank", f"LEN({found})"),
        Case("found_blank", f'{found}=""'),
        Case("found_blank", f"{found}=0"),
        Case("found_blank", f"N({found})"),
        Case("found_blank", f'IF(ISBLANK({found}),"na",{found})'),
        Case("found_blank", "ISBLANK(HLOOKUP(1,$AC$1:$AD$2,2,FALSE))"),
        Case("found_blank", "ISBLANK(LOOKUP(1,$AA$1:$AA$2,$AB$1:$AB$2))"),
        Case("found_blank", "ISBLANK(_xlfn.XLOOKUP(1,$AA$1:$AA$2,$AB$1:$AB$2))"),
        Case("found_blank", "ISBLANK(INDEX($AB$1:$AB$2,1))"),
        Case("found_blank", "ISBLANK(CHOOSE(1,$AB$1))"),
        Case("found_blank", "ISBLANK(IF(TRUE,$AB$1))"),
        Case("found_blank", "ISBLANK(OFFSET($AB$1,0,0))"),
        Case("found_blank", "ISBLANK($AB$1)"),
        Case("found_blank", "ISBLANK($X$1)"),
        Case("found_blank", 'ISBLANK("")'),
        Case("found_blank", "ISBLANK(0)"),
        Case("found_blank", "ISBLANK(MATCH(1,$AA$1:$AA$2,0))"),
    ]
    # The range operator and intersection given errors, and a cell meeting itself.
    cases += [
        Case("range_error", "SUM(OFFSET($AB$2,NA(),0):$AB$2)"),
        Case("range_error", "SUM($AB$2:OFFSET($AB$2,NA(),0))"),
        Case("range_error", "SUM(OFFSET($AB$2,NA(),0):OFFSET($AB$2,1/0,0))"),
        Case("range_error", "SUM(OFFSET($AB$2,1/0,0):OFFSET($AB$2,NA(),0))"),
        Case("range_error", "ROWS(OFFSET($AB$2,NA(),0):$AB$2)"),
        Case("range_error", "COUNT(OFFSET($AB$2,NA(),0):$AB$2)"),
        Case("range_error", "SUM(INDEX($AA$1:$AA$2,3):$AA$2)"),
        Case("range_error", "CORREL(OFFSET($AA$1,NA(),0):$AA$2,$AA$1:$AA$2)"),
        Case("meets_itself", "$AA$2 $AA$2"),
        Case("meets_itself", "SUM($AA$2 $AA$2)"),
        Case("meets_itself", 'CONCATENATE("x",$AA$2 $AA$2)'),
        Case("meets_itself", 'CONCATENATE("x",$AA$1:$AB$2 $AA$2)'),
        Case("meets_itself", "$AA$1 $AA$2"),
        Case("meets_itself", "SUM($AA$1 $AA$2)"),
        Case("meets_itself", "SUM($AA$1:$AA$2 $AA$2:$AB$2)"),
        Case("meets_itself", "SUM($AA$1:$AA$2 $AB$1:$AB$2)"),
    ]
    # A criterion that is a number, or reads as one, against texts spelling the number: each cell
    # of AE alone, then the whole column by every function of the family (AF's sum names the set).
    for key in NUMBER_KEYS:
        cases += [Case("number_text", f"COUNTIF($AE${k},{key})") for k in range(1, 15)]
        cases += [
            Case("number_text_all", f"COUNTIF($AE$1:$AE$14,{key})"),
            Case("number_text_all", f"SUMIF($AE$1:$AE$14,{key},$AF$1:$AF$14)"),
            Case("number_text_all", f"AVERAGEIF($AE$1:$AE$14,{key},$AF$1:$AF$14)"),
            Case("number_text_all", f"COUNTIFS($AE$1:$AE$14,{key})"),
            Case("number_text_all", f"SUMIFS($AF$1:$AF$14,$AE$1:$AE$14,{key})"),
            Case("number_text_all", f"AVERAGEIFS($AF$1:$AF$14,$AE$1:$AE$14,{key})"),
            Case("number_text_all", f"_xlfn.MAXIFS($AF$1:$AF$14,$AE$1:$AE$14,{key})"),
            Case("number_text_all", f"_xlfn.MINIFS($AF$1:$AF$14,$AE$1:$AE$14,{key})"),
        ]
    return cases


# The absent built-ins, generated per family -----------------------------------------------------

_EDGES: tuple[Input, ...] = (
    0.0, 1.0, -1.0, 0.5, -0.5, 2.0, -2.0, 0.1, 3.7, -3.7, 10.0, 100.0, 1e-10, 1e-300, 1e6, 1e15,
    1e100,
    1e308, 0.7853981633974483, 1.5707963267948966, 3.141592653589793, 6.283185307179586,
    "3", "abc", "", None, True, False, NA,
)  # fmt: skip
_PAIRS: tuple[Input, ...] = (
    0.0,
    1.0,
    -1.0,
    0.5,
    2.0,
    -2.5,
    3.7,
    10.0,
    1e15,
    "2",
    "abc",
    None,
    True,
    NA,
)


def _file(name: str) -> str:
    """A function's name as a file holds it (capture ``prefixes``)."""
    return PREFIXES.get(name, "") + name


def _one(names: list[str], values: tuple[Input, ...] = _EDGES) -> list[Case]:
    return [Case(n.lower(), f"{_file(n)}({{1}})", (v,)) for n in names for v in values]


def _two(names: list[str], values: tuple[Input, ...] = _PAIRS) -> list[Case]:
    return [
        Case(n.lower(), f"{_file(n)}({{1}},{{2}})", (a, b))
        for n in names
        for a in values
        for b in values
    ]


def math_trig() -> list[Case]:
    names = "ACOS ACOSH ACOT ACOTH ASIN ASINH ATAN ATANH COS COSH COT COTH CSC CSCH SEC SECH SIN"
    names += " SINH TAN TANH DEGREES RADIANS SIGN TRUNC LOG LOG10 SQRTPI"
    cases = _one(names.split())
    cases += _two(["ATAN2", "LOG", "TRUNC"])
    cases += [
        Case("trunc_digits", "TRUNC({1},{2})", (x, d))
        for x in (1234.5678, -1234.5678, 0.1 + 0.2, 2.675, 1e15 + 0.5, 1e-5)
        for d in (-5.0, -2.0, -0.5, 0.0, 0.5, 1.0, 2.0, 3.7, 10.0, 15.0, 20.0, 400.0, -400.0)
    ]
    cases += [
        Case("exact", "EXACT({1},{2})", (a, b))
        for a in ("a", "A", "", " a", "1", 1.0, True, None, NA)
        for b in ("a", "A", "", "a ", "1", 1.0, True, None, NA)
    ]
    cases += [
        Case("time", "TIME({1},{2},{3})", (h, m, s))
        for h in (0.0, 1.0, 12.5, 23.0, 24.0, 25.0, -1.0, 32767.0, 32768.0, "3", None, True, NA)
        for m in (0.0, 30.0, 59.0, 60.0, -30.0, 1.9, 32768.0)
        for s in (0.0, 59.0, 90.0, -5.0, 0.5, 32768.0)
    ]
    return cases


def math_integers() -> list[Case]:
    multiples = (
        0.0,
        1.0,
        -1.0,
        0.5,
        -0.5,
        2.0,
        -2.0,
        0.1,
        -0.1,
        3.7,
        1e15,
        "2",
        "abc",
        None,
        True,
        NA,
    )
    numbers = (
        0.0,
        1.0,
        -1.0,
        2.5,
        -2.5,
        3.0,
        6.7,
        -6.7,
        0.1,
        0.3,
        1.5,
        1e15,
        "2",
        "abc",
        None,
        True,
        NA,
    )
    cases = [
        Case(n.lower(), f"{_file(n)}({{1}},{{2}})", (x, m))
        for n in ("CEILING", "FLOOR", "CEILING.PRECISE", "FLOOR.PRECISE", "ISO.CEILING", "MROUND")
        for x in numbers
        for m in multiples
    ]
    cases += _one(["CEILING.PRECISE", "FLOOR.PRECISE", "ISO.CEILING", "CEILING.MATH", "FLOOR.MATH"])
    cases += [
        Case(n.lower(), f"{_file(n)}({{1}},{{2}},{{3}})", (x, m, mode))
        for n in ("CEILING.MATH", "FLOOR.MATH")
        for x in (2.5, -2.5, 6.7, -6.7, 0.0)
        for m in (1.0, -1.0, 2.0, 0.0, 0.5, None)
        for mode in (0.0, 1.0, -1.0, 0.5, None, True, "abc")
    ]
    cases += _one(["EVEN", "ODD", "FACT", "FACTDOUBLE", "ARABIC"])
    cases += [Case("fact", "FACT({1})", (x,)) for x in (5.0, 5.9, 20.0, 21.0, 170.0, 171.0)]
    cases += [
        Case("factdouble", "FACTDOUBLE({1})", (x,)) for x in (5.0, 6.0, 6.9, 20.0, 300.0, 301.0)
    ]
    cases += _two(["QUOTIENT", "GCD", "LCM", "COMBIN", "COMBINA", "PERMUT", "PERMUTATIONA"])
    cases += [
        Case(n.lower(), f"{_file(n)}({{1}},{{2}})", (a, b))
        for n in ("COMBIN", "COMBINA", "PERMUT", "PERMUTATIONA", "GCD", "LCM", "QUOTIENT")
        for a, b in ((5.0, 2.0), (10.0, 3.0), (5.9, 2.9), (60.0, 30.0), (1030.0, 515.0),
                     (12.0, 18.0),
                     (2.0**53, 3.0), (1e10, 7.0))
    ]  # fmt: skip
    cases += [
        Case("multinomial", "MULTINOMIAL({1},{2},{3})", (a, b, c))
        for a in (1.0, 2.0, 2.9, 0.0, -1.0, "2", None, True, NA)
        for b in (3.0, 0.0)
        for c in (4.0, 200.0)
    ]
    cases += [
        Case("roman", "ROMAN({1},{2})", (x, form))
        for x in (
            0.0,
            1.0,
            4.0,
            49.0,
            99.0,
            499.0,
            999.0,
            1999.0,
            3999.0,
            4000.0,
            -1.0,
            2.9,
            "3",
            None,
            NA,
        )
        for form in (0.0, 1.0, 2.0, 3.0, 4.0, 5.0, True, False, None)
    ]
    cases += _one(["ROMAN"])
    cases += [
        Case("arabic", "_xlfn.ARABIC({1})", (x,))
        for x in (
            "I",
            "IV",
            "MCMXCIX",
            "mcmxcix",
            "  XI ",
            "-X",
            "IIII",
            "VX",
            "IC",
            "MMMM",
            "Z",
            "-",
            "",
        )
    ]
    cases += [
        Case("base", "_xlfn.BASE({1},{2},{3})", (x, r, n))
        for x in (0.0, 7.0, 255.0, 2.0**53 - 1, 2.0**53, -1.0, 7.9, "3", None, NA)
        for r in (2.0, 16.0, 36.0, 1.0, 37.0, 16.9)
        for n in (0.0, 5.0, 255.0, 256.0, -1.0)
    ]
    cases += [
        Case("decimal", "_xlfn.DECIMAL({1},{2})", (x, r))
        for x in ("0", "FF", "ff", " ff", "zz", "1E", "12", 12.0, "", "-1", "1.5", "G", None, NA)
        for r in (2.0, 16.0, 36.0, 1.0, 37.0, 16.9)
    ]
    cases += [
        Case("seriessum", "SERIESSUM({1},{2},{3},$AA$1:$AA$3)", (x, n, m))
        for x in (0.0, 1.0, 2.0, 0.5, "abc", None, NA)
        for n in (0.0, 1.0, 2.5)
        for m in (0.0, 1.0, -1.0)
    ]
    for name in ("SUMX2MY2", "SUMX2PY2", "SUMXMY2"):
        cases += [
            Case(name.lower(), f"{name}($AA$1:$AA$3,$AB$1:$AB$3)"),
            Case(name.lower(), f"{name}($AA$1:$AA$4,$AB$1:$AB$4)"),
            Case(name.lower(), f"{name}($AA$1:$AA$3,$AB$1:$AB$4)"),
            Case(name.lower(), f"{name}($AA$5:$AA$6,$AB$5:$AB$6)"),
            Case(name.lower(), f"{name}({{1,2}},{{3,4}})"),
        ]
    return cases


_CONTROL = FormulaInput('=CHAR(1)&"a"&CHAR(9)&"b"&CHAR(10)&CHAR(31)&"c"&CHAR(127)&CHAR(129)')
_TEXTS: tuple[Input, ...] = (
    "",
    " ",
    "abc",
    "ABC",
    "a b-c d'e",
    "hello WORLD 1st",
    "éa ßx ÀB",
    "x1y2z",
    "1",
    "1.5",
    "$1.50",
    "12%",
    "1,234.5",
    "1E3",
    "TRUE",
    "#N/A",
    "€",
    "😀x",
    _CONTROL,
    1.0,
    0.0,
    -2.5,
    1e15,
    True,
    False,
    None,
    NA,
)
_TEXT_TABLE: dict[str, Input] = {
    "AA1": "x",
    "AB1": 1.5,
    "AA2": None,
    "AB2": True,
    "AA3": NA,
    "AB3": 'a"b',
}
_UNICODE_POINTS: tuple[Input, ...] = (
    0.0, 1.0, 9.0, 10.0, 31.0, 32.0, 65.0, 127.0, 128.0, 160.0, 255.0, 256.0, 8364.0, 55295.0,
    55296.0, 57343.0, 57344.0, 65533.0, 65534.0, 65535.0, 65536.0, 128512.0, 1114111.0, 1114112.0,
    -1.0, 1.9, "65", "abc", True, None, NA,
)  # fmt: skip


def _optional(function: str, *fixed: str) -> list[str]:
    """A call with each optional argument dropped in turn, from the last."""
    return [f"{function}({','.join(fixed[:k])})" for k in range(1, len(fixed) + 1)]


def text_family() -> list[Case]:
    cases = _one(["PROPER", "CLEAN", "T", "UNICODE", "LENB"], _TEXTS)
    cases += _one(["UNICHAR"], _UNICODE_POINTS)
    cases += [Case("t", "T($AA$1:$AB$2)"), Case("t", "T($AB$1:$AB$2)"), Case("t", "T(1/0)")]
    # SEARCH, FINDB and SEARCHB: wildcards, escapes, starts.
    finds = ("a", "A", "?", "*", "~", "~*", "~?", "a*c", "b?", "", "zz", "é", 1.0, True, None, NA)
    withins = ("abcABC", "a*c?~", "", "éa1", 123.5, True, None, NA)
    starts = (1.0, 2.0, 3.9, 0.0, -1.0, 7.0, 100.0, "2", True, None, NA)
    for name in ("SEARCH", "SEARCHB", "FINDB"):
        cases += [
            Case(name.lower(), f"{name}({{1}},{{2}})", (f, w)) for f in finds for w in withins
        ]
        cases += [
            Case(name.lower(), f"{name}({{1}},{{2}},{{3}})", (f, w, st))
            for f in ("a", "?", "*", "", "zz")
            for w in withins[:4]
            for st in starts
        ]
    # SUBSTITUTE.
    for text in ("aaa", "a.b.a", "AaA", "", "abab", 123.0, True, None, NA):
        for old in ("a", "", "ab", "A", 1.0, NA):
            for new in ("x", "", "aa", 2.0):
                cases.append(Case("substitute", "SUBSTITUTE({1},{2},{3})", (text, old, new)))
    cases += [
        Case("substitute", "SUBSTITUTE({1},{2},{3},{4})", (text, old, "x", k))
        for text in ("aaa", "abab", "AaA", "", 1212.0)
        for old in ("a", "", "ab", 1.0)
        for k in (1.0, 2.0, 3.0, 4.0, 0.0, -1.0, 1.5, 0.5, "2", "x", True, None, NA)
    ]
    # NUMBERVALUE.
    numbers = (
        "2.500,27", "1,234.5", " 1 2 ", "", " ", "%", "1%", "1%%", "1.2.3", "1,2,3", "abc", "1E3",
        "1e-2", "-5", "+5", "(5)", "$5", "TRUE", "1 . 5", ",5", "5,", ".5", "5.", "3.5%", "1,5%",
        "1.000.000", "1E400", "--5", 5.0, -2.5, True, None, NA,
    )  # fmt: skip
    cases += [Case("numbervalue", "_xlfn.NUMBERVALUE({1})", (t,)) for t in numbers]
    cases += [
        Case("numbervalue", "_xlfn.NUMBERVALUE({1},{2},{3})", (t, d, g))
        for t in numbers
        for d, g in (
            (".", ","), (",", "."), (",", " "), (".", "."), (",", ","), ("", ","), (".", ""),
            ("ab", "cd"), (None, ","), (".", None), (1.0, 2.0), (True, ","), (NA, ","), (".", NA),
        )
    ]  # fmt: skip
    cases += [
        Case("numbervalue", "_xlfn.NUMBERVALUE({1},{2})", (t, d))
        for t in ("1,5", "1.5", "1,234.5")
        for d in (",", ".", "ab")
    ]
    # USDOLLAR.
    amounts = (
        0.0,
        1.0,
        -1.0,
        1234.567,
        -1234.567,
        0.005,
        0.015,
        1e15,
        1e300,
        "2",
        "abc",
        True,
        None,
        NA,
    )
    cases += [Case("usdollar", "USDOLLAR({1})", (x,)) for x in amounts]
    cases += [
        Case("usdollar", "USDOLLAR({1},{2})", (x, d))
        for x in amounts
        for d in (0.0, 2.0, -2.0, 2.9, 128.0, 129.0, -400.0, "1", True, None, NA)
    ]
    # VALUETOTEXT and ARRAYTOTEXT.
    values = ("abc", 'a"b', "", 1.0, 0.5, 1e15, 1e-7, 1 / 3, True, False, None, NA, "😀")
    formats = (0.0, 1.0, 2.0, -1.0, 0.9, 1.9, "1", True, None, NA)
    for name in ("VALUETOTEXT", "ARRAYTOTEXT"):
        cases += [Case(name.lower(), f"_xlfn.{name}({{1}})", (v,)) for v in values]
        cases += [
            Case(name.lower(), f"_xlfn.{name}({{1}},{{2}})", (v, f))
            for v in values
            for f in formats
        ]
        for arg in (
            "$AA$1:$AB$2", "$AA$1:$AB$3", "$AA$1:$AA$2", "$AB$1:$AB$3", '{1,"a";TRUE,#N/A}',
            "{1,2,3}", "{1;2;3}", "$AA$1", "$AA$2", "$AC$1:$AC$3",
        ):  # fmt: skip
            cases += [Case(name.lower(), f"_xlfn.{name}({arg})")]
            cases += [Case(name.lower(), f"_xlfn.{name}({arg},{f})") for f in (0, 1, 2)]
    # TEXTBEFORE and TEXTAFTER.
    for name in ("TEXTBEFORE", "TEXTAFTER"):
        call = f"_xlfn.{name}"
        for t in ("a,b,c", "A-b-A", "abc", "", ",a,", "a,,b", 5.5, True, None, NA):
            for d in (",", "-", "a", "", "zz", 5.0, None, NA):
                cases.append(Case(name.lower(), f"{call}({{1}},{{2}})", (t, d)))
        for t in ("a,b,c", "A-b-A", "abc", "", ",a,", "a,,b"):
            for d in (",", "a", "", "zz"):
                for k in (
                    1.0,
                    2.0,
                    3.0,
                    4.0,
                    -1.0,
                    -2.0,
                    -3.0,
                    -4.0,
                    0.0,
                    1.5,
                    -1.5,
                    "2",
                    True,
                    None,
                    NA,
                ):
                    cases.append(Case(name.lower(), f"{call}({{1}},{{2}},{{3}})", (t, d, k)))
                for mode in (0.0, 1.0, 2.0, -1.0, 0.5, "1", True, None, NA):
                    cases.append(Case(name.lower(), f"{call}({{1}},{{2}},1,{{3}})", (t, d, mode)))
                    cases.append(Case(name.lower(), f"{call}({{1}},{{2}},-1,{{3}})", (t, d, mode)))
                for end in (0.0, 1.0, 2.0, -1.0, 0.5, "1", True, None, NA):
                    for k in (1, 2, -1, -2, 5, -5):
                        cases.append(
                            Case(name.lower(), f"{call}({{1}},{{2}},{k},0,{{3}})", (t, d, end))
                        )
                for nf in ("none", "", 0.0, True, NA):
                    cases.append(Case(name.lower(), f"{call}({{1}},{{2}},1,0,0,{{3}})", (t, d, nf)))
                    cases.append(Case(name.lower(), f"{call}({{1}},{{2}},9,0,1,{{3}})", (t, d, nf)))
        cases += [
            Case(name.lower(), f'{call}("a-b,c",{{",","-"}})'),
            Case(name.lower(), f'{call}("a-b,c",{{",","-"}},2)'),
            Case(name.lower(), f'{call}("a-b,c",{{",","-"}},-1)'),
            Case(name.lower(), f'{call}("aXbxc","x",1,1)'),
            Case(name.lower(), f'{call}("aXbxc","x",-1,1)'),
            Case(name.lower(), f'{call}("aXbxc","x",2,0)'),
            Case(name.lower(), f'{call}("a",$AA$1:$AA$2)'),
            Case(name.lower(), f'{call}("axb",$AA$1:$AA$2)'),
        ]
    # The byte functions, on a language setting without double-byte text.
    byte_texts = ("abc", "é€", "😀x", "", 1.5, True, None, NA)
    counts = (0.0, 1.0, 2.0, 100.0, -1.0, 1.5, "1", True, None, NA)
    for name in ("LEFTB", "RIGHTB"):
        cases += [Case(name.lower(), f"{name}({{1}})", (t,)) for t in byte_texts]
        cases += [
            Case(name.lower(), f"{name}({{1}},{{2}})", (t, n)) for t in byte_texts for n in counts
        ]
    cases += [
        Case("midb", "MIDB({1},{2},{3})", (t, st, n))
        for t in byte_texts
        for st in (0.0, 1.0, 2.0, 5.0, 1.5, True, None, NA)
        for n in (0.0, 1.0, 2.0, -1.0, 100.0, None, NA)
    ]
    cases += [
        Case("replaceb", "REPLACEB({1},{2},{3},{4})", (t, st, n, new))
        for t in byte_texts
        for st in (0.0, 1.0, 2.0, 5.0, 1.5, None, NA)
        for n in (0.0, 1.0, 2.0, -1.0, 100.0, None)
        for new in ("X", "", 1.0, NA)
    ]
    # Noncharacters, and how the older functions count a character outside the first plane.
    cases += _one(["UNICHAR"], (64976.0, 65007.0, 131070.0, 131071.0, 1048574.0, 1048576.0))
    astral = ("😀", "😀x", "x😀", "a😀b😀c", "😀😀")
    cases += _one(["LEN", "UPPER", "LOWER", "TRIM", "CODE"], astral)
    for t in astral:
        for n in (0.0, 1.0, 2.0, 3.0, 4.0):
            cases.append(Case("astral_left", "LEFT({1},{2})", (t, n)))
            cases.append(Case("astral_right", "RIGHT({1},{2})", (t, n)))
            for st in (1.0, 2.0, 3.0, 4.0):
                cases.append(Case("astral_mid", "MID({1},{2},{3})", (t, st, n)))
                cases.append(Case("astral_replace", 'REPLACE({1},{2},{3},"Z")', (t, st, n)))
        for f in ("😀", "x", "b", "c"):
            cases.append(Case("astral_find", "FIND({1},{2})", (f, t)))
            cases.append(Case("astral_search", "SEARCH({1},{2})", (f, t)))
            cases.append(Case("astral_find", "FIND({1},{2},2)", (f, t)))
            cases.append(Case("astral_search", "SEARCH({1},{2},2)", (f, t)))
    cases += [Case("astral_search", 'SEARCH("?x",{1})', (t,)) for t in astral]
    cases += [Case("astral_search", 'SEARCH("x?",{1})', (t,)) for t in astral]
    cases += [Case("astral_rept", "LEN(REPT({1},3))", (t,)) for t in astral]
    huge = (1e15, 1e20, 1e50, 1e100, 1e120, 1e125, 1e126, 1e127, 1e128, 1e150, 1e200, 1e250, 1e299)
    for name in ("USDOLLAR", "DOLLAR"):
        cases += [Case("huge_" + name.lower(), f"LEN({name}({{1}}))", (x,)) for x in huge]
        cases += [Case("huge_" + name.lower(), f"LEN({name}({{1}},0))", (x,)) for x in huge]
    cases += [
        Case("right_past", "RIGHT({1},{2})", (t, n))
        for t in ("ab", "abc", "a", "")
        for n in (1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0)
    ]
    # Results at the limit of a text, 32,767.
    for over in (32766, 32767, 32768):
        cases += [
            Case("limit_substitute", f'LEN(SUBSTITUTE(REPT("ab",{over // 2}),"a","x"))'),
            Case("limit_substitute", f'LEN(SUBSTITUTE("a","a",REPT("b",{over})))'),
            Case("limit_substitute", f'LEN(SUBSTITUTE(REPT("a",100),"a",REPT("b",{over // 100})))'),
            Case(
                "limit_substitute",
                f'LEN(SUBSTITUTE(REPT("a",100),"a",REPT("b",{over // 100 + 1})))',
            ),
            Case(
                "limit_substitute",
                f'LEN(SUBSTITUTE(REPT("a",100),"a",REPT("b",{over // 100 + 1}),1))',
            ),
            Case("limit_valuetotext", f'LEN(_xlfn.VALUETOTEXT(REPT("a",{over - 2}),1))'),
            Case("limit_valuetotext", f'LEN(_xlfn.VALUETOTEXT(REPT("a",{over}),1))'),
            Case("limit_arraytotext", f'LEN(_xlfn.ARRAYTOTEXT(REPT("a",{over - 2}),1))'),
            Case("limit_arraytotext", f'LEN(_xlfn.ARRAYTOTEXT({{1,2}}&REPT("a",{over // 2}),0))'),
            Case(
                "limit_arraytotext", f'LEN(_xlfn.ARRAYTOTEXT({{1,2}}&REPT("a",{over // 2 - 2}),0))'
            ),
            Case(
                "limit_arraytotext", f'LEN(_xlfn.ARRAYTOTEXT({{1,2}}&REPT("a",{over // 2 - 2}),1))'
            ),
            Case("limit_replace", f'LEN(REPLACE(REPT("a",{over}),1,1,"b"))'),
            Case("limit_replace", f'LEN(REPLACE(REPT("a",32767),1,1,REPT("b",{over - 32766})))'),
        ]
    cases += [
        Case("numbervalue_more", "_xlfn.NUMBERVALUE({1})", (t,))
        for t in (
            "1/2",
            "1/2/2021",
            "12:30",
            "5%%%",
            "%5",
            "1e5%",
            "$1,000",
            "($1,000.50)",
            "-$5",
            "€5",
        )
    ]
    # Characters outside the first plane where position or length matters beyond LEN, MID,
    # REPLACE, FIND, SEARCH and REPT: instances, splits, the text limit and wildcards.
    for t in astral:
        for k in (1.0, 2.0, 3.0):
            cases.append(Case("astral_substitute", 'SUBSTITUTE({1},"😀","Z",{2})', (t, k)))
        cases.append(Case("astral_substitute", 'LEN(SUBSTITUTE({1},"😀","yy"))', (t,)))
        for k in (1.0, 2.0, -1.0):
            cases.append(Case("astral_textbefore", '_xlfn.TEXTBEFORE({1},"😀",{2})', (t, k)))
            cases.append(Case("astral_textafter", '_xlfn.TEXTAFTER({1},"😀",{2})', (t, k)))
        cases.append(Case("astral_textbefore", '_xlfn.TEXTBEFORE({1},"b")', (t,)))
        cases.append(Case("astral_textafter", '_xlfn.TEXTAFTER({1},"x")', (t,)))
        cases.append(Case("astral_textsplit", 'COLUMNS(_xlfn.TEXTSPLIT({1},"😀"))', (t,)))
        cases.append(Case("astral_textsplit", 'INDEX(_xlfn.TEXTSPLIT({1},"😀"),1,1)', (t,)))
        cases.append(Case("astral_textsplit", 'LEN(INDEX(_xlfn.TEXTSPLIT({1},"b"),1,1))', (t,)))
        for pattern in ("?", "??", "?x", "x?", "*😀*", "~?"):
            cases.append(Case("astral_wildcard", f'COUNTIF({{1}},"{pattern}")', (t,)))
            cases.append(Case("astral_wildcard", f'ISNUMBER(MATCH("{pattern}",{{1}},0))', (t,)))
    for n in (16383, 16384, 32767, 32768):
        cases.append(Case("astral_limit", f'LEN(REPT("😀",{n}))'))
        cases.append(Case("astral_limit", f'LEN(SUBSTITUTE(REPT("a",{n}),"a","😀"))'))
        cases.append(Case("astral_limit", f'LEN(REPT("😀",{n})&"x")'))
        cases.append(Case("astral_limit", f'LEN(REPLACE(REPT("😀",{n}),1,1,"ab"))'))
    return cases


_DATE_VALUES: tuple[Input, ...] = (
    0.0, 1.0, 59.0, 60.0, 61.0, 366.0, 367.0, 1.5, -1.0, 36526.0, 36527.25, 38353.0, 39448.0,
    42370.0,
    42736.0, 43101.0, 43466.0, 43831.0, 44197.0, 45292.0, 45657.0, 2958465.0, 2958466.0,
    "2024-01-31", "1/1/2021", "abc", "", True, None, NA,
)  # fmt: skip
_DATEDIF_DATES: tuple[Input, ...] = (
    1.0, 59.0, 60.0, 61.0, 366.0, 36526.0, 36585.0, 36586.0, 36616.0, 36617.0, 36950.0, 36981.0,
    37011.0, 45350.0, 45351.0, 45382.0, 2958465.0, 0.0, -1.0, 36526.75, "1/31/2001", True, None, NA,
)  # fmt: skip


def dates_family() -> list[Case]:
    cases = [
        Case("days", "_xlfn.DAYS({1},{2})", (a, b))
        for a in _DATE_VALUES
        for b in (
            0.0,
            1.0,
            1.5,
            60.0,
            36526.0,
            2958465.0,
            2958466.0,
            -1.0,
            "1/1/2021",
            "abc",
            True,
            None,
            NA,
        )
    ]
    cases += _one(["ISOWEEKNUM"], _DATE_VALUES)
    cases += [Case("isoweeknum", "_xlfn.ISOWEEKNUM({1})", (float(d),)) for d in range(42368, 42378)]
    cases += [Case("weeknum", "WEEKNUM({1})", (d,)) for d in _DATE_VALUES]
    cases += [
        Case("weeknum", "WEEKNUM({1},{2})", (d, kind))
        for d in (*_DATE_VALUES, *(float(n) for n in range(42368, 42378)))
        for kind in (
            1.0, 2.0, 3.0, 10.0, 11.0, 12.0, 13.0, 14.0, 15.0, 16.0, 17.0, 18.0, 21.0, 22.0, 0.0,
            -1.0,
            1.5, 11.9, "2", "abc", True, None, NA,
        )
    ]  # fmt: skip
    units = ("Y", "M", "D", "MD", "YM", "YD", "y", "md", "", "X", 1.0, True, None, NA)
    cases += [
        Case("datedif", "DATEDIF({1},{2},{3})", (a, b, u))
        for a in _DATEDIF_DATES
        for b in _DATEDIF_DATES
        for u in units
        if u in ("Y", "M", "D", "MD", "YM", "YD") or a == 36526.0
    ]
    return cases


_INFO_TABLE: dict[str, Input] = {
    "AA1": 1.0,
    "AA2": "text",
    "AA3": FormulaInput("=1+1"),
    "AA4": None,
    "AA5": True,
    "AA6": NA,
    "AA7": FormulaInput('=TRIM("made")'),
    "AA8": FormulaInput("=NA()"),
    "AA9": FormulaInput('=IF(TRUE,"a","b")&" ""q"""'),
    "AB1": FormulaInput("={1,2;3,4}"),
    "AC1": FormulaInput("=SUM($AA$1:$AA$1)"),
    "AD1": FormulaInput("=_xlfn.ANCHORARRAY(AC1)"),
}
_ERRORS: tuple[Input, ...] = tuple(
    FormulaInput(f"={f}") for f in ("1/0", "NA()", '"a"+1', "SQRT(-1)", "#NULL!", "#REF!", "#NAME?")
)
_KINDS: tuple[Input, ...] = (
    0.0,
    1.0,
    2.0,
    3.0,
    -1.0,
    -2.0,
    2.5,
    3.5,
    4.9,
    1e15,
    1e300,
    "2",
    "3",
    "abc",
    "",
    True,
    False,
    None,
    NA,
    *_ERRORS,
)


# Excel refuses a file holding one of these functions over an argument that is no reference (-50).
_REFERENCE_ONLY = frozenset({"ISFORMULA", "FORMULATEXT", "AREAS"})
_REFUSED_ARGUMENTS = frozenset(
    {"1", '"a"', '"cases"', '"nosuch"', "TRUE", "1/0", "{1,2}", "NA()", "SUM($AA$1)", "#N/A"}
)


def info_family() -> list[Case]:
    cases = [Case("xor", "_xlfn.XOR({1})", (v,)) for v in _KINDS]
    cases += [
        Case("xor", "_xlfn.XOR({1},{2})", (a, b))
        for a in (True, False, 1.0, 0.0, "TRUE", "abc", "", None, NA)
        for b in (True, False, 1.0, 0.0, "TRUE", "abc", "", None, NA)
    ]
    cases += [
        Case("xor", f"_xlfn.XOR({arg})")
        for arg in (
            "$AA$1:$AA$2", "$AA$2:$AA$2", "$AA$4:$AA$5", "$AA$1:$AA$6", "{TRUE,TRUE,TRUE}",
            "{TRUE,FALSE,0,1}",
            '{"a",TRUE}', "$AA$4", "$AA$1,$AA$5", "TRUE,TRUE,TRUE", '"TRUE"', '"abc",TRUE',
        )
    ]  # fmt: skip
    cases += _one(["ISEVEN", "ISODD", "ISNONTEXT", "TYPE", "ERROR.TYPE"], _KINDS)
    for name in (
        "ISEVEN",
        "ISODD",
        "ISNONTEXT",
        "ISREF",
        "TYPE",
        "ERROR.TYPE",
        "ISFORMULA",
        "FORMULATEXT",
    ):
        call = _file(name)
        for arg in (
            "$AA$1", "$AA$2", "$AA$3", "$AA$4", "$AA$5", "$AA$6", "$AA$7", "$AA$8", "$AA$9",
            "$AB$1",
            "$AA$1:$AA$2", "$AA$3:$AA$4", "$AA$4:$AA$5", "$AA$6:$AA$8", "OFFSET($AA$1,2,0)",
            'INDIRECT("AA3")', "1", '"a"', "TRUE", "1/0", "{1,2}", "NA()", "($AA$1,$AA$2)",
            "$AA$1 $AA$2", "$AA$1:$AA$2 $AA$2", "INDEX($AA$1:$AA$3,3)", "IF(TRUE,$AA$3)",
            "NOSUCHNAME",
            'SUM($AA$1)', "#REF!", "#N/A",
        ):  # fmt: skip
            if name in _REFERENCE_ONLY and arg in _REFUSED_ARGUMENTS:
                continue
            cases.append(Case(name.lower(), f"{call}({arg})"))
    for name in ("SHEET", "SHEETS", "AREAS"):
        call = _file(name)
        for arg in (
            "$AA$1", "$AA$1:$AA$3", "($AA$1,$AB$1)", "($AA$1,$AB$1,$AC$1)", "$AA$1 $AA$1",
            "$AA$1 $AB$1",
            "OFFSET($AA$1,1,0)", 'INDIRECT("AA3")', "1", '"cases"', '"nosuch"', '"a"', "TRUE",
            "1/0", "{1,2}",
            "NOSUCHNAME", "#REF!", "IF(TRUE,$AA$1)", "INDEX($AA$1:$AA$3,2)", "cases!$AA$1",
            "'cases'!A:A",
        ):  # fmt: skip
            if name in _REFERENCE_ONLY and arg in _REFUSED_ARGUMENTS:
                continue
            cases.append(Case(name.lower(), f"{call}({arg})"))
    cases += [Case("sheet", "_xlfn.SHEET()"), Case("sheets", "_xlfn.SHEETS()")]
    # HYPERLINK computes its friendly name, with fixed local text: nothing is followed.
    for link in ("#cases!A1", "local.xlsx", "", 5.0, True, None, NA):
        cases.append(Case("hyperlink", "HYPERLINK({1})", (link,)))
        for name in ("shown", "", 5.0, 0.5, True, None, NA):
            cases.append(Case("hyperlink", "HYPERLINK({1},{2})", (link, name)))
    cases += [
        Case("hyperlink", "HYPERLINK($AA$1:$AA$2)"),
        Case("hyperlink", 'HYPERLINK("#cases!A1",$AA$1:$AA$2)'),
        Case("hyperlink", 'HYPERLINK("#cases!A1",1)+1'),
        Case("hyperlink", 'LEN(HYPERLINK("#cases!A1","abc"))'),
    ]
    return cases


_DATABASES = ("DSUM", "DAVERAGE", "DCOUNT", "DMAX", "DMIN")
_DATABASES_NEW = ("DCOUNTA", "DGET", "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP")
_DB_EXTRA: dict[str, Input] = {
    "FA1": "Key", "FB1": "Num", "FC1": "Mix",
    "FA2": "a", "FB2": 2.0, "FC2": 1.0,
    "FA3": "b", "FB3": 4.0, "FC3": "text",
    "FA4": "c", "FB4": 8.0, "FC4": True,
    "FA6": "d", "FB6": -1.5, "FC6": NA,
    "FA7": "e", "FC7": FormulaInput("=TRIM(\"\")"),
    "FD1": "Key", "FD2": "a",
    "FE1": "Key", "FE2": "<>a",
    "FF1": "Num", "FF2": ">100",
    "FG1": "Key",
    "FH1": "Num", "FH2": ">0",
    "FI1": "Key", "FJ1": "Num", "FI3": "a", "FJ2": ">3",
    "FK1": "Mix", "FK2": "text",
}  # fmt: skip


def database_family() -> list[Case]:
    cases = []
    fields = [
        '"Score"',
        "4",
        '"Days"',
        '"score"',
        "0",
        "5",
        '"Nope"',
        "DS1",
        "2.9",
        "TRUE",
        '"Part"',
    ]
    for fn in _DATABASES_NEW:
        for crit in CRITERIA_RANGES:
            cases.append(Case(fn.lower(), f'{fn}(DP1:DS7,"Score",{crit})'))
            cases.append(Case(fn.lower(), f'{fn}(DP1:DS7,"Part",{crit})'))
        cases += [Case(fn.lower(), f"{fn}(DP1:DS7,{field},DY1:DY3)") for field in fields]
        cases += [
            Case(fn.lower(), f'{fn}(DP1:DS7,"Part",DU1:DU2)'),
            Case(fn.lower(), f'{fn}(DP1:DS1,"Score",DU1:DU2)'),
            Case(fn.lower(), f'{fn}(DP1:DS7,"Score",DU1)'),
            Case(fn.lower(), f'{fn}(DP2:DS7,"Score",DU1:DU2)'),
            Case(fn.lower(), f"{fn}(DP1:DS7,,DY1:DY3)"),
        ]
    # A table with a blank row and every kind of value; criteria that match blanks; whole columns.
    for fn in (*_DATABASES, *_DATABASES_NEW):
        for field in ('"Num"', '"Mix"', '"Key"', "2", "3", ""):
            for crit in (
                "FD1:FD2",
                "FE1:FE2",
                "FF1:FF2",
                "FG1:FG2",
                "FH1:FH2",
                "FI1:FJ3",
                "FK1:FK2",
            ):
                cases.append(Case(fn.lower(), f"{fn}(FA1:FC7,{field},{crit})"))
                cases.append(Case(fn.lower(), f"{fn}(FA:FC,{field},{crit})"))
            cases.append(Case(fn.lower(), f"{fn}(FA:FC,{field},FD:FD)"))
            cases.append(Case(fn.lower(), f"{fn}(FA:FC,{field},FG:FG)"))
            cases.append(Case(fn.lower(), f"{fn}(FA1:FC1048576,{field},FE:FE)"))
    path = Path(__file__).resolve().parents[1] / "tests/captures/database_refused.tsv"
    lines = path.read_text(encoding="utf-8").split("\n")
    refused = {line for line in lines if line and not line.startswith("# ")}
    errors = [case for case in database_errors_all() if case.formula not in refused]
    return cases + errors + _database_number_text() + _database_computed()


_DB_NUMBER_TEXT: dict[str, Input] = {
    # GA1:GB14: field K holds 3 and the texts that spell it, V 2**k beside each (a DSUM names
    # the set matched); GD to GN: one criteria range each under K; GO to GS: computed criteria,
    # a formula under a name the database lacks, written for the first record (row 2).
    "GA1": "K", "GB1": "V",
    **dict(zip((f"GA{k}" for k in range(2, 15)), (
        3.0, "3", " 3", "3.0", "03", "3E0", "$3", "300%", "1/3/1900", True, "TRUE", 46023.0,
        "1/1/2026",
    ), strict=True)),
    **{f"GB{k}": float(2 ** (k - 2)) for k in range(2, 15)},
    **{f"{c}1": "K" for c in ("GD", "GE", "GF", "GG", "GH", "GI", "GJ", "GK", "GL", "GM", "GN")},
    "GD2": 3.0, "GE2": "3", "GF2": "=3", "GG2": "<>3", "GH2": ">2", "GI2": "3.0", "GJ2": True,
    "GK2": "1/1/2026", "GL2": 46023.0, "GM2": "=3.0", "GN2": " 3",
    **{f"{c}1": "Calc" for c in ("GO", "GP", "GQ", "GR", "GS")},
    "GO2": FormulaInput("=GA2>2"), "GP2": FormulaInput("=ISTEXT(GA2)"),
    "GQ2": FormulaInput("=GA2=3"), "GR2": FormulaInput('=$GB$1="V"'),
    "GS2": FormulaInput("=GB2>100"),
}  # fmt: skip
"""Cells of ``database_family``'s last cases: number criteria against texts, and computed ones."""


def _database_number_text() -> list[Case]:
    columns = ("GD", "GE", "GF", "GG", "GH", "GI", "GJ", "GK", "GL", "GM", "GN")
    columns += ("GO", "GP", "GQ", "GR", "GS")
    functions = (
        ("DSUM", "V"), ("DCOUNT", "V"), ("DCOUNTA", "K"), ("DMAX", "V"), ("DMIN", "V"),
        ("DAVERAGE", "V"), ("DGET", "V"),
    )  # fmt: skip
    return [
        Case(f"{fn.lower()}_number_text", f'{fn}($GA$1:$GB$14,"{field}",{c}1:{c}2)')
        for c in columns
        for fn, field in functions
    ]


_DB_COMPUTED_FORMULAS = (
    # reading outside the database and criteria ranges
    "=GB2>$HB$1",
    "=HA2>5",
    "=HA3>5",
    "=GB2>AVERAGE($HA$2:$HA$14)",
    "=SUM(HA2:HA3)>10",
    '=HA1="x"',
    "=ISBLANK(HA2)",
    "=GB2<HC2",
    "=ROW()>4",
    "=ROW(GA2)>4",
    "=OFFSET(GB2,0,0)>4",
    '=INDIRECT("GB"&ROW())>4',
    # giving something other than a logical
    "=GB2",
    "=GB2-4",
    "=GA2",
    '="TRUE"',
    "=1/(GB2-4)",
    "=1/(GB2-1)",
    '=IF(GB2>100,TRUE,"")',
    "=NA()",
    "={TRUE,FALSE}",
    '=""',
    "=HD2",
    "=IF(GB2>4,GA2,FALSE)",
)
"""Computed criteria, each under ``Calc`` in a column from HF, written for the first record."""
_DB_COMPUTED_COLUMNS = (
    "HF",
    "HG",
    "HH",
    "HI",
    "HJ",
    "HK",
    "HL",
    "HM",
    "HN",
    "HO",
    "HP",
    "HQ",
    "HR",
    "HS",
    "HT",
    "HU",
    "HV",
    "HW",
    "HX",
    "HY",
    "HZ",
    "IA",
    "IB",
    "IC",
)  # HF to IC
_DB_COMPUTED: dict[str, Input] = {
    # HA2:HA15 beside the database GA1:GB14 (HA15 one row past it), HB1 a bound, HC2:HC15
    # formulas (ROW()*100); HD stays blank.
    "HA1": "x",
    **{f"HA{k}": v for k, v in zip(range(2, 16), (
        1.0, 7.0, "x", 9.0, None, 3.0, 6.0, True, 10.0, "x", 2.0, 8.0, 4.0, 11.0,
    ), strict=True) if v is not None},
    "HB1": 5.0,
    **{f"HC{k}": FormulaInput("=ROW()*100") for k in range(2, 16)},
    **{f"{c}1": "Calc" for c in _DB_COMPUTED_COLUMNS},
    **{f"{c}2": FormulaInput(f) for c, f in zip(_DB_COMPUTED_COLUMNS, _DB_COMPUTED_FORMULAS,
                                                 strict=True)},
    # a computed criterion beside a plain one, in both orders, and in a second criteria row
    "IF1": "V", "IF2": ">4", "IG1": "Calc", "IG2": FormulaInput("=1/(GB2-4)"),
    "IH1": "Calc", "IH2": FormulaInput("=1/(GB2-4)"), "II1": "V", "II2": ">4",
    "IJ1": "Calc", "IJ2": FormulaInput("=GB2>100"), "IJ3": FormulaInput("=1/(GB2-4)"),
}  # fmt: skip
"""Cells of ``database_family``'s computed criteria that read outside the database and criteria
ranges or give no logical."""


_DB_BOUND_FORMULAS = (
    # how a reference is bound for each record: the header row, past the last record, mixed
    # references, inside the criteria range, a reference written for a later record
    '=GA1="K"', "=GB3>4", "=SUM(GB2:GB3)>4", "=$GB2>4", "=GB$2>1", "=$HA2>5", "=HA$3>5",
    "=GB5<100", "=GB2>HB$1", "=ROW()=2", "=COLUMN()>0",
    # more results that are not logicals
    '="true"', '=" TRUE"', '="1"', "=GB2/10000", "=-GB2", '=IF(GB2>4,"FALSE","TRUE")',
)  # fmt: skip
_DB_BOUND_COLUMNS = (
    "IK", "IL", "IM", "IN", "IO", "IP", "IQ", "IR", "IS", "IT", "IU", "IV", "IW", "IX", "IY",
    "IZ", "JA",
)  # fmt: skip
_DB_COMPUTED.update({
    **{f"{c}1": "Calc" for c in _DB_BOUND_COLUMNS},
    **{f"{c}2": FormulaInput(f) for c, f in zip(_DB_BOUND_COLUMNS, _DB_BOUND_FORMULAS,
                                                 strict=True)},
    # a reference into the criteria range's own header row
    "JC1": "Calc", "JC2": FormulaInput("=GB2>LEN(JD1)"), "JD1": "K", "JD2": "<>zzz",
})  # fmt: skip


_DB_SHEET_FORMULAS = (
    # another sheet's cells, rows part absolute, a range starting in the header row; whether a
    # relative reference to another sheet moves with the record
    "=GB2>S1!$A$1", "=GB2>S1!A2", "=SUM(GB$2:GB2)>2", "=SUM(GA1:GB2)>0", "=COUNTA(GA$1:GA2)>1",
    "=GB2>S1!B2", '=S1!C2="x"',
)  # fmt: skip
_DB_SHEET_COLUMNS = ("JF", "JG", "JH", "JI", "JJ", "JK", "JL")
_DB_COMPUTED.update({
    "S1!A1": 5.0,
    **{f"S1!A{k}": 0.0 for k in range(2, 15)},
    "S1!B2": 100.0,
    **{f"S1!B{k}": 0.0 for k in range(3, 15)},
    "S1!C5": "x",
    **{f"{c}1": "Calc" for c in _DB_SHEET_COLUMNS},
    **{f"{c}2": FormulaInput(f) for c, f in zip(_DB_SHEET_COLUMNS, _DB_SHEET_FORMULAS,
                                                 strict=True)},
})  # fmt: skip


def _database_computed() -> list[Case]:
    ranges = [f"{c}1:{c}2" for c in _DB_COMPUTED_COLUMNS] + ["IF1:IG2", "IH1:II2", "IJ1:IJ3"]
    ranges += [f"{c}1:{c}2" for c in _DB_BOUND_COLUMNS] + ["JC1:JD2"]
    ranges += [f"{c}1:{c}2" for c in _DB_SHEET_COLUMNS]
    functions = (("DSUM", "V"), ("DCOUNTA", "K"), ("DGET", "V"))
    return [
        Case(f"{fn.lower()}_computed", f'{fn}($GA$1:$GB$14,"{field}",{r})')
        for r in ranges
        for fn, field in functions
    ]


def database_errors_all() -> list[Case]:
    """Errors and values that are not ranges in each argument, alone and together."""
    cases = []
    for fn in (*_DATABASES, *_DATABASES_NEW):
        for db in ("#REF!", "#N/A", "#DIV/0!", "1", '"x"', "{1;2}", '{"Score";1}'):
            cases.append(Case(fn.lower(), f'{fn}({db},"Score",DU1:DU2)'))
            cases.append(Case(fn.lower(), f'{fn}({db},"Num",FD1:FD2)'))
        cases += [
            Case(fn.lower(), f'{fn}({{1}},"Score",DU1:DU2)', (NA,)),
            Case(fn.lower(), f"{fn}(DP1:DS7,#REF!,DU1:DU2)"),
            Case(fn.lower(), f"{fn}(FA1:FC7,#NUM!,FD1:FD2)"),
            Case(fn.lower(), f'{fn}(DP1:DS7,"Score",#REF!)'),
            Case(fn.lower(), f'{fn}(FA1:FC7,"Num",#N/A)'),
            Case(fn.lower(), f'{fn}(DP1:DS7,"Score",1)'),
            Case(fn.lower(), f"{fn}(#N/A,#REF!,DU1:DU2)"),
            Case(fn.lower(), f'{fn}(#REF!,"Score",#N/A)'),
            Case(fn.lower(), f"{fn}(DP1:DS7,#N/A,#REF!)"),
            Case(fn.lower(), f"{fn}(#DIV/0!,#N/A,#REF!)"),
            Case(fn.lower(), f"{fn}(1,#N/A,DU1:DU2)"),
            Case(fn.lower(), f'{fn}(1,"Score",#N/A)'),
        ]
    return cases


_ENGINEERING_NUMBERS: tuple[Input, ...] = (
    0.0, 1.0, -1.0, 5.0, 1.5, -1.5, 13.0, 255.0, 256.0, -256.0, 511.0, 512.0, -512.0, -513.0, 7.0,
    4095.0, 1023.0, 1e10, 549755813887.0, 549755813888.0, -549755813888.0, -549755813889.0,
    "12", "abc", "", True, None, NA,
)  # fmt: skip
_BINARIES: tuple[Input, ...] = (
    "0", "1", "101", 101.0, 1111111111.0, "1111111111", "1000000000", "0111111111", "11111111111",
    "2", "abc", "", " 1", "1 ", 1.5, -1.0, True, None, NA,
)  # fmt: skip
_OCTALS: tuple[Input, ...] = (
    "0", "7", "17", 17.0, "7777777777", "4000000000", "3777777777", "77777777777", "8", "abc", "",
    " 1", 1.5, -1.0, True, None, NA, "777", "1000", "7777777000", "6777777777",
)  # fmt: skip
_HEXES: tuple[Input, ...] = (
    "0", "F", "f", "1F", 10.0, "FFFFFFFFFF", "8000000000", "7FFFFFFFFF", "FFFFFFFFFFF", "G", "abc",
    "", " 1", 1.5, -1.0, True, None, NA, "1FF", "200", "FFFFFFFE00", "FFFFFFFDFF",
    "1FFFFFFF", "20000000", "FFE0000000", "FFDFFFFFFF",
)  # fmt: skip
_PLACES: tuple[Input, ...] = (0.0, 1.0, 3.0, 4.0, 8.0, 10.0, 11.0, -1.0, 2.9, "3", True, None, NA)
_BITS: tuple[Input, ...] = (
    0.0, 1.0, 5.0, 13.0, 281474976710655.0, 281474976710656.0, -1.0, 1.5, 2.0**47, "3", "abc",
    True, None, NA,
)  # fmt: skip


def engineering_family() -> list[Case]:
    cases = []
    for sources, source in (
        (_ENGINEERING_NUMBERS, "DEC"),
        (_BINARIES, "BIN"),
        (_OCTALS, "OCT"),
        (_HEXES, "HEX"),
    ):
        for target in ("BIN", "OCT", "DEC", "HEX"):
            if target == source:
                continue
            name = f"{source}2{target}"
            cases += [Case(name.lower(), f"{name}({{1}})", (v,)) for v in sources]
            if target == "DEC":
                continue
            cases += [
                Case(name.lower(), f"{name}({{1}},{{2}})", (v, k))
                for v in sources[:14]
                for k in _PLACES
            ]
    for name in ("BITAND", "BITOR", "BITXOR"):
        cases += [
            Case(name.lower(), f"_xlfn.{name}({{1}},{{2}})", (a, b)) for a in _BITS for b in _BITS
        ]
    for name in ("BITLSHIFT", "BITRSHIFT"):
        cases += [
            Case(name.lower(), f"_xlfn.{name}({{1}},{{2}})", (a, k))
            for a in _BITS
            for k in (
                0.0,
                1.0,
                -1.0,
                2.0,
                47.0,
                48.0,
                53.0,
                54.0,
                -53.0,
                -54.0,
                1.5,
                -1.5,
                "1",
                True,
                None,
                NA,
            )
        ]
    pairs = (0.0, 1.0, -1.0, 0.5, 1e300, "1", "abc", "", True, None, NA)
    for name in ("DELTA", "GESTEP"):
        cases += [Case(name.lower(), f"{name}({{1}})", (a,)) for a in pairs]
        cases += [Case(name.lower(), f"{name}({{1}},{{2}})", (a, b)) for a in pairs for b in pairs]
    # A number that is not one, with places that are bad: which problem comes first.
    for name in ("DEC2BIN", "DEC2OCT", "DEC2HEX", "BIN2HEX", "OCT2BIN", "HEX2BIN"):
        cases += [
            Case("order_" + name.lower(), f"{name}({{1}},{{2}})", (v, k))
            for v in ("E", "", "2", " 1", 1e300, -1e300, True, None, NA)
            for k in (0.0, -1.0, 1.0, 11.0, 1e300, "x", "", "3", True, None, NA)
        ]
    return cases


_STATS_FAMILY_TABLE: dict[str, Input] = {
    **{f"AA{i + 1}": v for i, v in enumerate((1.0, 2.0, 4.0, 4.5, 7.0, 9.5, 13.0, 21.0))},
    **{f"AB{i + 1}": v for i, v in enumerate((2.5, 1.0, 5.5, 6.0, 12.0, 8.0, 19.0, 30.0))},
    **{f"AC{i + 1}": v for i, v in enumerate((1.0, "x", 3.0, None, True, 8.0, "5", 2.0))},
    **{f"AD{i + 1}": v for i, v in enumerate((1.0, 2.0, NA, 4.0))},
    **{f"AE{i + 1}": v for i, v in enumerate((0.0, 0.0, 0.0, 0.0))},
    **{f"AF{i + 1}": v for i, v in enumerate((3.0, 3.0, 3.0, 3.0))},
    **{f"AG{i + 1}": v for i, v in enumerate((1e150, 2e150, 3e150, 5e150))},
    **{f"AH{i + 1}": v for i, v in enumerate((1e-150, 2e-150, 3e-150, 5e-150))},
    **{f"AI{i + 1}": v for i, v in enumerate((0.1, 0.2, 0.3, 0.4))},
    **{f"AJ{i + 1}": v for i, v in enumerate((1.0, 2.0, 3.0, 4.0))},
    **{f"AK{i + 1}": v for i, v in enumerate((-1.0, 2.0, 3.0, 4.0))},
    **{f"AL{i + 1}": v for i, v in enumerate((1.0, 2.0, 3.0))},
    **{f"AM{i + 1}": v for i, v in enumerate((0.1, 0.2, 0.3, 0.5))},
    "AN1": 5.0,
    "AO1": None,
    "AP1": "x",
}
_RANGES = (
    "AA1:AA8", "AB1:AB8", "AC1:AC8", "AD1:AD4", "AE1:AE4", "AF1:AF4", "AG1:AG4", "AH1:AH4",
    "AJ1:AJ4",
    "AK1:AK4", "AL1:AL3", "AN1", "AO1", "AP1", "AA1:AB8", "AA1:AA2", "{1,2,3,4}", "{1;2;3;4}", "1",
    '"3"', "TRUE", "1/0",
)  # fmt: skip
_PAIR_RANGES = (
    ("AA1:AA8", "AB1:AB8"), ("AB1:AB8", "AA1:AA8"), ("AJ1:AJ4", "AK1:AK4"), ("AJ1:AJ4", "AF1:AF4"),
    ("AF1:AF4", "AJ1:AJ4"), ("AE1:AE4", "AF1:AF4"), ("AC1:AC8", "AA1:AA8"), ("AA1:AA8", "AC1:AC8"),
    ("AD1:AD4", "AJ1:AJ4"), ("AJ1:AJ4", "AD1:AD4"), ("AJ1:AJ4", "AL1:AL3"), ("AG1:AG4", "AJ1:AJ4"),
    ("AH1:AH4", "AJ1:AJ4"), ("AJ1:AJ4", "AG1:AG4"), ("{1,2,3}", "{2,4,7}"), ("{1;2;3}", "{2,4,7}"),
    ("AN1", "AN1"), ("AO1", "AO1"), ("1", "2"), ("AA1:AB4", "AB1:AC4"), ("AA1:AA2", "AB1:AB2"),
)  # fmt: skip


def statistics_family() -> list[Case]:
    cases = []
    for name in ("AVEDEV", "DEVSQ", "GEOMEAN", "HARMEAN", "KURT", "SKEW", "SKEW.P"):
        call = _file(name)
        cases += [Case(name.lower(), f"{call}({r})") for r in _RANGES]
        cases += [
            Case(name.lower(), f"{call}({a})")
            for a in (
                "1,2,3,4",
                "AA1:AA4,5",
                '1,"2",3,TRUE',
                "1,2,AO1,4",
                '1,2,"x",4',
                "AJ1:AJ4,AK1:AK4",
                "1,,3,4",
            )
        ]
    for name in (
        "PEARSON", "RSQ", "SLOPE", "INTERCEPT", "STEYX", "COVAR", "COVARIANCE.P", "COVARIANCE.S",
    ):  # fmt: skip
        call = _file(name)
        cases += [Case(name.lower(), f"{call}({y},{x})") for y, x in _PAIR_RANGES]
    for name in ("FORECAST", "FORECAST.LINEAR"):
        call = _file(name)
        for at in ("5", "0", "-1.5", '"2"', "TRUE", "AO1", "AP1", "1/0"):
            cases += [Case(name.lower(), f"{call}({at},{y},{x})") for y, x in _PAIR_RANGES]
    for r in _RANGES:
        cases += [
            Case("trimmean", f"TRIMMEAN({r},{k})")
            for k in ("0", "0.2", "0.25", "0.5", "0.99", "1", "-0.1", '"0.5"', "TRUE", "AO1", "1/0")
        ]
    values = (
        0.0,
        1.0,
        -1.0,
        0.5,
        -0.5,
        0.99,
        1.5,
        2.5,
        40.0,
        -40.0,
        1e-5,
        1e300,
        "1",
        "abc",
        True,
        None,
        NA,
    )
    cases += _one(["FISHER", "FISHERINV", "PHI", "GAUSS"], values)
    cases += [
        Case("standardize", "STANDARDIZE({1},{2},{3})", (x, m, sd))
        for x in values
        for m in (0.0, 1.0, "2", True, None, NA)
        for sd in (1.0, 2.5, 0.0, -1.0, "2", True, None, NA)
    ]
    for name in ("PERCENTRANK", "PERCENTRANK.INC", "PERCENTRANK.EXC"):
        call = _file(name)
        for r in ("AA1:AA8", "AC1:AC8", "AD1:AD4", "AF1:AF4", "{1,2,3,4}", "AN1", "AO1", "AE1:AE4"):
            for x in (
                "1",
                "2",
                "3",
                "4.5",
                "4.25",
                "21",
                "0",
                "22",
                '"2"',
                "TRUE",
                "AO1",
                "AP1",
                "1/0",
            ):
                cases.append(Case(name.lower(), f"{call}({r},{x})"))
                for sig in (
                    "1",
                    "2",
                    "5",
                    "15",
                    "16",
                    "0",
                    "-1",
                    "2.9",
                    '"2"',
                    "TRUE",
                    "AO1",
                    "1/0",
                ):
                    if r in ("AA1:AA8", "AC1:AC8") and x in ("2", "4.25", "22"):
                        cases.append(Case(name.lower(), f"{call}({r},{x},{sig})"))
    quantiles = (
        "0",
        "0.1",
        "0.111",
        "0.25",
        "0.5",
        "0.75",
        "0.9",
        "0.99",
        "1",
        "1.1",
        "-0.1",
        '"0.5"',
        "TRUE",
        "AO1",
        "1/0",
    )
    for r in ("AA1:AA8", "AC1:AC8", "AD1:AD4", "AF1:AF4", "{1,2,3,4}", "AN1", "AO1", "AA1:AB8"):
        cases += [Case("percentile.exc", f"_xlfn.PERCENTILE.EXC({r},{k})") for k in quantiles]
        cases += [
            Case("quartile.exc", f"_xlfn.QUARTILE.EXC({r},{k})")
            for k in ("0", "1", "2", "3", "4", "2.9", "-1", '"2"', "TRUE", "AO1", "1/0")
        ]
    for xs, ps in (
        ("AJ1:AJ4", "AI1:AI4"), ("AJ1:AJ4", "AM1:AM4"), ("AL1:AL3", "AI1:AI4"), ("AJ1:AJ4",
        "AF1:AF4"),
        ("AK1:AK4", "AI1:AI4"), ("AD1:AD4", "AI1:AI4"), ("{1,2,3,4}", "{0.1,0.2,0.3,0.4}"),
        ("AC1:AC4", "AI1:AI4"),
    ):  # fmt: skip
        for bounds in (
            "2",
            "2,3",
            "0,10",
            "3,2",
            "4",
            "2.5",
            '"2"',
            "TRUE",
            "AO1",
            "2,AO1",
            "1/0",
            "2,1/0",
        ):
            cases.append(Case("prob", f"PROB({xs},{ps},{bounds})"))
    for name in ("CONFIDENCE", "CONFIDENCE.NORM"):
        call = _file(name)
        cases += [
            Case(name.lower(), f"{call}({{1}},{{2}},{{3}})", (a, sd, n))
            for a in (0.05, 0.5, 0.0, 1.0, 1.5, -0.1, "0.1", True, None, NA)
            for sd in (1.0, 2.5, 0.0, -1.0, "2", True, None, NA)
            for n in (1.0, 50.0, 1.9, 0.5, 0.0, -1.0, "2", True, None, NA)
        ]
    # An empty argument, in the functions that take many.
    for name in (
        "AVERAGE", "AVERAGEA", "COUNT", "COUNTA", "MIN", "MINA", "MAX", "MAXA", "SUM", "PRODUCT",
        "STDEV",
        "STDEVP", "STDEVA", "STDEVPA", "VAR", "VARP", "VARA", "VARPA", "MEDIAN", "SUMSQ", "MODE",
        "AND",
        "OR", "XOR", "CONCATENATE", "GCD", "LCM", "MULTINOMIAL", "STDEV.S",
        "STDEV.P", "VAR.S", "VAR.P", "MODE.SNGL", "CONCAT", "NPV",
    ):  # fmt: skip
        call = _file(name)
        for args in ("1,,3", "-1,,-3", ",1,3", "1,3,", "2,,2,4", ","):
            cases.append(Case("empty_" + name.lower().replace(".", "_"), f"{call}({args})"))
    return cases


_FINANCE_FAMILY_TABLE: dict[str, Input] = {
    **{f"AA{i + 1}": v for i, v in enumerate((-1000.0, 300.0, 400.0, 500.0, 200.0))},
    **{f"AB{i + 1}": v for i, v in enumerate((0.1, 0.05, 0.2))},
    **{f"AC{i + 1}": v for i, v in enumerate((100.0, 200.0, 300.0))},
    **{f"AD{i + 1}": v for i, v in enumerate((-100.0, -200.0))},
    **{f"AE{i + 1}": v for i, v in enumerate((0.1, "x", None, True, 0.2))},
    **{f"AF{i + 1}": v for i, v in enumerate((0.1, NA))},
    "AG1": None,
    "AH1": 0.1,
}
_SETTLES = (36526.0, 36600.0, 36951.5, 40000.0, 0.0, -1.0, "1/15/2000", True, None, NA)
_MATURES = (
    36892.0,
    36527.0,
    36526.0,
    36525.0,
    37257.0,
    2958465.0,
    2958466.0,
    "1/15/2001",
    True,
    None,
    NA,
)


def finance_family() -> list[Case]:
    cases = []
    rates = (0.1, 0.05 / 12, 0.0, -0.1, 1.0, 1e-10, "0.1", True, None, NA)
    for name in ("CUMIPMT", "CUMPRINC"):
        cases += [
            Case(name.lower(), f"{name}({{1}},{{2}},{{3}},{{4}},{{5}},{{6}})", (r, n, pv, a, b, t))
            for r in rates
            for n, pv in (
                (12.0, 1000.0),
                (360.0, 125000.0),
                (12.5, 1000.0),
                (0.0, 1000.0),
                (12.0, 0.0),
                (12.0, -1000.0),
                ("12", "1000"),
                (None, None),
                (NA, 1.0),
            )
            for a, b in (
                (1.0, 1.0),
                (1.0, 12.0),
                (2.0, 5.0),
                (5.0, 2.0),
                (0.0, 1.0),
                (1.0, 13.0),
                (1.5, 3.5),
                ("1", "2"),
                (True, 2.0),
                (None, 1.0),
                (NA, 1.0),
            )
            for t in (0.0, 1.0, 2.0)
        ]
    cost = (
        (1000.0, 100.0, 5.0),
        (1000000.0, 100000.0, 6.0),
        (10000.0, 0.0, 5.0),
        (1000.0, 1000.0, 5.0),
        (100.0, 1000.0, 5.0),
        (0.0, 0.0, 5.0),
        (-1000.0, 100.0, 5.0),
        (1000.0, -100.0, 5.0),
        (1000.0, 100.0, 0.0),
        (1000.0, 100.0, -1.0),
        (1000.0, 100.0, 2.5),
        ("1000", "100", "5"),
        (True, 0.0, 2.0),
        (None, 0.0, 2.0),
        (NA, 1.0, 2.0),
        (1.0, NA, 2.0),
        (1.0, 2.0, NA),
    )
    periods = (1.0, 2.0, 3.0, 5.0, 6.0, 7.0, 0.0, -1.0, 1.5, 2.5, 4.9, "2", True, None, NA)
    for c, s, life in cost:
        for per in periods:
            cases.append(Case("db", "DB({1},{2},{3},{4})", (c, s, life, per)))
            cases.append(Case("ddb", "DDB({1},{2},{3},{4})", (c, s, life, per)))
            cases.append(Case("syd", "SYD({1},{2},{3},{4})", (c, s, life, per)))
            for m in (1.0, 6.0, 7.0, 12.0, 13.0, 0.0, -1.0, 6.5, "6", True, None, NA):
                if per in (1.0, 2.0, 6.0, 7.0, 1.5):
                    cases.append(Case("db", "DB({1},{2},{3},{4},{5})", (c, s, life, per, m)))
            for factor in (1.0, 1.5, 2.0, 3.0, 0.0, -1.0, 0.5, "2", True, None, NA):
                if per in (1.0, 2.0, 5.0, 1.5):
                    cases.append(Case("ddb", "DDB({1},{2},{3},{4},{5})", (c, s, life, per, factor)))
    # DISC, INTRATE, RECEIVED, PRICEDISC, YIELDDISC: settlement, maturity, a pair, basis.
    money = (
        (97.0, 100.0),
        (1000.0, 1050.0),
        (0.05, 100.0),
        (0.0, 100.0),
        (97.0, 0.0),
        (-1.0, 100.0),
        (97.0, -1.0),
        ("97", "100"),
        (True, 100.0),
        (None, 100.0),
        (NA, 100.0),
        (97.0, NA),
    )
    for name in ("DISC", "INTRATE", "RECEIVED", "PRICEDISC", "YIELDDISC"):
        for st in _SETTLES:
            for mt in _MATURES:
                for a, b in money[:2] if st != 36526.0 or mt != 36892.0 else money:
                    cases.append(
                        Case(name.lower(), f"{name}({{1}},{{2}},{{3}},{{4}})", (st, mt, a, b))
                    )
        for basis in (0.0, 1.0, 2.0, 3.0, 4.0, 5.0, -1.0, 1.9, "1", True, None, NA):
            for st, mt in (
                (36526.0, 36892.0),
                (36585.0, 36616.0),
                (36950.0, 37315.0),
                (36526.0, 45000.0),
            ):
                for a, b in money[:3]:
                    cases.append(
                        Case(
                            name.lower(),
                            f"{name}({{1}},{{2}},{{3}},{{4}},{{5}})",
                            (st, mt, a, b, basis),
                        )
                    )
    for name in ("TBILLEQ", "TBILLPRICE", "TBILLYIELD"):
        for st in _SETTLES:
            for mt in (
                36527.0,
                36616.0,
                36708.0,
                36709.0,
                36800.0,
                36891.0,
                36892.0,
                36893.0,
                36526.0,
                36525.0,
                "6/1/2000",
                True,
                None,
                NA,
            ):
                for x in (0.05, 0.0914, 98.45, 1.0, 0.0, -1.0, "0.05", True, None, NA):
                    if st == 36526.0 or x == 0.05:
                        cases.append(Case(name.lower(), f"{name}({{1}},{{2}},{{3}})", (st, mt, x)))
    values = (1.125, 1.0625, 1.02, 1.1, 2.5, 0.0, 1.0, -1.125, 1e10, "1.5", True, None, NA)
    denominators = (
        16.0,
        32.0,
        8.0,
        10.0,
        100.0,
        1.0,
        0.5,
        0.0,
        -1.0,
        16.9,
        3.0,
        1000.0,
        1.5,
        "16",
        True,
        None,
        NA,
    )
    for name in ("DOLLARDE", "DOLLARFR"):
        cases += [
            Case(name.lower(), f"{name}({{1}},{{2}})", (v, d)) for v in values for d in denominators
        ]
    pcts = (0.05, 0.1, 0.0, -0.05, -1.0, -2.0, 1.0, 1e-10, "0.1", True, None, NA)
    nums = (12.0, 4.0, 1.0, 0.5, 0.0, -1.0, 12.9, 1e6, "4", True, None, NA)
    for name in ("EFFECT", "NOMINAL"):
        cases += [Case(name.lower(), f"{name}({{1}},{{2}})", (r, k)) for r in pcts for k in nums]
    for pv in (1000.0, 0.0, -1000.0, "1000", True, None, NA):
        for sched in (
            "AB1:AB3",
            "AC1:AC3",
            "AE1:AE5",
            "AF1:AF2",
            "AG1",
            "AH1",
            "{0.1,0.2}",
            "{0.1;0.2}",
            "0.1",
            '"0.1"',
            "TRUE",
            "1/0",
        ):
            cases.append(Case("fvschedule", f"FVSCHEDULE({{1}},{sched})", (pv,)))
    cases += [
        Case("ispmt", "ISPMT({1},{2},{3},{4})", (r, per, n, pv))
        for r in rates
        for per in (0.0, 1.0, 5.0, 12.0, 13.0, -1.0, 1.5, "1", True, None, NA)
        for n in (12.0, 0.0, -1.0, 12.5)
        for pv in (1000.0, 0.0, -1000.0)
    ]
    for flows in (
        "AA1:AA5",
        "AC1:AC3",
        "AD1:AD2",
        "AE1:AE5",
        "AF1:AF2",
        "{-100,50,60}",
        "{-100;50;60}",
        "AG1",
        "100",
    ):
        for f in (0.1, 0.0, -0.5, -1.0, -2.0, "0.1", True, None, NA):
            for g in (0.12, 0.0, -1.0, "0.1", True, None, NA):
                cases.append(Case("mirr", f"MIRR({flows},{{1}},{{2}})", (f, g)))
    trio = (0.05, 0.025, 1.0, 0.0, -0.05, -1.0, "0.05", True, None, NA)
    amounts = (1000.0, 2000.0, 0.0, -1000.0, "2000", True, None, NA)
    cases += [
        Case("pduration", "_xlfn.PDURATION({1},{2},{3})", (r, a, b))
        for r in trio
        for a in amounts
        for b in amounts
    ]
    cases += [
        Case("rri", "_xlfn.RRI({1},{2},{3})", (n, a, b))
        for n in (96.0, 1.0, 0.5, 0.0, -1.0, 96.9, "12", True, None, NA)
        for a in amounts
        for b in amounts
    ]
    return cases


_EMPTY_TABLE: dict[str, Input] = {
    **{f"AA{i + 1}": v for i, v in enumerate((1.0, 2.0, 4.0, 8.0))},
    **{f"AB{i + 1}": v for i, v in enumerate((3.0, 5.0, 6.0, 9.0))},
    "AC1": "a", "AC2": "b", "AD1": "a", "AD2": 2.0,
    **{f"AE{i + 1}": v for i, v in enumerate((-100.0, 50.0, 60.0, 70.0))},
    **{f"AF{i + 1}": v for i, v in enumerate((0.1, 0.2, 0.3, 0.4))},
    **{f"AH{i + 1}": v for i, v in enumerate((40000.0, 40100.0, 40200.0, 40300.0))},
    "AG1": FormulaInput("=1+1"),
    "BA1": "K", "BB1": "N", "BA2": "a", "BB2": 1.0, "BA3": "b", "BB3": 2.0, "BA4": "c", "BB4": 3.0,
    "BD1": "N", "BD2": ">1", "BE1": "N", "BE2": ">2",
}  # fmt: skip
# ENCODEURL: Excel for Mac does not know it (its rows are in encodeurl). INFO: its answers are the
# machine's and the file's (its rows, the empty text included, are in info_types). EUROCONVERT:
# written so it is #NAME? (bonds_more); the add-in's calls are euroconvert_typed's. GETPIVOTDATA:
# without a pivot table it says nothing; its rows are those of tests/test_getpivotdata.py.
_EMPTY_SKIP = frozenset(
    {
        "_XLFN.ANCHORARRAY", "_XLFN.SINGLE", "RAND", "RANDBETWEEN", "NOW", "TODAY",
        "_XLFN.ENCODEURL", "INFO", "EUROCONVERT", "GETPIVOTDATA",
    }
)  # fmt: skip
_EMPTY_VALUE = {
    "number": "2", "text": '"a"', "logical": "TRUE", "value": "2", "branch": "2",
    "raw": "$AA$1:$AA$4", "array": "$AA$1:$AA$4", "matrix": "$AA$1:$AA$4", "key": "2",
}  # fmt: skip
_R, _S = "$AA$1:$AA$4", "$AB$1:$AB$4"
_EMPTY_VALID: dict[str, tuple[str, ...]] = {
    "COMPLEX": ("3", "4", '"j"'),
    "IMSUB": ('"3+4j"', '"1-2j"'), "IMDIV": ('"3+4j"', '"1-2j"'), "IMPOWER": ('"3+4j"', "2"),
    "IMSUM": ('"3+4j"', '"1-2j"'), "IMPRODUCT": ('"3+4j"', '"1-2j"'),
    "BINOMDIST": ("3", "10", "0.5", "TRUE"), "_XLFN.BINOM.DIST": ("3", "10", "0.5", "TRUE"),
    "_XLFN.BINOM.DIST.RANGE": ("10", "0.5", "3", "7"), "_XLFN.BINOM.INV": ("10", "0.5", "0.5"),
    "CRITBINOM": ("10", "0.5", "0.5"), "NEGBINOMDIST": ("2", "3", "0.5"),
    "_XLFN.NEGBINOM.DIST": ("2", "3", "0.5", "TRUE"), "HYPGEOMDIST": ("1", "4", "8", "20"),
    "_XLFN.HYPGEOM.DIST": ("1", "4", "8", "20", "TRUE"), "LOGINV": ("0.5", "0", "1"),
    "_XLFN.LOGNORM.INV": ("0.5", "0", "1"),
    "MMULT": ("{1,2}", "{3;4}"), "_XLFN.SEQUENCE": ("2", "2", "1", "1"),
    "_XLFN.UNIQUE": (_R, "FALSE", "FALSE"), "_XLFN._XLWS.SORT": (_R, "1", "1", "FALSE"),
    "_XLFN.CHOOSECOLS": (_R, "1", "1"), "_XLFN.CHOOSEROWS": (_R, "2", "1"),
    "_XLFN.TAKE": ("{1,2;3,4}", "1", "1"), "_XLFN.DROP": ("{1,2;3,4}", "1", "1"),
    "_XLFN.EXPAND": ("{1,2}", "2", "3", "0"), "_XLFN.TOCOL": (_R, "1", "TRUE"),
    "_XLFN.TOROW": (_R, "1", "TRUE"), "_XLFN.WRAPROWS": (_R, "2", "0"),
    "_XLFN.WRAPCOLS": (_R, "2", "0"),
    "_XLFN.MUNIT": ("2",), "MDETERM": ("{1,2;3,4}",), "MINVERSE": ("{1,2;3,4}",),
    "_XLFN.MODE.MULT": ("{1,1,2}", "{1,1,2}"),
    "_XLFN.TEXTSPLIT": ('"a,b;c"', '","', '";"', "FALSE", "0", '"-"'),
    "_XLFN.RANDARRAY": ("1", "1", "5", "5", "FALSE"),
    "_XLFN.TEXTBEFORE": ('"a-b-c"', '"-"', "1", "0", "0", '"none"'),
    "_XLFN.TEXTAFTER": ('"a-b-c"', '"-"', "1", "0", "0", '"none"'),
    "SUMIF": (_R, '">1"', _S), "COUNTIF": (_R, '">1"'), "AVERAGEIF": (_R, '">1"', _S),
    "SUMIFS": (_S, _R, '">1"'), "COUNTIFS": (_R, '">1"'), "AVERAGEIFS": (_S, _R, '">1"'),
    "VLOOKUP": ("2", "$AA$1:$AB$4", "2", "FALSE"), "HLOOKUP": ("1", "$AA$1:$AB$4", "2", "FALSE"),
    "MATCH": ("2", _R, "0"), "LOOKUP": ("2", _R, _S), "SUBTOTAL": ("9", _R),
    "OFFSET": ("$AA$1", "1", "0", "1", "1"), "INDIRECT": ('"AA1"', "TRUE"),
    "INDEX": ("$AA$1:$AB$4", "2", "1", "1"),
    "CELL": ('"row"', "$AA$1"), "WEEKNUM": ("40000", "2"), "XLOOKUP": ("2", _R, _S, '"x"', "0",
    "1"),
    "CHOOSE": ("1", "2", "3"), "IF": ("TRUE", "2", "3"), "PERCENTRANK": (_R, "2", "3"),
    "_XLFN.PERCENTRANK.INC": (_R, "2", "3"), "_XLFN.PERCENTRANK.EXC": (_R, "2", "3"),
    **dict.fromkeys(("COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD"),
    ("40000", "41000", "2", "1")),
    **dict.fromkeys(("DISC", "INTRATE", "YIELDDISC"), ("40000", "41000", "97", "100", "1")),
    "RECEIVED": ("40000", "41000", "100", "0.05", "1"),
    "PRICEDISC": ("40000", "41000", "0.05", "100", "1"),
    **dict.fromkeys(("DURATION", "MDURATION"), ("40000", "41000", "0.05", "0.06", "2", "1")),
    "PRICE": ("40000", "41000", "0.05", "0.06", "100", "2", "1"),
    "YIELD": ("40000", "41000", "0.05", "95", "100", "2", "1"),
    "TBILLEQ": ("40000", "40100", "0.05"), "TBILLPRICE": ("40000", "40100", "0.05"),
    "TBILLYIELD": ("40000", "40100", "98"),
    "CUMIPMT": ("0.01", "12", "1000", "1", "2", "0"), "CUMPRINC": ("0.01", "12", "1000", "1",
    "2", "0"),
    "DATEDIF": ("40000", "41000", '"D"'), "DATEVALUE": ('"1/1/2021"',), "TIMEVALUE": ('"12:30"',),
    "IRR": ("$AE$1:$AE$4", "0.1"), "MIRR": ("$AE$1:$AE$4", "0.1", "0.1"),
    "XIRR": ("$AE$1:$AE$4", "$AH$1:$AH$4", "0.1"), "XNPV": ("0.1", "$AE$1:$AE$4", "$AH$1:$AH$4"),
    "RATE": ("12", "-100", "1000", "0", "0", "0.1"),
    "CONFIDENCE": ("0.05", "2", "50"), "_XLFN.CONFIDENCE.NORM": ("0.05", "2", "50"),
    "NORMINV": ("0.5", "2", "2"), "_XLFN.NORM.INV": ("0.5", "2", "2"),
    "NORMSINV": ("0.5",), "_XLFN.NORM.S.INV": ("0.5",),
    "PERCENTILE": (_R, "0.5"), "_XLFN.PERCENTILE.INC": (_R, "0.5"), "_XLFN.PERCENTILE.EXC": (_R,
    "0.5"),
    "TRIMMEAN": (_R, "0.25"), "PROB": (_R, "$AF$1:$AF$4", "2", "4"),
    **dict.fromkeys(("FIND", "FINDB", "SEARCH", "SEARCHB"), ('"a"', '"abc"', "1")),
    "ACOS": ("0.5",), "ASIN": ("0.5",), "ATANH": ("0.5",), "FISHER": ("0.5",),
    "BIN2DEC": ('"101"',), "BIN2HEX": ('"101"', "8"), "BIN2OCT": ('"101"', "8"),
    "ERROR.TYPE": ("1/0",), "_XLFN.ARABIC": ('"XI"',), "_XLFN.DECIMAL": ('"11"', "2"),
    "_XLFN.NUMBERVALUE": ('"1.5"', '"."', '","'), "_XLFN.ARRAYTOTEXT": (_R, "0"),
    "_XLFN.VALUETOTEXT": ("2", "0"), "_XLFN.FORMULATEXT": ("$AG$1",), "_XLFN.ISFORMULA": ("$AG$1",),
    **dict.fromkeys(("DSUM", "DAVERAGE", "DCOUNT", "DMAX", "DMIN", "DCOUNTA", "DPRODUCT",
    "DSTDEV", "DSTDEVP", "DVAR", "DVARP"), ("$BA$1:$BB$4", '"N"', "$BD$1:$BD$2")),
    "DGET": ("$BA$1:$BB$4", '"N"', "$BE$1:$BE$2"),
    "FIXED": ("2", "2", "TRUE"),
    "NETWORKDAYS.INTL": ("40000", "40100", "1", "$AH$1:$AH$2"),
    "_XLFN.NETWORKDAYS.INTL": ("40000", "40100", "1", "$AH$1:$AH$2"),
    "WORKDAY.INTL": ("40000", "5", "1", "$AH$1:$AH$2"),
    "_XLFN.WORKDAY.INTL": ("40000", "5", "1", "$AH$1:$AH$2"),
    "_XLFN.TEXTJOIN": ('","', "TRUE", _R),
    "_XLFN.XLOOKUP": ("2", _R, _S, '"x"', "0", "1"),
    "_XLFN.XMATCH": ("2", _R, "0", "1"),
    "_XLFN.BETA.DIST": ("0.4", "2", "3", "TRUE", "0", "1"), "BETADIST": ("0.4", "2", "3", "0", "1"),
    "_XLFN.BETA.INV": ("0.4", "2", "3", "0", "1"), "BETAINV": ("0.4", "2", "3", "0", "1"),
    "_XLFN.GAMMA.INV": ("0.4", "3", "2"), "GAMMAINV": ("0.4", "3", "2"),
    "_XLFN.CHISQ.INV": ("0.4", "3"), "_XLFN.CHISQ.INV.RT": ("0.4", "3"), "CHIINV": ("0.4", "3"),
    **dict.fromkeys(("_XLFN.F.INV", "_XLFN.F.INV.RT", "FINV"), ("0.4", "3", "5")),
    "_XLFN.T.INV": ("0.4", "3"), "_XLFN.T.INV.2T": ("0.4", "3"), "TINV": ("0.4", "3"),
    "_XLFN.CONFIDENCE.T": ("0.05", "2", "10"),
    **dict.fromkeys(("_XLFN.T.TEST", "TTEST"), (_R, _S, "2", "2")),
    **dict.fromkeys(("_XLFN.F.TEST", "FTEST", "_XLFN.CHISQ.TEST", "CHITEST"), (_R, _S)),
    "EDATE": ("40000", "2"), "EOMONTH": ("40000", "2"), "MROUND": ("5", "2"), "QUOTIENT": ("5",
    "2"),
}  # fmt: skip


# A repeating tail: what comes before it, and one group of it.
_EMPTY_REPEATING: dict[str, tuple[tuple[str, ...], tuple[str, ...]]] = {
    "COUNTIFS": ((), (_R, '">1"')),
    "SUMIFS": ((_S,), (_R, '">1"')),
    "AVERAGEIFS": ((_S,), (_R, '">1"')),
    "_XLFN.MAXIFS": ((_S,), (_R, '">1"')),
    "_XLFN.MINIFS": ((_S,), (_R, '">1"')),
    "_XLFN.IFS": ((), ("FALSE", "2")),
    "_XLFN.SWITCH": (("2",), ("1", "3")),
}


def _empty_repeating(key: str) -> list[list[str]]:
    """One and two groups: nothing empty, and each position empty in turn, in either group."""
    head, group = _EMPTY_REPEATING[key]
    lists = []
    for full in ([*head, *group], [*head, *group, *group]):
        lists.append(full)
        lists += [[*full[:i], "", *full[i + 1 :]] for i in range(len(full))]
    return lists


# Functions registered after the suite was first captured, in the order they were added: their
# cases go at the end, so that earlier case numbers stay as they are.
_EMPTY_ADDED = (
    "MMULT", "_XLFN.SEQUENCE", "_XLFN.UNIQUE", "_XLFN._XLWS.SORT", "_XLFN.SORTBY",
    "_XLFN._XLWS.FILTER", "_XLFN.CHOOSECOLS", "_XLFN.CHOOSEROWS", "_XLFN.TAKE", "_XLFN.DROP",
    "_XLFN.EXPAND", "_XLFN.VSTACK", "_XLFN.HSTACK", "_XLFN.TOCOL", "_XLFN.TOROW", "_XLFN.WRAPROWS",
    "_XLFN.WRAPCOLS", "_XLFN.MUNIT", "MDETERM", "MINVERSE", "FREQUENCY", "_XLFN.MODE.MULT",
    "_XLFN.TEXTSPLIT", "_XLFN.RANDARRAY", "_XLFN.LET",
)  # fmt: skip
_EMPTY_ADDED += (  # the discrete and closed-form distributions, GAMMA, ERF
    "BINOMDIST",
    "CRITBINOM",
    "ERF",
    "ERFC",
    "EXPONDIST",
    "GAMMALN",
    "HYPGEOMDIST",
    "LOGINV",
    "LOGNORMDIST",
    "NEGBINOMDIST",
    "POISSON",
    "WEIBULL",
    "_XLFN.BINOM.DIST",
    "_XLFN.BINOM.DIST.RANGE",
    "_XLFN.BINOM.INV",
    "_XLFN.ERF.PRECISE",
    "_XLFN.ERFC.PRECISE",
    "_XLFN.EXPON.DIST",
    "_XLFN.GAMMA",
    "_XLFN.GAMMALN.PRECISE",
    "_XLFN.HYPGEOM.DIST",
    "_XLFN.LOGNORM.DIST",
    "_XLFN.LOGNORM.INV",
    "_XLFN.NEGBINOM.DIST",
    "_XLFN.POISSON.DIST",
    "_XLFN.WEIBULL.DIST",
)
_EMPTY_ADDED += (  # the beta, gamma, chi-squared, F and t distributions and tests
    "BETADIST",
    "BETAINV",
    "CHIDIST",
    "CHIINV",
    "CHITEST",
    "FDIST",
    "FINV",
    "FTEST",
    "GAMMADIST",
    "GAMMAINV",
    "TDIST",
    "TINV",
    "TTEST",
    "ZTEST",
    "_XLFN.BETA.DIST",
    "_XLFN.BETA.INV",
    "_XLFN.CHISQ.DIST",
    "_XLFN.CHISQ.DIST.RT",
    "_XLFN.CHISQ.INV",
    "_XLFN.CHISQ.INV.RT",
    "_XLFN.CHISQ.TEST",
    "_XLFN.CONFIDENCE.T",
    "_XLFN.F.DIST",
    "_XLFN.F.DIST.RT",
    "_XLFN.F.INV",
    "_XLFN.F.INV.RT",
    "_XLFN.F.TEST",
    "_XLFN.GAMMA.DIST",
    "_XLFN.GAMMA.INV",
    "_XLFN.T.DIST",
    "_XLFN.T.DIST.2T",
    "_XLFN.T.DIST.RT",
    "_XLFN.T.INV",
    "_XLFN.T.INV.2T",
    "_XLFN.T.TEST",
    "_XLFN.Z.TEST",
)
_EMPTY_ADDED += (  # the complex-number functions
    "COMPLEX",
    "IMABS",
    "IMAGINARY",
    "IMARGUMENT",
    "IMCONJUGATE",
    "IMCOS",
    "IMDIV",
    "IMEXP",
    "IMLN",
    "IMLOG10",
    "IMLOG2",
    "IMPOWER",
    "IMPRODUCT",
    "IMREAL",
    "IMSIN",
    "IMSQRT",
    "IMSUB",
    "IMSUM",
    "_XLFN.IMCOSH",
    "_XLFN.IMCOT",
    "_XLFN.IMCSC",
    "_XLFN.IMCSCH",
    "_XLFN.IMSEC",
    "_XLFN.IMSECH",
    "_XLFN.IMSINH",
    "_XLFN.IMTAN",
)
_EMPTY_ADDED += (  # LAMBDA and the functions that call one
    "_XLFN.LAMBDA", "_XLFN.ISOMITTED", "_XLFN.MAP", "_XLFN.REDUCE", "_XLFN.SCAN", "_XLFN.BYROW",
    "_XLFN.BYCOL", "_XLFN.MAKEARRAY",
)  # fmt: skip
_EMPTY_ADDED += ("BESSELI", "BESSELJ", "BESSELK", "BESSELY")  # the Bessel functions
_EMPTY_ADDED += ("CONVERT",)
_EMPTY_ADDED += ("LOGEST", "TREND", "GROWTH")  # the regression arrays (linest_multi)
_EMPTY_ADDED += (
    "ACCRINTM",
    "PRICEMAT",
    "YIELDMAT",
    "AMORLINC",
    "AMORDEGRC",
    "EUROCONVERT",
)  # bonds_more
_EMPTY_ADDED += ("ACCRINT", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE", "ODDLYIELD")  # bonds_more
_EMPTY_ADDED += ("_XLFN.AGGREGATE", "_XLFN.PERCENTOF", "_XLFN.TRIMRANGE")  # aggregate_family
_EMPTY_ADDED += ("_XLFN.REGEXTEST", "_XLFN.REGEXEXTRACT", "_XLFN.REGEXREPLACE")  # regex_family
_EMPTY_ADDED += ("_XLFN.FILTERXML",)  # filterxml_family
_EMPTY_ADDED += ("BAHTTEXT",)  # bahttext_family
_EMPTY_ADDED += ("_XLFN.GROUPBY", "_XLFN.PIVOTBY")  # dyn_groupby, dyn_pivotby
_EMPTY_VALID["CONVERT"] = ("1", '"m"', '"ft"')


# Functions whose arguments the generator cannot fill (LET's are names, the others take a
# LAMBDA): their formulas as given.
def _empty_each(name: str, args: tuple[str, ...], optional: int) -> tuple[str, ...]:
    """A valid call, each argument empty in turn, then its last ``optional`` arguments empty."""
    calls = [f"{name}({','.join(args)})"]
    calls += [f"{name}({','.join('' if j == i else a for j, a in enumerate(args))})"
              for i in range(len(args))]  # fmt: skip
    if optional > 1:
        calls.append(f"{name}({','.join(args[:-optional])}{',' * optional})")
    return tuple(calls)


_EMPTY_BONDS = {
    "ACCRINTM": _empty_each("ACCRINTM", ("44927", "45000", "0.05", "1000", "0"), 2),
    "PRICEMAT": _empty_each("PRICEMAT", ("45000", "45233", "44873", "0.0625", "0.061", "0"), 1),
    "YIELDMAT": _empty_each("YIELDMAT", ("45000", "45233", "44873", "0.0625", "100.0123", "0"), 1),
    "AMORLINC": _empty_each("AMORLINC", ("2400", "39679", "39813", "300", "1", "0.15", "1"), 1),
    "AMORDEGRC": _empty_each("AMORDEGRC", ("2400", "39679", "39813", "300", "1", "0.15", "1"), 1),
    "ACCRINT": _empty_each(
        "ACCRINT", ("44927", "45107", "45000", "0.05", "1000", "2", "0", "TRUE"), 2
    ),
    "ODDFPRICE": _empty_each(
        "ODDFPRICE", ("39763", "44256", "39736", "39873", "0.0785", "0.0625", "100", "2", "1"), 1
    ),
    "ODDFYIELD": _empty_each(
        "ODDFYIELD", ("39763", "44256", "39736", "39873", "0.0575", "84.5", "100", "2", "0"), 1
    ),
    "ODDLPRICE": _empty_each(
        "ODDLPRICE", ("39485", "39614", "39370", "0.0375", "0.0405", "100", "2", "0"), 1
    ),
    "ODDLYIELD": _empty_each(
        "ODDLYIELD", ("39485", "39614", "39370", "0.0375", "99.875", "100", "2", "0"), 1
    ),
}
"""Calls whose arguments of 2 are no valid security or asset: a valid call from ``bonds_more``."""

_EMPTY_AGGREGATE = {
    "_XLFN.AGGREGATE": (
        *_empty_each("_xlfn.AGGREGATE", ("9", "6", _R), 0),
        *_empty_each("_xlfn.AGGREGATE", ("14", "6", _R, "2"), 0),
    ),
    "_XLFN.PERCENTOF": _empty_each("_xlfn.PERCENTOF", ("$AA$1:$AA$2", _R), 0),
    "_XLFN.TRIMRANGE": _empty_each("_xlfn.TRIMRANGE", (_R, "3", "3"), 2),
    "_XLFN.REGEXTEST": _empty_each("_xlfn.REGEXTEST", ('"aB1"', '"b"', "1"), 1),
    "_XLFN.REGEXEXTRACT": _empty_each("_xlfn.REGEXEXTRACT", ('"aB1"', '"(b)"', "2", "1"), 2),
    "_XLFN.FILTERXML": _empty_each("_xlfn.FILTERXML", ('"<r><a>1</a></r>"', '"//a"'), 0),
    "_XLFN.REGEXREPLACE": _empty_each("_xlfn.REGEXREPLACE", ('"aB1"', '"b"', '"x"', "1", "1"), 2),
}
"""Valid calls of the aggregate_family functions, each argument empty in turn."""

_EMPTY_EXPLICIT = {
    **_EMPTY_BONDS,
    **_EMPTY_AGGREGATE,
    "_XLFN.LET": (
        "_xlfn.LET(_xlpm.x,1,_xlpm.x+1)",
        "_xlfn.LET(,1,2)",
        "_xlfn.LET(_xlpm.x,,_xlpm.x+1)",
        "_xlfn.LET(_xlpm.x,1,)",
        "_xlfn.LET(_xlpm.x,,_xlpm.x)",
        "_xlfn.LET(_xlpm.x,1,_xlpm.y,,_xlpm.x+_xlpm.y)",
        "_xlfn.LET(_xlpm.x,,ISBLANK(_xlpm.x))",
        "_xlfn.LET(_xlpm.x,1,_xlpm.y,)",
    ),
    "_XLFN.LAMBDA": (
        "_xlfn.LAMBDA(_xlpm.x,_xlpm.x+1)(2)",
        "_xlfn.LAMBDA(_xlpm.x,)(2)",
        "_xlfn.LAMBDA(,_xlpm.x)(2)",
        "_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x+_xlpm.y)(,2)",
        "_xlfn.LAMBDA(_xlpm.x,_xlpm.y,_xlpm.x+_xlpm.y)(2,)",
    ),
    "_XLFN.ISOMITTED": (
        "_xlfn.ISOMITTED($AA$1:$AA$4)",
        "_xlfn.ISOMITTED()",
    ),
    "_XLFN.MAP": (
        "_xlfn.MAP($AA$1:$AA$4,_xlfn.LAMBDA(_xlpm.a,_xlpm.a*2))",
        "_xlfn.MAP(,_xlfn.LAMBDA(_xlpm.a,_xlpm.a*2))",
        "_xlfn.MAP($AA$1:$AA$4,)",
    ),
    "_XLFN.REDUCE": (
        "_xlfn.REDUCE(1,$AA$1:$AA$4,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))",
        "_xlfn.REDUCE(1,,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))",
        "_xlfn.REDUCE(1,$AA$1:$AA$4,)",
    ),
    "_XLFN.SCAN": (
        "_xlfn.SCAN(1,$AA$1:$AA$4,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))",
        "_xlfn.SCAN(,$AA$1:$AA$4,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))",
        "_xlfn.SCAN(1,,_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b))",
        "_xlfn.SCAN(1,$AA$1:$AA$4,)",
    ),
    "_XLFN.BYROW": (
        "_xlfn.BYROW($AA$1:$AA$4,_xlfn.LAMBDA(_xlpm.r,SUM(_xlpm.r)))",
        "_xlfn.BYROW(,_xlfn.LAMBDA(_xlpm.r,SUM(_xlpm.r)))",
        "_xlfn.BYROW($AA$1:$AA$4,)",
    ),
    "_XLFN.BYCOL": (
        "_xlfn.BYCOL($AA$1:$AA$4,_xlfn.LAMBDA(_xlpm.r,SUM(_xlpm.r)))",
        "_xlfn.BYCOL(,_xlfn.LAMBDA(_xlpm.r,SUM(_xlpm.r)))",
        "_xlfn.BYCOL($AA$1:$AA$4,)",
    ),
    "_XLFN.MAKEARRAY": (
        "_xlfn.MAKEARRAY(2,2,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,_xlpm.r+_xlpm.c))",
        "_xlfn.MAKEARRAY(,2,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,_xlpm.r+_xlpm.c))",
        "_xlfn.MAKEARRAY(2,,_xlfn.LAMBDA(_xlpm.r,_xlpm.c,_xlpm.r+_xlpm.c))",
        "_xlfn.MAKEARRAY(2,2,)",
    ),
    "_XLFN.GROUPBY": (
        "_xlfn.GROUPBY($BA$2:$BA$4,$BB$2:$BB$4,_xleta.SUM)",
        "_xlfn.GROUPBY(,$BB$2:$BB$4,_xleta.SUM)",
        "_xlfn.GROUPBY($BA$2:$BA$4,,_xleta.SUM)",
        "_xlfn.GROUPBY($BA$2:$BA$4,$BB$2:$BB$4,)",
        "_xlfn.GROUPBY($BA$2:$BA$4,$BB$2:$BB$4,_xleta.SUM,,,,,)",
    ),
    "_XLFN.PIVOTBY": (
        "_xlfn.PIVOTBY($BA$2:$BA$4,$BA$2:$BA$4,$BB$2:$BB$4,_xleta.SUM)",
        "_xlfn.PIVOTBY(,$BA$2:$BA$4,$BB$2:$BB$4,_xleta.SUM)",
        "_xlfn.PIVOTBY($BA$2:$BA$4,,$BB$2:$BB$4,_xleta.SUM)",
        "_xlfn.PIVOTBY($BA$2:$BA$4,$BA$2:$BA$4,,_xleta.SUM)",
        "_xlfn.PIVOTBY($BA$2:$BA$4,$BA$2:$BA$4,$BB$2:$BB$4,)",
        "_xlfn.PIVOTBY($BA$2:$BA$4,$BA$2:$BA$4,$BB$2:$BB$4,_xleta.SUM,,,,,,,)",
    ),
}


def empty_args_all() -> list[Case]:
    """From the registry: each argument empty in turn, and all optional ones empty together."""
    from xlrecalc._functions import SPECS

    def order(item: tuple[str, object]) -> tuple[int, str]:
        key = item[0]
        return (_EMPTY_ADDED.index(key) + 1 if key in _EMPTY_ADDED else 0, key)

    cases = []
    for key, spec in sorted(SPECS.items(), key=order):
        if key in _EMPTY_SKIP or not spec.kinds:
            continue
        if key in _EMPTY_EXPLICIT:
            label = key.lower().replace("_xlfn.", "")
            cases += [Case(label, formula) for formula in _EMPTY_EXPLICIT[key]]
            continue
        name = key
        for upper, lower in (("_XLFN.", "_xlfn."), ("_XLWS.", "_xlws.")):
            if name.startswith(upper) or name.startswith("_xlfn." + upper):
                name = name.replace(upper, lower, 1)
        if key in _EMPTY_REPEATING:
            for args in _empty_repeating(key):
                cases.append(Case(key.lower().replace("_xlfn.", ""), f"{name}({','.join(args)})"))
            continue
        count = len(spec.kinds) + (1 if spec.max_args is None else 0)
        full = [_EMPTY_VALUE[spec.kinds[min(i, len(spec.kinds) - 1)]] for i in range(count)]
        valid = _EMPTY_VALID.get(key, ())
        full[: len(valid)] = valid[:count]
        lists = [full, *([*full[:i], "", *full[i + 1 :]] for i in range(count))]
        if spec.min_args < count:
            lists.append([*full[: spec.min_args], *[""] * (count - spec.min_args)])
            lists.append([*full[: spec.min_args], ""])  # one empty past the required
            if spec.min_args + 1 < count:  # a later optional set past an empty one
                lists.append([*full[: spec.min_args], "", full[spec.min_args + 1]])
        for args in lists:
            cases.append(Case(key.lower().replace("_xlfn.", ""), f"{name}({','.join(args)})"))
    return list(dict.fromkeys(cases))


def empty_args() -> list[Case]:
    path = Path(__file__).resolve().parents[1] / "tests/captures/empty_args_refused.tsv"
    lines = path.read_text(encoding="utf-8").split("\n")
    refused = {line for line in lines if line and not line.startswith("# ")}
    return [case for case in empty_args_all() if case.formula not in refused]


def cum_large() -> list[Case]:
    """CUMIPMT, CUMPRINC and DB over growing period counts: is there a bound?"""
    cases = []
    for n in ("1000000", "2000000", "10000000", "100000000"):
        for name in ("CUMIPMT", "CUMPRINC"):
            cases.append(Case(name.lower(), f"{name}(0.0001,{n},1000,1,{n},0)"))
            cases.append(Case(name.lower(), f"{name}(0.0001,{n},1000,1,{n},1)"))
            cases.append(Case(name.lower(), f"{name}(0.0001,{n},1000,2,{n},0)"))
            cases.append(Case(name.lower(), f"{name}(0.0001,{n},1000,1,1000,0)"))
        cases.append(Case("db", f"DB(1000,100,{n},1)"))
        cases.append(Case("db", f"DB(1000,100,{n},{n})"))
    return cases


def combin_limit() -> list[Case]:
    """Where COMBIN and PERMUT stop taking n, between 1,030 and 1E10."""
    ns = (
        [2**k for k in range(10, 34)] + [2**k - 1 for k in (31, 32)] + [10**k for k in range(4, 11)]
    )
    ns += [
        2**30 + 1,
        1500000000,
        2000000000,
        2100000000,
        2147483000,
        2147483640,
        2147483645,
        2147483646,
    ]
    cases = []
    for n in sorted(set(ns)):
        cases.append(Case("combin", f"COMBIN({n},1)"))
        cases.append(Case("combin", f"COMBIN({n},2)"))
        cases.append(Case("permut", f"PERMUT({n},1)"))
        cases.append(Case("permut", f"PERMUT({n},2)"))
    return cases


def mac_gaps() -> list[Case]:
    """Whether Excel for Mac computes ENCODEURL, FILTERXML and EUROCONVERT, in each file form."""
    url = '("a b&c=d/é")'
    xml = '("<a><b>1</b><b>x</b></a>","//b")'
    return [
        Case("encodeurl", f"_xlfn.ENCODEURL{url}"),
        Case("encodeurl", f"ENCODEURL{url}"),
        Case("filterxml", f"_xlfn.FILTERXML{xml}"),
        Case("filterxml", f"FILTERXML{xml}"),
        Case("euroconvert", 'EUROCONVERT(1,"EUR","DEM")'),
        Case("euroconvert", '_xlfn.EUROCONVERT(1,"EUR","DEM")'),
        Case("control", "SUM(1,2)"),
        Case("control", "NOSUCHFUNCTION(1)"),
    ]


# Names of capture/functions_list.py that function_names leaves out: each reaches outside the
# workbook when computed, and a capture never computes such a function.
NAMES_LEFT_OUT = {
    "CALL": "loads a code library",
    "REGISTER.ID": "loads a code library",
    "RTD": "a real-time data server",
    "WEBSERVICE": "the network",
    "IMAGE": "fetches a URL",
    "STOCKHISTORY": "a network data service",
    "TRANSLATE": "a network service",
    **dict.fromkeys(
        (
            "CUBEKPIMEMBER",
            "CUBEMEMBER",
            "CUBEMEMBERPROPERTY",
            "CUBERANKEDMEMBER",
            "CUBESET",
            "CUBESETCOUNT",
            "CUBEVALUE",
        ),
        "a data connection",
    ),
}
# Calls for the names formula_bar did not call or Excel took no call of, and for the names Excel
# may not know: both file forms.
_NAME_CALLS = {
    "AVERAGEIFS": ["AVERAGEIFS($Z$1:$Z$2,$Z$1:$Z$2,1)"],
    "CELL": ['CELL("row",$Z$1)'],
    "ENCODEURL": ['_xlfn.ENCODEURL("a b")', 'ENCODEURL("a b")'],
    "EUROCONVERT": ['EUROCONVERT(1,"EUR","DEM")', '_xlfn.EUROCONVERT(1,"EUR","DEM")'],
    "FILTERXML": ['_xlfn.FILTERXML("<a>1</a>","//a")', 'FILTERXML("<a>1</a>","//a")'],
    "GETPIVOTDATA": ['GETPIVOTDATA("x",$Z$1)'],
    "HYPERLINK": ['HYPERLINK("#function_names!A1")'],
    "INFO": ['INFO("recalc")'],
    "JIS": ['JIS("a")', '_xlfn.JIS("a")'],
    "LET": ["_xlfn.LET(_xlpm.x,1,_xlpm.x)"],
    "MAXIFS": ["_xlfn.MAXIFS($Z$1:$Z$2,$Z$1:$Z$2,1)"],
    "MINIFS": ["_xlfn.MINIFS($Z$1:$Z$2,$Z$1:$Z$2,1)"],
    "ODDFPRICE": ["ODDFPRICE(1,1,1,1,1,1,1,1)"],
    "ODDFYIELD": ["ODDFYIELD(1,1,1,1,1,1,1,1)"],
    "ODDLPRICE": ["ODDLPRICE(1,1,1,1,1,1,1)"],
    "ODDLYIELD": ["ODDLYIELD(1,1,1,1,1,1,1)"],
    "SUMIFS": ["SUMIFS($Z$1:$Z$2,$Z$1:$Z$2,1)"],
}


def _formula_bar_calls() -> dict[str, str]:
    """Each function's first call that the formula_bar capture records Excel taking (file form)."""
    root = Path(__file__).resolve().parents[1] / "tests/captures"
    calls: dict[str, str] = {}
    for name in ("formula_bar.tsv", "formula_bar_ranges.tsv"):
        for line in (root / name).read_text(encoding="utf-8").split("\n"):
            parts = line.split("\t")
            if len(parts) != 3 or parts[0] != "function":
                continue
            typed, file = (ast.literal_eval(part) for part in parts[1:])
            if file != "REJECTED":
                calls.setdefault(typed[1 : typed.index("(")], file.replace("A1:A2", "$Z$1:$Z$2"))
    return calls


def function_names() -> list[Case]:
    """Whether Excel knows each name of capture/functions_list.py, called in a form it takes.

    Each call is the first the formula_bar capture records Excel taking (its file form), or one of
    ``_NAME_CALLS``; a name Excel may not know is written with and without ``_xlfn.``. The cell is
    TRUE when the call gives ``#NAME?``, FALSE otherwise. ``NAMES_LEFT_OUT`` are not called.
    """
    from capture.functions_list import FUNCTIONS

    taken = _formula_bar_calls()
    cases = []
    for name in FUNCTIONS:
        if name in NAMES_LEFT_OUT:
            continue
        for call in _NAME_CALLS.get(name) or [taken[name]]:
            cases.append(Case(name.lower(), f"IFERROR(ERROR.TYPE({call})=5,FALSE)"))
    return cases


_BARE_LEFT_OUT = {"SORT", "FILTER", "LET"}
"""Prefixed names whose bare call makes Excel refuse the file (``SORT``, ``FILTER``: ``REFUSED``
of ``capture/dynamic_suites.py``) or may (``LET``, whose bound names Excel refuses without
``_xlpm.``): a refused workbook gives no capture."""


def bare_names() -> list[Case]:
    """Each name Excel writes with a file prefix (``PREFIXES``), called without it.

    The call is the one ``function_names`` makes with the prefix, the outer name's prefix dropped
    (prefixes inside it, ``_xlfn.LAMBDA`` or ``_xlpm.``, stay). The cell is TRUE when the call gives
    ``#NAME?``. Written by openpyxl, so no formula has a cached value and the workbook asks for a
    full calculation on loading (``fullCalcOnLoad``). ``_BARE_LEFT_OUT`` and ``NAMES_LEFT_OUT``
    are not called.
    """
    from capture.functions_list import FUNCTIONS
    from xlrecalc._grammar._prefixes import PREFIXES

    taken = _formula_bar_calls()
    cases = []
    for name in sorted(PREFIXES):
        if name in _BARE_LEFT_OUT or name in NAMES_LEFT_OUT:
            continue
        prefixed = PREFIXES[name] + name + "("
        calls = _NAME_CALLS.get(name) or ([taken[name]] if name in FUNCTIONS else [])
        call = next(c for c in calls if c.startswith(prefixed))
        bare = name + "(" + call[len(prefixed) :]
        cases.append(Case(name.lower(), f"IFERROR(ERROR.TYPE({bare})=5,FALSE)"))
    return cases


def ties_tiny() -> list[Case]:
    """BINOM.INV and CRITBINOM where alpha equals a cumulative probability exactly, and complex
    functions of a text holding a subnormal number.

    ``BINOM.INV(TRUE,0.5,0.5)`` is 1 in ``distributions_family``, where the documented rule (the
    smallest count whose cumulative probability reaches alpha) gives 0: here each tie at
    one-half from 1 to 4 trials, given as a number, a logical and a text, and ties at other
    probabilities. Then ``IMREAL``, ``IMABS`` and ``IMLN`` of texts from the smallest subnormal to
    the smallest normal number (in texts only: a file holding a number below 1E-309 may be
    refused, as one holding such a literal in a formula is).
    """
    cases = []
    for n in (1, 2, 3, 4):
        cdf = 0.0
        for k in range(n):
            cdf += math.comb(n, k) / 2**n
            for fn in ("_xlfn.BINOM.INV", "CRITBINOM"):
                cases.append(Case("tie", f"{fn}({{1}},0.5,{{2}})", (float(n), cdf)))
    for trials in (True, "1", "2", 1.0):
        for fn in ("_xlfn.BINOM.INV", "CRITBINOM"):
            cases.append(Case("tie_kind", f"{fn}({{1}},0.5,0.5)", (trials,)))
    for n, p_, alpha in ((1, 0.25, 0.75), (2, 0.25, 0.5625), (3, 0.75, 0.015625), (1, 0.75, 0.25)):
        cases.append(Case("tie_p", "_xlfn.BINOM.INV({1},{2},{3})", (float(n), p_, alpha)))
    texts = (
        "5E-324",
        "4.9E-324",
        "1E-320",
        "1E-310",
        "2.2250738585072E-308",
        "2.2250738585073E-308",
    )
    for t in texts:
        for fn in ("IMREAL", "IMABS", "IMLN"):
            cases.append(Case("tiny", f"{fn}({{1}})", (t,)))
    return cases


_THREE_D_TABLE: dict[str, Input] = {
    "Z1": 1000.0,  # on the case sheet, inside a span that includes it
    **{f"Jan!A{r}": v for r, v in ((1, 1.0), (2, 2.0), (3, 3.0))},
    **{f"Feb!A{r}": v for r, v in ((1, 10.0), (2, 20.0), (3, 30.0))},
    **{f"Mar!A{r}": v for r, v in ((1, 100.0), (2, 200.0), (3, 300.0))},
    "Jan!B1": "x", "Jan!B2": True,
    "Feb!B1": 4.0, "Feb!B2": "5", "Feb!B3": False,
    "Mar!B2": 7.0, "Mar!B3": EMPTY_TEXT,
    "Feb!C2": NA,
    "Q 4!A1": 5000.0,
}  # fmt: skip
"""Sheets Jan, Feb, Mar and "Q 4" after the case sheet (no name that reads as a cell, which a span
would have to quote): numbers in A1:A3, mixed kinds in B1:B3 (text, a logical, a blank, a number
as text, an empty text), an error in C2."""


def _reference_calls(r: str, wide: str) -> list[str]:
    """Every function that takes a reference, called once with ``r`` (``wide``: two columns, for
    ``VLOOKUP`` and ``HLOOKUP``): the cases ``three_d`` and ``unions`` share."""
    return [
        f"SUM({r})", f"AVERAGE({r})", f"AVERAGEA({r})", f"COUNT({r})", f"COUNTA({r})",
        f"COUNTBLANK({r})", f"MAX({r})", f"MAXA({r})", f"MIN({r})", f"MINA({r})",
        f"PRODUCT({r})", f"STDEV({r})", f"_xlfn.STDEV.S({r})", f"_xlfn.STDEV.P({r})",
        f"STDEVA({r})", f"STDEVP({r})", f"STDEVPA({r})", f"VAR({r})", f"_xlfn.VAR.S({r})",
        f"_xlfn.VAR.P({r})", f"VARA({r})", f"VARP({r})", f"VARPA({r})", f"MEDIAN({r})",
        f"MODE({r})", f"LARGE({r},2)", f"SMALL({r},2)", f"RANK(20,{r})",
        f"PERCENTILE({r},0.5)", f"QUARTILE({r},1)", f"AVEDEV({r})", f"DEVSQ({r})",
        f"GEOMEAN({r})", f"HARMEAN({r})", f"KURT({r})", f"SKEW({r})", f"SUMSQ({r})",
        f"SUMPRODUCT({r})", f"SUBTOTAL(9,{r})", f"SUBTOTAL(109,{r})",
        f"_xlfn.AGGREGATE(9,0,{r})", f'_xlfn.CONCAT({r})', f'_xlfn.TEXTJOIN(",",TRUE,{r})',
        f'COUNTIF({r},">5")', f'SUMIF({r},">5")', f'AVERAGEIF({r},">5")',
        f'COUNTIFS({r},">5")', f'_xlfn.MAXIFS({r},{r},">5")', f"VLOOKUP(10,{wide},2,FALSE)",
        f"HLOOKUP(10,{wide},2,FALSE)", f"MATCH(20,{r},0)", f"INDEX({r},2)",
        f"INDEX({r},2,1)", f"LOOKUP(20,{r})", f"_xlfn.XLOOKUP(20,{r},{r})", f"ROWS({r})",
        f"COLUMNS({r})", f"ROW({r})", f"COLUMN({r})", f"AREAS({r})", f"_xlfn.SHEETS({r})",
        f"_xlfn.SHEET({r})", f"ISREF({r})", f"N({r})", f"T({r})", f'CELL("address",{r})',
        f"ISBLANK({r})", f"_xlfn.FORMULATEXT({r})", f"OFFSET({r},0,0)", f"SUM(OFFSET({r},0,0))",
    ]  # fmt: skip


def three_d() -> list[Case]:
    """3-D references (``Jan:Mar!A1:A3``): every function that takes a reference, then the forms.

    Each function is called once over the numbers of three sheets; the aggregates also over the
    mixed kinds and over the error. Then the span reversed, one sheet, one cell, a whole column,
    a span holding the formula's own sheet, a quoted span, a 3-D reference in arithmetic, under
    ``IF`` and among other arguments.
    """
    r, mixed, err = "Jan:Mar!A1:A3", "Jan:Mar!B1:B3", "Jan:Mar!C1:C3"
    calls = _reference_calls(r, "Jan:Mar!A1:B3")
    cases = [Case("function", c) for c in calls]
    for fn in ("SUM", "COUNT", "COUNTA", "AVERAGEA", "MAXA", "MINA", "PRODUCT"):
        cases.append(Case("mixed", f"{fn}({mixed})"))
    for fn in ("SUM", "COUNT", "COUNTA", "MAX"):
        cases.append(Case("error", f"{fn}({err})"))
    forms = [
        "SUM(Mar:Jan!A1:A3)", "SUM(Jan:Jan!A1:A3)", "SUM(Feb:Mar!A2)", "SUM(Jan:Mar!A:A)",
        "SUM(cases:Feb!Z1)", "SUM('Feb:Q 4'!A1)", "COUNT('Jan:Q 4'!A1:A3)", "Jan:Mar!A1+1",
        "-Jan:Mar!A1", "Jan:Mar!A1", "IF(TRUE,Jan:Mar!A1)", "SUM(IF(TRUE,Jan:Mar!A1:A3))",
        "SUM(Jan:Mar!A1,Jan!A2,5)", "SUM(Jan:Mar!A1:A3)/COUNT(Jan:Mar!A1:A3)",
        "SUM(Jan:Mar!A1:A3,Jan:Mar!A1:A3)", "MAX(Feb:Mar!A1:A3)-MIN(Jan:Feb!A1:A3)",
    ]  # fmt: skip
    cases += [Case("form", f) for f in forms]
    return cases


_UNIONS_TABLE: dict[str, Input] = {
    **{f"X{r}": float(r) for r in (1, 2, 3)},
    **{f"Y{r}": t for r, t in ((1, "a"), (2, "b"), (3, "c"))},
    **{f"Z{r}": 10.0 * r for r in (1, 2, 3)},
    **{f"AA{r}": t for r, t in ((1, "d"), (2, "e"), (3, "f"))},
    **{f"AB{r}": 100.0 * r for r in (1, 2, 3)},
    "AC1": "x", "AC2": True,
    "AD1": 4.0, "AD2": "5", "AD3": False,
    "AE2": NA,
    **{k: v for k, v in _THREE_D_TABLE.items() if k[:4] in ("Jan!", "Feb!", "Mar!")},
}  # fmt: skip
"""The case sheet's areas, right of the formulas: numbers in X1:X3, Z1:Z3 and AB1:AB3, texts in
Y1:Y3 and AA1:AA3, mixed kinds in AC1:AD3 (a text, a logical, a blank, a number, a number as
text, a logical), an error in AE2; and sheets Jan, Feb and Mar of ``three_d``."""


def unions() -> list[Case]:
    """Unions of references (``(X1:X3,Z1:Z3)``): every function ``three_d`` calls, then the forms.

    Each function is called once with a union of two areas of one column each; the aggregates
    also over mixed kinds and over an error. Then overlapping areas, single cells, three areas,
    nested unions, ``INDEX`` with an area number, ``AREAS``, ``ROWS`` and ``COLUMNS``, criteria
    functions, a union in an operator, under ``IF`` and ``CHOOSE``, in array arithmetic, among
    other arguments, intersected, as a formula's result, over whole columns, across sheets and
    of 3-D references.
    """
    u = "(X1:X3,Z1:Z3)"
    cases = [Case("function", c) for c in _reference_calls(u, "(X1:Y3,Z1:AA3)")]
    for fn in ("SUM", "COUNT", "COUNTA", "AVERAGEA", "MAXA", "MINA", "PRODUCT"):
        cases.append(Case("mixed", f"{fn}((AC1:AC3,AD1:AD3))"))
    for fn in ("SUM", "COUNT", "COUNTA", "MAX"):
        cases.append(Case("error", f"{fn}((X1:X3,AE1:AE3))"))
    t, nested = "(X1:X3,Z1:Z3,AB1:AB3)", "((X1:X3,Z1:Z3),AB1:AB3)"
    forms = {
        "overlap": [
            "SUM((X1:X2,X2:X3))", "COUNT((X1:X2,X2:X3))", "AVERAGE((X1:X2,X2:X3))",
            "LARGE((X1:X2,X2:X3),2)", "SMALL((X1:X2,X2:X3),3)", "RANK(2,(X1:X2,X2:X3))",
            "_xlfn.CONCAT((X1:X2,X2:X3))", "SUM((X1:X3,X1:X3))", "AREAS((X1:X3,X1:X3))",
            "MEDIAN((X1:X2,X2:X3))",
        ],
        "cells": [
            "SUM((X1,Z2))", "SUM((X1,Z2,AB3))", "COUNT((X1,X1))", "MAX((X1,AB3))",
            "AREAS((X1,Z1))", "ISREF((X1,Z1))", "ROWS((X1,X1))", "N((X1,Z1))",
        ],
        "three": [
            f"SUM({t})", f"COUNT({t})", f"AREAS({t})", f"LARGE({t},4)", f"MEDIAN({t})",
            f"INDEX({t},1,1,3)", f"_xlfn.TEXTJOIN(\"-\",TRUE,{t})",
        ],
        "nested": [
            f"SUM({nested})", f"AREAS({nested})", f"INDEX({nested},2,1,3)",
            "AREAS((X1:X3,(Z1:Z3,AB1:AB3)))", "SUM((X1:X3,(Z1:Z3,AB1:AB3)))",
            "SUM(((X1:X3)))", "AREAS(((X1:X3)))",
        ],
        "index": [
            f"INDEX({u},2,1,1)", f"INDEX({u},2,1,2)", f"INDEX({u},3,1,2)", f"INDEX({u},1,1,3)",
            f"INDEX({u},1,1,0)", f"INDEX({u},2,,2)", f"INDEX({u},4,1,2)", f"INDEX({u},1,2,2)",
            f"INDEX({u},2,1,1.9)", f'INDEX({u},2,1,"2")', f"INDEX({u},2,1,TRUE)",
            f"INDEX({u},2,1,-1)", f"SUM(INDEX({u},0,1,2))", f"SUM(INDEX({u},0,0,2))",
            f"ROW(INDEX({u},2,1,2))", f'CELL("address",INDEX({u},2,1,2))',
            f"AREAS(INDEX({u},1,1,2))", "INDEX((X1:Y3,Z1:AA3),2,2,2)",
            "SUM(INDEX((X1:X3,Z1:Z3),0,1,2):AB3)",
        ],
        "shape": [
            "COLUMNS((X1:Y3,Z1:Z3))", "ROWS((X1:X3,Z1:Z3,AB1:AB3))", "ROW((X2,Z3))",
            "COLUMN((X2,Z3))", "AREAS(X1:X3)",
        ],
        "criteria": [
            'COUNTIF((X1,Z1),">0")', 'SUMIF(X1:X3,">1",(Z1:Z3,AB1:AB3))',
            'SUMIFS(X1:X3,(Z1:Z3,AB1:AB3),">1")', 'SUMPRODUCT((X1:X3,Z1:Z3)*1)',
        ],
        "operator": [
            "(X1,Z1)+1", "-(X1,Z1)", '(X1:X3,Z1:Z3)&""', "(X1,Z1)=1", "(X1:X3,Z1:Z3)",
            "(X1,Z1)", "SUM((X1:X3,Z1:Z3) X2:Z2)", "SUM((X1,Z2):X3)", "X1+(X1,Z1)",
        ],
        "context": [
            f"IF(TRUE,{u})", f"SUM(IF(TRUE,{u}))", "SUM(IF(FALSE,1,(X1,Z1)))",
            f"SUM(CHOOSE(2,X1,{u}))", f"SUM({u}*1)", f"SUM({u}+0)", f"MAX(IF({u}>5,1))",
            f"SUM({u},5,X2)", f"SUM({u},{u})", f"SUM({u})/COUNT({u})", f"ISERROR({u})",
            "SUM(OFFSET((X1,Z1),1,0))",
        ],
        "column": ["SUM((X:X,Z:Z))", "COUNT((X:X,AB1))", "AREAS((X:X,Z:Z))"],
        "sheets": [
            "SUM((Jan!A1:A3,Jan!B1:B3))", "COUNT((Jan!A1:A3,Jan!B1:B3))",
            "AREAS((Jan!A1:A3,Jan!B1:B3))", "SUM((Jan!A1,Feb!A1))", "COUNT((Jan!A1,Feb!A1))",
            "AREAS((Jan!A1,Feb!A1))", "(Jan!A1,Feb!A1)", "SUM((Jan!A1,X1))", "SUM((X1,Jan!A1))",
        ],
        "three_d": [
            "SUM((Jan:Mar!A1,Jan:Mar!A2))", "SUM((Jan:Mar!A1,X1))", "AREAS((Jan:Mar!A1,X1))",
            "COUNT((Jan:Feb!A1:A3,Mar!A1))",
        ],
    }  # fmt: skip
    for tag, formulas in forms.items():
        cases += [Case(tag, f) for f in formulas]
    return cases


_THREE_D_SNAP_TABLE: dict[str, Input] = {
    "Jan!A1": 3.96, "Feb!A1": -5.6, "Mar!A1": 1.64,
    "Jan!B1": 0.1, "Feb!B1": 0.2, "Mar!B1": -0.3,
    "X1": 3.96, "X2": -5.6, "X3": 1.64,
    "Y1": 0.1, "Y2": 0.2, "Y3": -0.3,
}  # fmt: skip
"""Numbers whose sum cancels to a residue of a few units in the last place, once on three sheets
(``A1`` and ``B1`` of Jan, Feb and Mar) and once down one column of the case sheet."""


def three_d_snap() -> list[Case]:
    """Whether a 3-D ``SUM`` snaps cancellation as ``SUM`` over one range does (capture
    ``dyn_cancel``): the same three numbers as a 3-D reference, as three arguments, as one range,
    as a union, added by operators, and under a last ``+``."""
    forms = [
        "SUM(Jan:Mar!A1)", "SUM(Jan!A1,Feb!A1,Mar!A1)", "SUM(X1:X3)", "SUM((X1,X2,X3))",
        "Jan!A1+Feb!A1+Mar!A1", "SUM(Jan:Feb!A1,Mar!A1)", "SUM(Jan:Mar!A1)+0",
        "0+SUM(Jan:Mar!A1)", "SUM(Jan:Mar!B1)", "SUM(Jan!B1,Feb!B1,Mar!B1)", "SUM(Y1:Y3)",
        "Jan!B1+Feb!B1+Mar!B1", "SUM(Jan:Mar!A1:B1)", "SUM(Jan:Mar!A1,Jan:Mar!B1)",
    ]  # fmt: skip
    return [Case("form", f) for f in forms]


def _regression_blocks() -> dict[str, list[list[Input]]]:
    """The data of ``linest_multi``: name -> columns (y first, then the x columns)."""
    rng = random.Random(20261125)

    def ints(n: int, lo: int = -20, hi: int = 20) -> list[float]:
        return [float(rng.randint(lo, hi)) for _ in range(n)]

    def noisy(xs: list[list[float]], coef: list[float], base: float) -> list[float]:
        return [
            base + sum(c * x[i] for c, x in zip(coef, xs, strict=True)) + rng.randint(-8, 8) / 4
            for i in range(len(xs[0]))
        ]

    x = [ints(10) for _ in range(5)]
    blocks: dict[str, list[list[Input]]] = {"base": [noisy(x, [2, -1, 0.5, 3, -2], 3.0), *x]}
    a, b = ints(10), ints(10)
    exact = {
        "dup": [a, a, b],  # the second column repeats the first
        "sum": [a, b, [p + q for p, q in zip(a, b, strict=True)]],  # the third is the sum
        "scaled": [a, [2 * p for p in a], b],  # the second is twice the first
        "constant": [a, [5.0] * 10, b],  # the second is a constant: the intercept's column
        "zero": [a, [0.0] * 10, b],  # the second is all zero
        "first_dup": [a, b, a],  # the third repeats the first
    }
    for name, cols in exact.items():
        blocks[name] = [noisy([a, b], [1.5, -2], 4.0), *cols]
    for e in (6, 9, 12, 14):
        jitter = [rng.choice((-1.0, 1.0)) * 10.0**-e for _ in range(10)]
        near = [p + q + j for p, q, j in zip(a, b, jitter, strict=True)]
        blocks[f"near{e}"] = [noisy([a, b], [1.5, -2], 4.0), a, b, near]
    w = [ints(3) for _ in range(4)]
    blocks["wide"] = [[1.0, 4.0, 2.5], *w]  # more columns than rows
    s = [ints(4) for _ in range(3)]
    blocks["square"] = [noisy(s, [1, 2, 3], 1.0), *s]  # as many rows as unknowns
    k = [ints(5) for _ in range(2)]
    yk = noisy(k, [1, 1], 0.0)
    for name, (col, row, value) in {
        "x_blank": (1, 2, None), "x_text": (1, 2, "a"), "x_numtext": (2, 3, "5"),
        "x_logical": (2, 0, True), "y_blank": (0, 1, None), "y_text": (0, 4, "b"),
    }.items():  # fmt: skip
        cols: list[list[Input]] = [list(yk), list(k[0]), list(k[1])]
        cols[col][row] = value
        blocks[name] = cols
    g = [ints(10, 1, 9) for _ in range(3)]
    blocks["pos"] = [
        [round(2.0 * 1.1 ** g[0][i] * 0.9 ** g[1][i] * 1.05 ** g[2][i], 6) for i in range(10)],
        *g,
    ]
    blocks["pos_sum"] = [
        blocks["pos"][0],
        g[0],
        g[1],
        [p + q for p, q in zip(g[0], g[1], strict=True)],
    ]
    blocks["new"] = [ints(4) for _ in range(3)]  # new x values: four rows, three columns
    return blocks


def _regression_layout() -> tuple[dict[str, Input], dict[str, list[str]]]:
    """The blocks side by side from column AA, a column between: cells, and name -> the
    ranges of its columns."""
    cells: dict[str, Input] = {}
    ranges: dict[str, list[str]] = {}
    col = 27
    for name, cols in _regression_blocks().items():
        ranges[name] = []
        for values in cols:
            letter = _letters(col)
            ranges[name].append(f"{letter}1:{letter}{len(values)}")
            for r, v in enumerate(values, 1):
                if v is not None:
                    cells[f"{letter}{r}"] = v
            col += 1
        col += 1
    base = _regression_blocks()["base"]
    for r, values in enumerate(base[:3], 20):  # y and two x columns of base as rows 20 to 22
        for c, v in enumerate(values, 27):
            cells[f"{_letters(c)}{r}"] = v
    ranges["rows"] = ["AA20:AJ20", "AA21:AJ22"]
    return cells, ranges


def _span(ranges: list[str]) -> str:
    """One range over adjacent columns: ``AB1:AB10`` .. ``AD1:AD10`` -> ``AB1:AD10``."""
    return ranges[0].split(":")[0] + ":" + ranges[-1].split(":")[1]


def linest_multi() -> list[Case]:
    """LINEST and LOGEST with several x columns, then TREND and GROWTH.

    Every cell of the result, read by ``INDEX``: with and without the constant, with the
    statistics, over 2 to 5 well-conditioned columns, over columns that are exactly collinear (a
    repeated, summed, scaled, constant or zero column), nearly collinear (a sum off by 1E-6 to
    1E-14), more columns than rows, as many rows as unknowns, x given in rows, and blanks, text and
    logicals in the inputs; without the statistics; then TREND and GROWTH of the fit and of new x
    values.
    """
    _, ranges = _regression_layout()
    cases: list[Case] = []

    def full(tag: str, fn: str, y: str, x: str, k: int, const: str) -> None:
        for r in range(1, 6):
            for c in range(1, k + 2):
                cases.append(Case(tag, f"INDEX({fn}({y},{x},{const},TRUE),{r},{c})"))

    base = ranges["base"]
    for k in (2, 3, 4, 5):
        for const in ("TRUE", "FALSE"):
            full("base", "LINEST", base[0], _span(base[1 : k + 1]), k, const)
    for name in ("dup", "sum", "scaled", "constant", "zero", "first_dup"):
        for const in ("TRUE", "FALSE"):
            full(name, "LINEST", ranges[name][0], _span(ranges[name][1:]), 3, const)
    for e in (6, 9, 12, 14):
        name = f"near{e}"
        for const in ("TRUE", "FALSE"):
            full(name, "LINEST", ranges[name][0], _span(ranges[name][1:]), 3, const)
    for const in ("TRUE", "FALSE"):
        full("wide", "LINEST", ranges["wide"][0], _span(ranges["wide"][1:]), 4, const)
        full("square", "LINEST", ranges["square"][0], _span(ranges["square"][1:]), 3, const)
    for const in ("TRUE", "FALSE"):
        full("rows", "LINEST", ranges["rows"][0], ranges["rows"][1], 2, const)
    for name in ("x_blank", "x_text", "x_numtext", "x_logical", "y_blank", "y_text"):
        cases.append(
            Case("kinds", f"INDEX(LINEST({ranges[name][0]},{_span(ranges[name][1:])}),1,1)")
        )
    x3 = _span(base[1:4])
    for const in ("TRUE", "FALSE"):
        for c in range(1, 5):
            cases.append(Case("nostats", f"INDEX(LINEST({base[0]},{x3},{const},FALSE),1,{c})"))
            cases.append(Case("nostats", f"INDEX(LINEST({base[0]},{x3},{const}),1,{c})"))
    pos = ranges["pos"]
    for const in ("TRUE", "FALSE"):
        full("logest", "LOGEST", pos[0], _span(pos[1:3]), 2, const)
        full("logest", "LOGEST", pos[0], _span(pos[1:]), 3, const)
        full("logest_sum", "LOGEST", ranges["pos_sum"][0], _span(ranges["pos_sum"][1:]), 3, const)
    new = _span(ranges["new"])
    for fn, block in (("TREND", base), ("GROWTH", pos)):
        for const in ("TRUE", "FALSE"):
            for i in range(1, 5):
                cases.append(
                    Case(
                        fn.lower(), f"INDEX({fn}({block[0]},{_span(block[1:4])},{new},{const}),{i})"
                    )
                )
            for i in (1, 5, 10):
                cases.append(
                    Case(fn.lower(), f"INDEX({fn}({block[0]},{_span(block[1:4])},,{const}),{i})")
                )
        cases.append(Case(fn.lower(), f"INDEX({fn}({block[0]},{_span(block[1:3])},{new}),1)"))
    for i in (1, 4):
        cases.append(
            Case(
                "trend_sum",
                f"INDEX(TREND({ranges['sum'][0]},{_span(ranges['sum'][1:])},{new}),{i})",
            )
        )
    return cases


def _ill_columns() -> list[list[float]]:
    """``linest_ill``'s data, y first: 300 days, 11 month dummies (December left out), a date
    serial near 37,000, a temperature and its square; the date beside the constant makes the
    fit ill-conditioned."""
    rng = random.Random(20261125)
    n = 300
    dates = [float(37000 + i) for i in range(n)]
    months = [(i * 12) // n for i in range(n)]  # 0..11, 25 days each
    temps = [float(rng.randint(30, 95)) for _ in range(n)]
    dummies = [[1.0 if m == j else 0.0 for m in months] for j in range(11)]
    effects = [rng.randint(-3000, 3000) for _ in range(11)]
    y = [
        round(
            5e5
            - 9.5 * dates[i]
            + sum(e * d[i] for e, d in zip(effects, dummies, strict=True))
            + 250.0 * temps[i]
            - 1.75 * temps[i] ** 2
            + rng.uniform(-500.0, 500.0),
            2,
        )
        for i in range(n)
    ]
    return [y, *dummies, dates, temps, [t * t for t in temps]]


def _ill_layout() -> dict[str, Input]:
    """The columns from AA, rows 1 to 300."""
    return {
        f"{_letters(27 + j)}{r}": v
        for j, col in enumerate(_ill_columns())
        for r, v in enumerate(col, 1)
    }


def linest_ill() -> list[Case]:
    """LINEST over an ill-conditioned fit (14 x columns, a date serial beside the constant),
    with and without the constant: every coefficient, then r2, sey, F, df, ssreg and ssresid."""
    y, x = "AA1:AA300", f"AB1:{_letters(27 + 14)}300"
    cases = []
    for const in ("TRUE", "FALSE"):
        for c in range(1, 16):
            cases.append(Case("coef", f"INDEX(LINEST({y},{x},{const},TRUE),1,{c})"))
        for r, c in ((3, 1), (3, 2), (4, 1), (4, 2), (5, 1), (5, 2)):
            cases.append(Case("stats", f"INDEX(LINEST({y},{x},{const},TRUE),{r},{c})"))
    return cases


SHIFT_SCALES = (1e-3, 1e-4, 1e-8, 1e-9)
"""``linest_shift``: the scales of the small independent column beside a dropped one."""


def _shift_blocks() -> dict[str, list[list[float]]]:
    """The data of ``linest_shift``: name -> columns (y first, then the x columns)."""
    ill = _ill_columns()
    y, x = ill[0], ill[1:]
    blocks: dict[str, list[list[float]]] = {}
    for name, start in (("shift6", 1e6), ("shift8", 1e8)):  # the date serial moved
        dates = [start + i for i in range(len(y))]
        blocks[name] = [y, *x[:11], dates, *x[12:]]
    order = list(range(14))
    random.Random(20261126).shuffle(order)
    blocks["permuted"] = [y, *(x[j] for j in order)]
    rng = random.Random(20261126)

    def ints(n: int) -> list[float]:
        return [float(rng.randint(-20, 20)) for _ in range(n)]

    for data in (1, 2):  # identical columns at several positions
        a, b, c = ints(10), ints(10), ints(10)
        yv = [
            1.5 * p - 2 * q + 0.5 * r + rng.randint(-8, 8) / 4
            for p, q, r in zip(a, b, c, strict=True)
        ]
        for tag, cols in {
            "aab": [a, a, b], "aba": [a, b, a], "baa": [b, a, a], "abb": [a, b, b],
            "abca": [a, b, c, a], "abac": [a, b, a, c], "caba": [c, a, b, a], "aabb": [a, a, b, b],
        }.items():  # fmt: skip
            blocks[f"dup{data}_{tag}"] = [yv, *cols]
    for n, k in ((3, 4), (3, 5), (4, 5), (4, 6)):  # more columns than rows
        blocks[f"wide{n}x{k}"] = [ints(n) for _ in range(k + 1)]
    a, b, c = ints(10), ints(10), ints(10)
    jitter = [rng.choice((-1.0, 1.0)) * 1e-6 for _ in range(10)]
    near = [p + q + j for p, q, j in zip(a, b, jitter, strict=True)]  # dropped: 1E-6 off a sum
    yv = [
        1.5 * p - 2 * q + 0.75 * r + rng.randint(-8, 8) / 4 for p, q, r in zip(a, b, c, strict=True)
    ]
    for e, scale in enumerate(SHIFT_SCALES):
        small = [scale * r for r in c]
        blocks[f"small{e}_after"] = [yv, a, b, near, small]
        blocks[f"small{e}_first"] = [yv, small, a, b, near]
    return blocks


def _shift_layout() -> tuple[dict[str, Input], dict[str, list[str]]]:
    """The blocks side by side from column AA, a column between: cells, and name -> the ranges
    of its columns."""
    cells: dict[str, Input] = {}
    ranges: dict[str, list[str]] = {}
    col = 27
    for name, cols in _shift_blocks().items():
        ranges[name] = []
        for values in cols:
            letter = _letters(col)
            ranges[name].append(f"{letter}1:{letter}{len(values)}")
            for r, v in enumerate(values, 1):
                cells[f"{letter}{r}"] = v
            col += 1
        col += 1
    return cells, ranges


def linest_shift() -> list[Case]:
    """LINEST over shifted, permuted, repeated, wide and mixed-scale columns.

    ``linest_ill``'s fit with the date serial moved to 1E6 and 1E8 and with its columns
    permuted (every coefficient, then r2, sey, F, df, ssreg and ssresid); identical columns at
    several positions (the standard errors: a dropped column's is 0); more columns than rows (the
    coefficients); and a column 1E-6 off the sum of two others beside an independent column
    scaled by 1E-3 to 1E-9, given after or before them (the coefficients, the standard errors and
    df), all with and without the constant.
    """
    _, ranges = _shift_layout()
    cases: list[Case] = []

    def call(name: str, const: str) -> str:
        cols = ranges[name]
        return f"LINEST({cols[0]},{_span(cols[1:])},{const},TRUE)"

    for name, consts in (
        ("shift6", ("TRUE",)),
        ("shift8", ("TRUE",)),
        ("permuted", ("TRUE", "FALSE")),
    ):
        for const in consts:
            for c in range(1, 16):
                cases.append(Case("ill", f"INDEX({call(name, const)},1,{c})"))
            for r, c in ((3, 1), (3, 2), (4, 1), (4, 2), (5, 1), (5, 2)):
                cases.append(Case("ill", f"INDEX({call(name, const)},{r},{c})"))
    for name, cols in ranges.items():
        k = len(cols) - 1
        for const in ("TRUE", "FALSE"):
            if name.startswith("dup"):
                for c in range(1, k + 1):
                    cases.append(Case("dup", f"INDEX({call(name, const)},2,{c})"))
            elif name.startswith("wide"):
                for c in range(1, k + 2):
                    cases.append(Case("wide", f"INDEX({call(name, const)},1,{c})"))
            elif name.startswith("small"):
                for r in (1, 2):
                    for c in range(1, k + (2 if const == "TRUE" or r == 1 else 1)):
                        cases.append(Case("scale", f"INDEX({call(name, const)},{r},{c})"))
                cases.append(Case("scale", f"INDEX({call(name, const)},4,2)"))
    return cases


_ERROR_TEXT_CODES = {"AA": "#N/A", "AB": "#DIV/0!", "AC": "#CALC!"}
"""``error_text``: the column of each code."""


def _error_text_table() -> dict[str, Input]:
    """Per code, a column: rows 1 and 2 the text and the error, rows 4 and 5 the error and the
    text, rows 7 to 11 ``"b"``, the text, 2, the error and ``"a"``. A file cannot hold ``#CALC!``
    as a plain error (Excel refuses to open it), so ``FILTER(1,FALSE)`` makes that one."""
    errors: dict[str, Input] = {
        "#N/A": NA,
        "#DIV/0!": ErrorValue.DIV0,
        "#CALC!": FormulaInput("=_xlfn._xlws.FILTER(1,FALSE)"),
    }
    cells: dict[str, Input] = {}
    for col, code in _ERROR_TEXT_CODES.items():
        error = errors[code]
        for row, value in ((1, code), (2, error), (4, error), (5, code), (7, "b"), (8, code),
                           (9, 2.0), (10, error), (11, "a")):  # fmt: skip
            cells[f"{col}{row}"] = value
    for row, code in enumerate(_CRITERION_CODES, 1):
        cells[f"AE{row}"] = code
    for row, value in _criterion_errors().items():
        cells[f"AF{row}"] = value
    return cells


_CRITERION_CODES = (
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA",
    "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#EXTERNAL!",
    "#UNKNOWN!", "#PYTHON!", "#TIMEOUT!",
)  # fmt: skip
"""``error_text``: the codes the criterion block covers, the 17 texts of Excel's errors and
``#EXTERNAL!``, one row each in columns AE (its text) and AF (its error, where a cell can hold
it)."""


def _criterion_errors() -> dict[int, Input]:
    """Column AF: the seven legacy errors as plain values and ``#CALC!`` from ``FILTER(1,FALSE)``;
    the other newer codes have no form a cell of this layout can hold (a formula here is a legacy
    one, which does not spill), so their rows stay empty."""
    cells: dict[int, Input] = {
        row: ErrorValue(code) for row, code in enumerate(_CRITERION_CODES[:7], 1)
    }
    cells[10] = FormulaInput("=_xlfn._xlws.FILTER(1,FALSE)")
    return cells


def error_text() -> list[Case]:
    """The text of an error code (``"#N/A"``, ``"#DIV/0!"``, ``"#CALC!"``) against the error itself.

    Per code: ``=`` both ways and with the literal text, ``EXACT``, ``UNIQUE`` of the two (rows,
    and each element), ``MATCH`` and ``XLOOKUP`` in exact mode for the text cell, the literal text
    and the error, ``COUNTIF`` and ``COUNTIFS`` with the text and with the error as the criterion,
    ``SORT`` (both orders) and ``SORTBY`` of a column mixing both with other text and a number,
    ``COUNTA``, ``ISTEXT``, ``ISERROR``, ``ISERR``, ``ISNA`` and ``TYPE``.
    """
    cases: list[Case] = []
    for col, code in _ERROR_TEXT_CODES.items():
        t, e = f"${col}$1", f"${col}$2"
        lit = '"' + code + '"'
        te, et, mixed = f"${col}$1:${col}$2", f"${col}$4:${col}$5", f"${col}$7:${col}$11"
        tag = code.strip("#!?/").lower().replace("/", "")

        def add(kind: str, formula: str, tag: str = tag) -> None:
            cases.append(Case(f"{tag}_{kind}", formula))

        for a, b in ((t, e), (e, t), (t, t), (e, e), (t, lit), (e, lit), (lit, e)):
            add("eq", f"{a}={b}")
        add("eq", f"{t}<>{e}")
        for a, b in ((t, e), (e, t), (t, lit), (e, lit)):
            add("exact", f"EXACT({a},{b})")
        for r in (te, et):
            add("unique", f"ROWS(_xlfn.UNIQUE({r}))")
            for k in (1, 2):
                add("unique", f"INDEX(_xlfn.UNIQUE({r}),{k})")
        for key in (t, lit, e):
            for r in (te, et):
                add("match", f"MATCH({key},{r},0)")
                add("xlookup", f'_xlfn.XLOOKUP({key},{r},{{"first";"second"}},"none")')
        for crit in (t, lit, e, f'"="&{lit}', f'"<>"&{lit}'):
            add("countif", f"COUNTIF({te},{crit})")
            add("countif", f"COUNTIF({mixed},{crit})")
            add("countifs", f"COUNTIFS({te},{crit})")
        for k in range(1, 6):
            add("sort", f"INDEX(_xlfn._xlws.SORT({mixed}),{k})")
            add("sort", f"INDEX(_xlfn._xlws.SORT({mixed},,-1),{k})")
            add("sortby", f"INDEX(_xlfn.SORTBY({mixed},{mixed}),{k})")
        add("counta", f"COUNTA({te})")
        add("counta", f"COUNTA({mixed})")
        for fn in ("ISTEXT", "ISERROR", "ISERR", "ISNA", "TYPE"):
            add("is", f"{fn}({t})")
            add("is", f"{fn}({e})")
    for formula in _CALC_SOURCES:  # which formulas give #CALC! in a cell without a spill
        cases.append(Case("calc_source", formula))
        cases.append(Case("calc_source", f"ERROR.TYPE({formula})"))
    for col in _ERROR_TEXT_CODES:  # the error each column holds, while the workbook is open
        cases.append(Case("cell_error", f"ERROR.TYPE(${col}$2)"))
        cases.append(Case("cell_error", f"${col}$2"))
    for (
        col,
        code,
    ) in _ERROR_TEXT_CODES.items():  # each criterion over the text alone, the error alone
        lit = '"' + code + '"'
        for crit in (f"${col}$1", lit, f"${col}$2", f'"<>"&{lit}'):
            cases.append(Case("countif_one", f"COUNTIF(${col}$1,{crit})"))
            cases.append(Case("countif_one", f"COUNTIF(${col}$2,{crit})"))
    errors = _criterion_errors()
    for row in errors:  # the error each AF cell holds, while the workbook is open
        cases.append(Case("crit_cell", f"ERROR.TYPE($AF${row})"))
    for row, code in enumerate(_CRITERION_CODES, 1):
        lit = '"' + code + '"'
        cells = [f"$AE${row}"] + ([f"$AF${row}"] if row in errors else [])
        for cell in cells:  # each criterion of every code over its text alone, its error alone
            for crit in (lit, f'"="&{lit}', f'"<>"&{lit}'):
                cases.append(Case("crit_code", f"COUNTIF({cell},{crit})"))
            cases.append(Case("crit_code", f"COUNTIFS({cell},{lit})"))
        if row > 7:  # a newer code's criterion over a #VALUE!, as a file holds the newer errors
            cases.append(Case("crit_value", f"COUNTIF($AF$3,{lit})"))
    for row in (7, 9, 10):  # a criterion in lower case
        lit = '"' + _CRITERION_CODES[row - 1].lower() + '"'
        for cell in [f"$AE${row}"] + ([f"$AF${row}"] if row in errors else []):
            cases.append(Case("crit_case", f"COUNTIF({cell},{lit})"))
    return cases


_CALC_SOURCES = (
    "_xlfn._xlws.FILTER(1,FALSE)",
    "_xlfn._xlws.FILTER({1},{FALSE})",
    "_xlfn._xlws.FILTER({1;2},{FALSE;FALSE})",
    "_xlfn.SEQUENCE(0)",
    "_xlfn.LAMBDA(_xlpm.x,_xlpm.x)",
    "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.x,_xlpm.x),_xlpm.f)",
    "INDEX(_xlfn._xlws.FILTER({1;2},{FALSE;FALSE}),1)",
    "_xlfn.UNIQUE(_xlfn._xlws.FILTER({1;2},{FALSE;FALSE}))",
)
"""``error_text``: formulas that might give ``#CALC!`` in a legacy cell, read as they are and by
``ERROR.TYPE`` (14 for ``#CALC!``)."""


def encodeurl() -> list[Case]:
    """ENCODEURL over every code from 1 to 127, characters beyond, texts, other values, long text.

    Excel for Mac does not know the function (``mac_gaps``): its capture is ``#NAME?`` in every
    row, and Excel for Windows' capture gives the values.
    """
    call = "_xlfn.ENCODEURL"
    cases = [Case("ascii", f"{call}(CHAR({{1}}))", (float(n),)) for n in range(1, 128)]
    for n in (128, 159, 160, 169, 233, 255, 256, 0x20AC, 0x4E2D, 0xFFFD, 0x1F600):
        cases.append(Case("beyond", f"{call}(_xlfn.UNICHAR({{1}}))", (float(n),)))
    for text in (
        "a b",
        "a+b",
        "100%",
        "%20",
        "a/b?c=d&e=f#g",
        "https://example.com/a b?q=1&r=é",
        "naïve café",
        "  ",
        "日本語",
        "a\nb",
    ):
        cases.append(Case("text", f"{call}({{1}})", (text,)))
    for value in (1.0, -2.5, 0.1, 1e20, 1e-7, 123456789012345.0, True, False, NA, None, EMPTY_TEXT):
        cases.append(Case("value", f"{call}({{1}})", (value,)))
    cases += [
        Case("value", f"{call}(1/0)"),
        Case("value", f"{call}(0.1+0.2)"),
        Case("value", f'{call}("")'),
        Case("value", f"{call}({{1}}:{{2}})", ("a", "b")),
        Case("value", f'{call}({{"a b","c"}})'),
        Case("length", f'LEN({call}(REPT("a",32767)))'),
        Case("length", f'LEN({call}(REPT(" ",10922)))'),
        Case("length", f'LEN({call}(REPT(" ",10923)))'),
        Case("length", f'LEN({call}(REPT("é",5461)))'),
        Case("length", f'LEN({call}(REPT("é",5462)))'),
        Case("length", f"LEN({call}(REPT(_xlfn.UNICHAR(128512),2730)))"),
        Case("length", f"LEN({call}(REPT(_xlfn.UNICHAR(128512),2731)))"),
    ]
    # A short argument with a long result tells a limit on the argument from one on the result:
    # results of 32,766 and 32,767 characters from arguments far shorter, and a long argument
    # that encodes to itself.
    for text in (
        'REPT(" ",10921)&"aaa"',
        'REPT(" ",10922)&"a"',
        'REPT("é",5461)&"a"',
        'REPT(_xlfn.UNICHAR(128512),2730)&"aaaaaa"',
        'REPT(_xlfn.UNICHAR(128512),2730)&"aaaaaaa"',
        'REPT("a",32766)',
    ):
        cases.append(Case("length", f"LEN({call}({text}))"))
    return cases


def _matrices() -> list[tuple[str, list[list[Input]]]]:
    """The matrices of ``matrix_family``: (tag, rows)."""
    rng = random.Random(20261109)
    out: list[tuple[str, list[list[Input]]]] = [
        ("one", [[5.0]]),
        ("one_zero", [[0.0]]),
        ("one_neg", [[-3.5]]),
        ("int2", [[1.0, 2.0], [3.0, 4.0]]),
        ("perm2", [[0.0, 1.0], [1.0, 0.0]]),
        ("sing2", [[1.0, 2.0], [2.0, 4.0]]),
        ("tri3", [[2.0, -1.0, 0.0], [-1.0, 2.0, -1.0], [0.0, -1.0, 2.0]]),
        ("sing3", [[1.0, 2.0, 3.0], [4.0, 5.0, 6.0], [7.0, 8.0, 9.0]]),
        (
            "docs4",
            [
                [1.0, 3.0, 8.0, 5.0],
                [1.0, 3.0, 6.0, 1.0],
                [1.0, 1.0, 1.0, 0.0],
                [7.0, 3.0, 10.0, 2.0],
            ],
        ),
        ("perm3", [[0.0, 0.0, 1.0], [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]]),
        ("near2", [[1.0, 1.0], [1.0, 1.0 + 2.0**-52]]),
        ("pivot2", [[1e-20, 1.0], [1.0, 1.0]]),
        ("big2", [[1e200, 2e200], [3e200, 4e200]]),
        ("tiny2", [[1e-200, 2e-200], [3e-200, 4e-200]]),
        ("big1", [[1e308]]),
        ("tiny1", [[1e-308]]),
    ]
    for n in range(3, 8):
        out.append((f"hilbert{n}", [[1.0 / (i + j + 1) for j in range(n)] for i in range(n)]))
    for n in range(2, 9):
        out.append((f"rand{n}", [[rng.uniform(-1.0, 1.0) for _ in range(n)] for _ in range(n)]))
    for n in (3, 5):
        out.append((f"int{n}", [[float(rng.randint(-9, 9)) for _ in range(n)] for _ in range(n)]))
    for n in (3, 4):
        out.append(
            (
                f"wide{n}",
                [
                    [rng.uniform(-1, 1) * 10.0 ** rng.randint(-8, 8) for _ in range(n)]
                    for _ in range(n)
                ],
            )
        )
    # kinds: a text, a blank, a logical, an error, a number as text; and not square
    out += [
        ("text", [[1.0, "x"], [3.0, 4.0]]),
        ("blank", [[1.0, None], [3.0, 4.0]]),
        ("logical", [[1.0, True], [3.0, 4.0]]),
        ("error", [[1.0, NA], [3.0, 4.0]]),
        ("numtext", [["1", 2.0], [3.0, 4.0]]),
        ("wide", [[1.0, 2.0, 3.0], [4.0, 5.0, 6.0]]),
    ]
    return out


def _matrix_layout() -> tuple[dict[str, Input], dict[str, str]]:
    """The matrices stacked down columns AA on, a blank row between: cells, and tag -> range."""
    cells: dict[str, Input] = {}
    ranges: dict[str, str] = {}
    row = 1
    for tag, rows in _matrices():
        for i, line in enumerate(rows):
            for j, v in enumerate(line):
                if v is not None:
                    cells[f"{_letters(27 + j)}{row + i}"] = v
        ranges[tag] = f"$AA${row}:${_letters(26 + len(rows[0]))}${row + len(rows) - 1}"
        row += len(rows) + 1
    return cells, ranges


def _letters(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def matrix_family() -> list[Case]:
    """MDETERM, MINVERSE (each element through INDEX) and MUNIT, over the matrices of
    ``_matrices``: integers, permutations, singular and near-singular ones, Hilbert matrices,
    random ones up to 8 by 8, magnitudes that overflow or underflow, and other kinds."""
    _, ranges = _matrix_layout()
    cases = []
    for tag, rows in _matrices():
        r = ranges[tag]
        cases.append(Case("mdeterm", f"MDETERM({r})"))
        n, m = len(rows), len(rows[0])
        if n != m or n > 5:
            cases.append(Case("minverse", f"INDEX(MINVERSE({r}),1,1)"))
            continue
        for i in range(1, n + 1):
            for j in range(1, n + 1):
                cases.append(Case("minverse", f"INDEX(MINVERSE({r}),{i},{j})"))
    for tag in ("hilbert6", "hilbert7", "rand6", "rand7", "rand8"):
        n = int(tag[-1])
        cases += [
            Case("minverse", f"INDEX(MINVERSE({ranges[tag]}),{i},{n + 1 - i})") for i in (1, n)
        ]
    cases += [
        Case("mdeterm", f)
        for f in (
            "MDETERM(5)",
            'MDETERM("5")',
            "MDETERM(TRUE)",
            "MDETERM(#N/A)",
            "MDETERM({1,2;3,4})",
            "MDETERM({1,2})",
            "MDETERM({1.0})",
            "MDETERM($AA$1)",
            "MDETERM($ZZ$1)",
            'MDETERM("x")',
            "MDETERM(_xlfn.MUNIT(3))",
            f"MDETERM(MMULT({ranges['int2']},{ranges['int2']}))",
        )
    ]
    cases += [
        Case("minverse", f)
        for f in (
            "INDEX(MINVERSE(4),1,1)",
            "INDEX(MINVERSE({4.0}),1,1)",
            "INDEX(MINVERSE(0),1,1)",
            'INDEX(MINVERSE("4"),1,1)',
            "INDEX(MINVERSE(#N/A),1,1)",
            "MINVERSE({1,2;3,4})",
            "INDEX(MINVERSE({1,2;3,4}),2,1)",
            "ROWS(MINVERSE({1,2;3,4}))",
            "SUM(MINVERSE(_xlfn.MUNIT(4)))",
            "INDEX(MINVERSE($ZZ$1),1,1)",
        )
    ]
    cases += [
        Case("munit", f)
        for f in (
            "INDEX(_xlfn.MUNIT(1),1,1)",
            "INDEX(_xlfn.MUNIT(3),2,2)",
            "INDEX(_xlfn.MUNIT(3),1,3)",
            "_xlfn.MUNIT(0)",
            "_xlfn.MUNIT(-1)",
            "ROWS(_xlfn.MUNIT(2.7))",
            'ROWS(_xlfn.MUNIT("3"))',
            "ROWS(_xlfn.MUNIT(TRUE))",
            "_xlfn.MUNIT(#N/A)",
            'ROWS(_xlfn.MUNIT("x"))',
            "SUM(_xlfn.MUNIT(5))",
            "ROWS(_xlfn.MUNIT(1000))",
            "COLUMNS(_xlfn.MUNIT(7))",
            "_xlfn.MUNIT(0.5)",
            "_xlfn.MUNIT(1)",
            "_xlfn.MUNIT($ZZ$1)",
            "SUM(_xlfn.MUNIT({2,3}))",
            "ROWS(_xlfn.MUNIT(1E-300))",
        )
    ]
    # a 1 by 1 array, written (a literal, not a placeholder) or computed, against a number
    cases += [
        Case("mdeterm", "MDETERM(_xlfn.MUNIT(1))"),
        Case("minverse", "INDEX(MINVERSE(_xlfn.MUNIT(1)),1,1)"),
        Case("mdeterm", "MDETERM(_xlfn.SEQUENCE(1))"),
        Case("mdeterm", "MDETERM(--{5.0})"),
        Case("mdeterm", "MDETERM(INDEX({5.0},1,1))"),
        Case("mmult", "MMULT({2.0},{3.0})"),
        Case("mmult", "MMULT(_xlfn.MUNIT(1),2)"),
    ]
    return cases


_INTEGERS_TABLE: dict[str, Input] = {
    "AA1": 1.0, "AA2": 2.0, "AA3": 3.0, "AA4": "x", "AA5": NA, "AA6": 2.0,
    "AB1": 4.0, "AB2": 5.0, "AB3": 6.0, "AB4": 7.0, "AB5": 1.0, "AB6": 3.0,
}  # fmt: skip


def _grid(name: str, *axes: tuple[Input, ...]) -> list[Case]:
    """Every combination of the axes' values, one argument per axis."""
    args = ",".join(f"{{{i + 1}}}" for i in range(len(axes)))
    return [
        Case(name.lower(), f"{_file(name)}({args})", combo) for combo in itertools.product(*axes)
    ]


def _kinds_at(name: str, valid: tuple[Input, ...]) -> list[Case]:
    """Each argument in turn given every kind of ``KINDS_ARG``, the others valid."""
    args = ",".join(f"{{{i + 1}}}" for i in range(len(valid)))
    return [
        Case(f"{name.lower()}_kinds", f"{_file(name)}({args})", (*valid[:i], v, *valid[i + 1 :]))
        for i in range(len(valid))
        for v in KINDS_ARG
    ]


def distributions_family() -> list[Case]:
    """The discrete and closed-form distributions, ``GAMMA`` and its logarithms, ``ERF``, ``ERFC``.

    Each over a grid of valid inputs with fractional, zero, negative and out-of-domain values,
    tails where cancellation and underflow show the method, and every kind in each argument.
    """
    t, f = True, False
    ks = (0.0, 1.0, 3.0, 3.9, 10.0, -1.0, 11.0)
    ns = (10.0, 10.9, 1.0, 0.0, 1000.0)
    ps = (0.5, 0.3, 0.0, 1.0, 1e-10, 1.1, -0.1)
    cases = _grid("BINOM.DIST", ks, ns, ps, (t, f))
    cases += _grid("BINOMDIST", (0.0, 3.0, 3.9, 10.0), (10.0, 0.0), (0.5, 0.3, 1.0), (t, f))
    cases += _grid(
        "BINOM.DIST", (0.0, 400.0, 500.0, 600.0, 999.0), (1000.0, 1030.0, 1e5), (0.5, 0.001), (t, f)
    )
    cases += _grid(
        "BINOM.DIST.RANGE", (10.0, 10.9, 0.0, 1000.0), (0.5, 0.3, 0.0, 1.0), (0.0, 3.0, 3.5, 11.0)
    )
    cases += _grid(
        "BINOM.DIST.RANGE",
        (10.0, 1000.0),
        (0.5, 0.3),
        (0.0, 3.0, 7.0),
        (3.0, 2.0, 10.0, 10.5, 1001.0),
    )
    alphas = (0.0, 1e-10, 0.05, 0.5, 0.95, 0.999999, 1.0, 1.1)
    cases += _grid("BINOM.INV", (10.0, 10.9, 0.0, 1000.0), (0.5, 0.3, 0.0, 1.0), alphas)
    cases += _grid("CRITBINOM", (10.0, 1000.0), (0.5, 0.3, 1.0), alphas)
    cases += _grid(
        "NEGBINOM.DIST", (0.0, 2.0, 2.7, 10.0, -1.0), (1.0, 3.0, 3.5, 0.0, 0.5), ps, (t, f)
    )
    cases += _grid("NEGBINOMDIST", (0.0, 2.0, 10.0), (1.0, 3.0, 0.5), (0.5, 0.3, 1.0))
    xs = (0.0, 1.0, 2.0, 2.9, 10.0, 100.0, -1.0, 1000.0)
    means = (0.0, 1.0, 2.5, 100.0, -1.0, 1000.0)
    cases += _grid("POISSON.DIST", xs, means, (t, f))
    cases += _grid("POISSON", (0.0, 2.9, 100.0), (1.0, 2.5, 0.0), (t, f))
    samples = (0.0, 1.0, 2.5, 4.0, 5.0, -1.0)
    draws, successes = (4.0, 4.5, 0.0, 20.0), (8.0, 8.9, 0.0, 21.0)
    cases += _grid("HYPGEOM.DIST", samples, draws, successes, (20.0, 20.9, 4.0), (t, f))
    cases += _grid("HYPGEOMDIST", (0.0, 1.0, 4.0), (4.0, 20.0), (8.0, 0.0), (20.0, 4.0))
    reals = (0.0, 0.5, 1.0, 2.0, 10.0, 700.0, 800.0, -1.0, 1e-300)
    cases += _grid("EXPON.DIST", reals, (1.0, 0.5, 2.0, 0.0, -1.0, 1e-300), (t, f))
    cases += _grid("EXPONDIST", (0.0, 1.0, 10.0), (1.0, 0.5), (t, f))
    shapes = (0.5, 1.0, 2.0, 3.7, 0.0, -1.0, 100.0)
    cases += _grid(
        "WEIBULL.DIST", (0.0, 0.5, 1.0, 2.0, 10.0, -1.0), shapes, (1.0, 2.5, 0.0, -1.0), (t, f)
    )
    cases += _grid("WEIBULL", (0.0, 1.0, 2.0), (0.5, 2.0), (1.0, 2.5), (t, f))
    positives = (1e-300, 0.1, 0.5, 1.0, 2.0, 10.0, 1e10, 0.0, -1.0)
    cases += _grid("LOGNORM.DIST", positives, (0.0, 1.0, -2.0), (1.0, 0.5, 0.0, -1.0), (t, f))
    cases += _grid("LOGNORMDIST", (0.5, 1.0, 10.0, 0.0), (0.0, 1.0), (1.0, 0.0))
    probabilities = (1e-300, 1e-10, 0.01, 0.25, 0.5, 0.75, 0.99, 1.0 - 1e-10, 0.0, 1.0, -0.1)
    cases += _grid("LOGNORM.INV", probabilities, (0.0, 1.0, -2.0), (1.0, 0.5, 0.0, -1.0))
    cases += _grid("LOGINV", (0.01, 0.5, 0.99, 0.0), (0.0, 1.0), (1.0, 0.0))
    gammas = (
        0.5, 1.0, 1.5, 2.0, 3.0, 4.5, 10.0, 10.1, 20.0, 50.5, 100.0, 170.0, 171.0, 171.6, 171.7,
        172.0, 1e-10, 1e-300, 0.0, -0.5, -1.0, -1.5, -2.5, -100.5, -170.5, -171.5, -177.5,
        -184.5, 1e5, 1e10, 1e300, 2.5e305,
    )  # fmt: skip
    cases += _one(["GAMMA", "GAMMALN", "GAMMALN.PRECISE"], gammas + _EDGES)
    erfs = (
        0.0, 1e-300, 1e-10, 0.1, 0.5, 0.84375, 1.0, 1.25, 2.0, 2.857142857142857, 3.0, 4.0, 5.0,
        5.9, 6.0, 10.0, 26.5, 27.3, 30.0, -0.5, -1.0, -3.0, -6.0, -27.0, -30.0,
    )  # fmt: skip
    cases += _one(["ERF", "ERF.PRECISE", "ERFC", "ERFC.PRECISE"], erfs + _EDGES)
    cases += _grid("ERF", (0.0, 0.5, 1.0, -1.0, 3.0), (0.0, 0.5, 1.0, 2.0, -3.0, 10.0))
    for name, valid in (
        ("BINOM.DIST", (3.0, 10.0, 0.5, t)),
        ("BINOM.DIST.RANGE", (10.0, 0.5, 3.0, 7.0)),
        ("BINOM.INV", (10.0, 0.5, 0.5)),
        ("NEGBINOM.DIST", (2.0, 3.0, 0.5, t)),
        ("POISSON.DIST", (2.0, 2.5, t)),
        ("HYPGEOM.DIST", (1.0, 4.0, 8.0, 20.0, t)),
        ("EXPON.DIST", (1.0, 0.5, t)),
        ("WEIBULL.DIST", (1.0, 2.0, 2.5, t)),
        ("LOGNORM.DIST", (2.0, 0.0, 1.0, t)),
        ("LOGNORM.INV", (0.5, 0.0, 1.0)),
        ("ERF", (0.5, 1.0)),
        ("BINOMDIST", (3.0, 10.0, 0.5, t)),
        ("POISSON", (2.0, 2.5, t)),
        ("HYPGEOMDIST", (1.0, 4.0, 8.0, 20.0)),
        ("WEIBULL", (1.0, 2.0, 2.5, t)),
        ("LOGNORMDIST", (2.0, 0.0, 1.0)),
    ):
        cases += _kinds_at(name, valid)
    return cases


# Samples for the tests of continuous_family: two of six, one of five with a text and a blank, one
# with an error, observed and expected counts in two rows by three columns.
_CONTINUOUS_TABLE: dict[str, Input] = {
    "AA1": 3.1, "AA2": 4.7, "AA3": 2.2, "AA4": 5.9, "AA5": 4.4, "AA6": 3.8,
    "AB1": 2.5, "AB2": 6.1, "AB3": 3.3, "AB4": 7.0, "AB5": 4.9, "AB6": 5.2,
    "AC1": 1.0, "AC2": "x", "AC3": 4.0, "AC4": None, "AC5": 2.0,
    "AD1": 1.0, "AD2": NA, "AD3": 3.0,
    "AE1": 10.0, "AE2": 12.0, "AE3": 9.0, "AF1": 11.0, "AF2": 10.0, "AF3": 10.0,
    "AG1": 10.5, "AG2": 11.5, "AG3": 9.5, "AH1": 10.5, "AH2": 10.5, "AH3": 9.0,
    "AI1": 12.0, "AI2": "t", "AI3": None,
}  # fmt: skip


def continuous_family() -> list[Case]:
    """The beta, gamma, chi-squared, F and t distributions, their inverses and tests.

    Each over a grid of inputs from the tails to the middle, degrees of freedom fractional,
    small and large, values past the domain, and every kind in each argument; the tests over
    the samples of ``_CONTINUOUS_TABLE``.
    """
    t, f = True, False
    ps = (
        1e-300,
        1e-10,
        0.001,
        0.05,
        0.25,
        0.5,
        0.75,
        0.95,
        0.999,
        1.0 - 1e-10,
        0.0,
        1.0,
        1.5,
        -0.1,
    )
    xs01 = (0.0, 1e-10, 0.1, 0.5, 0.9, 1.0, 1.0 - 1e-10, -0.1, 1.1)
    shapes = (0.5, 1.0, 2.0, 3.7, 50.0, 1e-3, 0.0, -1.0)
    cases = _grid("BETA.DIST", xs01, shapes, (0.5, 2.0, 7.3, 0.0), (t, f))
    cases += _grid(
        "BETA.DIST", (0.5, 2.0, 5.0), (2.0,), (3.0,), (t, f), (1.0, 0.0, 5.0), (3.0, 1.0, 5.0)
    )
    cases += _grid("BETADIST", (0.1, 0.5, 2.0), (2.0, 0.5), (3.0,), (0.0, 1.0), (1.0, 3.0))
    cases += _grid("BETA.INV", ps, (0.5, 2.0, 50.0, 0.0), (0.5, 3.0))
    cases += _grid("BETA.INV", (0.25, 0.5), (2.0,), (3.0,), (1.0, 0.0), (3.0, 1.0))
    cases += _grid("BETAINV", (0.05, 0.5, 0.95, 0.0), (2.0, 0.5), (3.0,))
    reals = (0.0, 1e-10, 0.5, 1.0, 2.5, 10.0, 100.0, 1000.0, -1.0)
    cases += _grid("GAMMA.DIST", reals, (0.5, 1.0, 3.0, 100.0, 0.0, -1.0), (1.0, 2.5, 0.0), (t, f))
    cases += _grid("GAMMADIST", (1.0, 10.0), (0.5, 3.0), (1.0, 2.5), (t, f))
    cases += _grid("GAMMA.INV", ps, (0.5, 3.0, 100.0, 0.0), (1.0, 2.5, 0.0))
    cases += _grid("GAMMAINV", (0.05, 0.5, 0.95), (0.5, 3.0), (1.0,))
    dfs = (1.0, 1.9, 2.0, 5.0, 30.0, 1000.0, 1e10, 0.5, 0.0)
    cases += _grid("CHISQ.DIST", reals, dfs, (t, f))
    cases += _grid("CHISQ.DIST.RT", reals, dfs)
    cases += _grid("CHIDIST", (0.5, 2.5, 100.0, -1.0), (1.0, 5.0, 0.5))
    cases += _grid("CHISQ.INV", ps, dfs)
    cases += _grid("CHISQ.INV.RT", ps, dfs)
    cases += _grid("CHIINV", (0.05, 0.5, 0.95, 0.0), (1.0, 5.0, 0.5))
    fs = (0.0, 1e-10, 0.5, 1.0, 2.5, 10.0, 1000.0, -1.0)
    d1s, d2s = (1.0, 2.0, 5.0, 30.5, 1e6, 0.0), (1.0, 3.0, 10.0, 1e6, 0.5)
    cases += _grid("F.DIST", fs, d1s, d2s, (t, f))
    cases += _grid("F.DIST.RT", fs, d1s, d2s)
    cases += _grid("FDIST", (0.5, 2.5, 10.0), (2.0, 5.0), (3.0, 10.0))
    cases += _grid("F.INV", ps, (1.0, 5.0, 30.5, 0.0), (3.0, 10.0, 0.5))
    cases += _grid("F.INV.RT", ps, (1.0, 5.0, 30.5, 0.0), (3.0, 10.0, 0.5))
    cases += _grid("FINV", (0.05, 0.5, 0.95), (2.0, 5.0), (3.0, 10.0))
    ts = (0.0, 1e-10, 0.5, 1.0, 2.0, 5.0, 40.0, 1e10, -0.5, -2.0, -40.0)
    tdfs = (1.0, 1.9, 2.0, 5.0, 30.0, 1e6, 1e10, 0.5, 0.0)
    cases += _grid("T.DIST", ts, tdfs, (t, f))
    cases += _grid("T.DIST.2T", ts, tdfs)
    cases += _grid("T.DIST.RT", ts, tdfs)
    cases += _grid(
        "TDIST", (0.0, 0.5, 2.0, 40.0, -1.0), (1.0, 5.0, 30.0, 0.5), (1.0, 2.0, 3.0, 1.5)
    )
    cases += _grid("T.INV", ps, tdfs)
    cases += _grid("T.INV.2T", ps, tdfs)
    cases += _grid("TINV", (0.05, 0.5, 0.95, 0.0, 1.0), (1.0, 5.0, 30.0, 0.5))
    samples = ("$AA$1:$AA$6", "$AB$1:$AB$6", "$AC$1:$AC$5", "$AD$1:$AD$3")
    for name in ("T.TEST", "TTEST"):
        for a in samples:
            for b in samples:
                cases += [
                    Case(name.lower(), f"{_file(name)}({a},{b},{{1}},{{2}})", (tails, kind))
                    for tails in (1.0, 2.0, 1.5, 3.0)
                    for kind in (1.0, 2.0, 3.0, 2.5, 4.0)
                ]
    for name in ("F.TEST", "FTEST"):
        cases += [Case(name.lower(), f"{_file(name)}({a},{b})") for a in samples for b in samples]
    pairs = (
        ("$AE$1:$AF$3", "$AG$1:$AH$3"),
        ("$AE$1:$AE$3", "$AG$1:$AG$3"),
        ("$AE$1:$AF$3", "$AG$1:$AG$3"),
    )
    for name in ("CHISQ.TEST", "CHITEST"):
        cases += [Case(name.lower(), f"{_file(name)}({a},{b})") for a, b in pairs]
    for name in ("Z.TEST", "ZTEST"):
        cases += [
            Case(name.lower(), f"{_file(name)}({a},{{1}},{{2}})", (x, sigma))
            for a in samples
            for x in (4.0, 0.0, 10.0, -3.0)
            for sigma in (1.0, 0.5, 0.0, None)
        ]
    cases += _grid(
        "CONFIDENCE.T", (0.05, 0.5, 0.0, 1.0), (1.0, 2.5, 0.0), (1.0, 2.0, 10.0, 2.9, 1e6)
    )
    for name, valid in (
        ("BETA.DIST", (0.5, 2.0, 3.0, t)), ("BETA.INV", (0.5, 2.0, 3.0)),
        ("GAMMA.DIST", (2.0, 3.0, 1.0, t)), ("GAMMA.INV", (0.5, 3.0, 1.0)),
        ("CHISQ.DIST", (2.0, 5.0, t)), ("CHISQ.INV.RT", (0.5, 5.0)), ("F.DIST", (2.0, 5.0, 3.0, t)),
        ("F.INV", (0.5, 5.0, 3.0)), ("T.DIST", (1.0, 5.0, t)), ("T.INV.2T", (0.5, 5.0)),
        ("TDIST", (1.0, 5.0, 2.0)), ("CONFIDENCE.T", (0.05, 1.0, 10.0)),
    ):  # fmt: skip
        cases += _kinds_at(name, valid)
    # A second set for the rules the first fitted: the right tail's inverse at one degree of
    # freedom reading p as 1 - (1 - p), at other small p and beside 2 degrees of freedom; the t
    # distribution's center near p = 1; tails and densities at shapes the first did not reach.
    small_ps = (1e-17, 1e-16, 3e-16, 1e-15, 1e-13, 3e-11, 1e-8, 1e-5, 0.3)
    cases += _grid("CHISQ.INV.RT", small_ps, (1.0, 1.5, 2.0))
    cases += _grid("CHIINV", small_ps, (1.0, 2.0))
    cases += _grid("T.INV.2T", (1.0 - 1e-12, 1.0 - 1e-6, 0.9), (1.0, 3.0, 1e6))
    cases += _grid("F.DIST", (0.3, 1.7), (2.0, 7.0), (2e5, 3e7), (t, f))
    cases += _grid("F.DIST.RT", (0.3, 1.7), (2e5, 3e7), (1.0, 4.0))
    cases += _grid("T.DIST.RT", (1.3, 6.0), (2e5, 3e7))
    cases += _grid("CHISQ.DIST.RT", (1e8 - 3e4, 1e8 + 5e4), (1e8,))
    # A third set: extreme shapes and values, near the largest double and the smallest normal one.
    cases += continuous_third_set()
    # A fourth set: the tests given array constants, beside ranges, with text, a logical or a blank.
    arrays = {
        ("CHISQ.TEST", "CHITEST"): (
            "{10,20;30,40},{12,18;28,42}", "{10;20},{12;18}", "{10,20},{12,18}",
            "{10,20},{12;18}", "$AE$1:$AE$3,{10;12;9}", '{10,"a";30,40},{12,18;28,42}',
            "{10,TRUE;30,40},{12,18;28,42}",
            "$AE$1:$AE$3,$AI$1:$AI$3", "{10;20;30},$AI$1:$AI$3",
            "{10,20,30;40,50,60},{12,18;28,42;50,61}", "{10,20,30,40},{12,18;28,42}",
            "$AE$1:$AE$3,{10,12,9}",
        ),
        ("T.TEST", "TTEST"): (
            "{1,2,3,4},{2,3,5,9},2,1", "{1,2,3,4},{2,3,5,9},2,2", "{1,2,3,4},{2,3,5,9},1,3",
            '{1,"a",3,4},{2,3,5,9},2,2', "$AC$1:$AC$5,{2;3;5;9;4},2,1",
            "$AC$1:$AC$5,{2;3;5;9;4},2,2",
            "{1,2,3,4},{2;3;5;9},2,1", "{1,2,3,4},{2,3;5,9},2,1", "{1,2,3},{2,3,5,9},2,1",
        ),
        ("F.TEST", "FTEST"): (
            "{1,2,3,4},{2,3,5,9}", '{1,"a",3,4},{2,3,5,9}', "$AC$1:$AC$5,{2,3,5,9}",
        ),
        ("Z.TEST", "ZTEST"): (
            "{1,2,3,4},2", "{1,2,3,4},2,1.5", '{1,"a",3,4},2', "$AC$1:$AC$5,2",
        ),
    }  # fmt: skip
    for names, arguments in arrays.items():
        for name in names:
            cases += [Case(name.lower(), f"{_file(name)}({args})") for args in arguments]
    return cases


def continuous_third_set(slow: bool = False) -> list[Case]:
    """``continuous_family``'s third set: extreme shapes and values, from 1E-307 to 1.7E308.

    Seven more formulas, at a shape of 1.7E308, keep Excel calculating past 90 s: ``slow`` puts
    them in their places, for ``capture/slow_probe.py`` (``tests/captures/slow_cases.tsv``); the
    suite leaves them out.
    """
    t, f = True, False
    small, huge = 1e-307, 1.7e308
    cases: list[Case] = []
    for name, args, past in (
        ("BETA.DIST", (0.5, huge, 0.5, t), True), ("BETA.DIST", (0.5, huge, 0.5, f), False),
        ("BETA.DIST", (0.5, 0.5, huge, t), True), ("BETA.DIST", (0.5, 0.5, huge, f), False),
        ("BETA.DIST", (0.5, 1e300, 1e300, t), False), ("BETA.DIST", (0.5, 1e300, 1e300, f), False),
        ("BETA.DIST", (1.0, 1e5, 1e5, f), False), ("BETA.DIST", (0.5, 1e5, 1e5, f), False),
        ("BETA.DIST", (small, 0.5, 1e300, t), False), ("BETA.DIST", (small, 0.5, 1e300, f), False),
        ("BETA.DIST", (0.5, small, 1e5, t), False), ("BETA.DIST", (0.5, small, 1e5, f), False),
        ("BETA.DIST", (1e-300, small, 1e300, t), False),
        ("BETA.DIST", (small, 1e-10, 0.5, f), False),
        ("BETA.DIST", (1.0, small, 1.0, f), False),
        ("BETA.DIST", (1e-300, 1e-300, 1e300, t), False),
        ("BETA.INV", (0.5, 0.5, 1e300), False), ("BETA.INV", (1 - 1e-16, 1e300, 0.5), False),
        ("BETA.INV", (0.5, small, 1e5), False), ("BETA.INV", (0.5, 1e5, 1e-300), False),
        ("BETA.INV", (1e-300, 1e-300, 1e5), False), ("BETA.INV", (0.5, 1e5, 1e300), False),
        ("BETA.INV", (0.5, huge, 2.0), True), ("BETA.INV", (0.5, huge, huge), True),
        ("BETA.INV", (0.5, 1e300, 1e10), False),
        ("GAMMA.DIST", (0.5, huge, 0.5, t), True), ("GAMMA.DIST", (0.5, huge, 0.5, f), False),
        ("GAMMA.DIST", (1e5, huge, 1e5, t), True),
        ("GAMMA.DIST", (1e300, 1e300, 1 - 1e-16, t), False),
        ("GAMMA.DIST", (1e300, 1e300, 1 - 1e-16, f), False),
        ("GAMMA.DIST", (small, 0.5, small, f), False),
        ("GAMMA.DIST", (small, 1e-10, 0.5, f), False),
        ("GAMMA.DIST", (1e300, huge, 1e300, t), True),
        ("GAMMA.DIST", (0.5, 1e300, 1.0, t), False), ("GAMMA.DIST", (1e300, 0.5, 1.0, t), False),
        ("GAMMA.INV", (small, small, 0.5), False), ("GAMMA.INV", (0.5, small, 1.0), False),
        ("GAMMA.INV", (1e-10, small, 1.0), False), ("GAMMA.INV", (small, huge, small), False),
        ("GAMMA.INV", (0.5, huge, 1.0), False), ("GAMMA.INV", (0.5, 1e300, 1.0), False),
        ("F.DIST", (small, 1.0, 1e5, f), False), ("F.DIST", (small, 1e5, 1e10, f), False),
        ("F.DIST", (small, 1.0, 1e5, t), False),
        ("CONFIDENCE.T", (0.05, 1.0, 1e15), False), ("CONFIDENCE.T", (0.05, 1.0, 1e10 + 2), False),
        ("CONFIDENCE.T", (0.05, 1.0, 1e10 + 1), False),
    ):  # fmt: skip
        if slow or not past:
            cases += _grid(name, *((v,) for v in args))
    return cases


def complex_family() -> list[Case]:
    """Complex numbers as text: the number-to-text rules of COMPLEX, parsing, and each function.

    COMPLEX over parts of 15 and 16 significant digits, exponents, 0.1+0.2, 1/3 and 1E+-300,
    each suffix; IMREAL and IMAGINARY over the forms a text can take; the other functions over
    complex numbers with both suffixes, zero parts, signs and extreme magnitudes.
    """
    parts = (
        0.0, 1.0, -1.0, 0.5, -2.5, 123456789012345.0, 1234567890123456.0, 1e15, 1e16, 1e20, 1e-5,
        1e-10, 0.1 + 0.2, 1 / 3, 1e300, 1e-300,
    )  # fmt: skip
    cases = _grid("COMPLEX", parts, parts)
    cases += _grid("COMPLEX", (3.0, 0.0), (4.0, 0.0), ("i", "j", "I", "J", "", "k"))
    cases += _kinds_at("COMPLEX", (3.0, 4.0))
    texts = (
        "1+2i", "i", "-i", "+i", "3", "1.5e3-2e-2j", "1e+20i", "2i", "1+i", "1-i", " 1+2i",
        "1+2i ", "1+2I", "1+2ij", "", "abc", "1+2i+3", "1E5", "3 4i", "+3+4i", "0i", ".5i", "5.i",
        "1e5i", "i5", "--1", "1+-2i", "1e400", "0x10", True, None, 5.0, NA,
    )  # fmt: skip
    cases += _grid("IMREAL", texts) + _grid("IMAGINARY", texts)
    zs = (
        "0", "1", "-1", "i", "-i", "3+4i", "-2.5-1.5j", "1e-10+1e10i", "1e300", "0.5+0.5i",
        "1e15+1i", "1E+20-3i", 2.0, "abc",
    )  # fmt: skip
    for name in [
        "IMABS",
        "IMARGUMENT",
        "IMCONJUGATE",
        "IMSQRT",
        "IMEXP",
        "IMLN",
        "IMLOG10",
        "IMLOG2",
        "IMSIN",
        "IMCOS",
        "IMTAN",
        "IMCOT",
        "IMSEC",
        "IMCSC",
        "IMSINH",
        "IMCOSH",
        "IMSECH",
        "IMCSCH",
    ]:
        cases += _grid(name, zs)
    pairs = ("0", "1", "i", "3+4i", "-2.5-1.5j", "1+2j", "1e300", 2.0)
    for name in ("IMSUB", "IMDIV", "IMSUM", "IMPRODUCT"):
        cases += _grid(name, pairs, pairs)
    cases += _grid("IMPOWER", zs, (2.0, 0.5, -1.0, 0.0, 3.0, 1000.0, -0.5))
    cases += [
        Case("imsum", 'IMSUM("1+i","2+3i","i")'),
        Case("imsum", 'IMSUM({"1+i","2-i"})'),
        Case("improduct", 'IMPRODUCT({"1+i","1-i"},"2")'),
        Case("improduct", 'IMPRODUCT("1+i","1+j")'),
    ]
    # A second set: parts on either side of the switches to the exponent form, near 1E21 and
    # below 1E-5; IMCOT and IMTAN at large real parts, around 2^26 and 2^27, alone and with an
    # imaginary part; IMPOWER at more powers (integers, negative and fractional) and moduli; the
    # logarithms over more moduli; and the suffix and trimming rules on other values.
    switch = (
        1e20, 2e20, 123456789012345678901.0, 9.99999999999999e20, 1e21, 1.5e21, 1e22, -1e21,
        1e-5, 1.5e-5, 1.23456789012345e-5, 1e-6, 1.23456789012345e-6, 1e-8, 1e-9, 1e-10, 1e-15,
        1e-19, 1e-20, -1e-6,
    )  # fmt: skip
    cases += _grid("COMPLEX", switch, (0.0, 1.0)) + _grid("COMPLEX", (0.0, 1.0), switch)
    angles = (
        67108863.0, 67108864.0, 67108864.5, 134217727.0, 134217728.0, 1e10, 9007199254740992.0,
        1e20, 1e300, -1e300,
    )  # fmt: skip
    for name in ("IMCOT", "IMTAN"):
        cases += _grid(name, angles)
        cases += _grid(name, tuple(f"{a!r}+i" for a in angles if a > 0))
    cases += _grid(
        "IMPOWER",
        ("1.1+0.3i", "3+4i", "0.9-0.1j", "-2.5-1.5j", "1e-10+1e10i", "2"),
        (-3.0, -2.0, -1000.0, 1.5, -1.5, 7.3, 0.1, 1 / 3, 4.0, 5.0, 17.0, 1e6, 2147483649.0, 1e15),
    )
    moduli = (
        "2", "1024", "7", "3+4i", "1e10", "1e20", "1e20+3i", "1e30", "1e100", "1e5+1e5i",
        "123.456-7i", "0.001", "1e-20",
    )  # fmt: skip
    for name in ("IMLN", "IMLOG10", "IMLOG2"):
        cases += _grid(name, moduli)
    cases += [
        Case("imsub", 'IMSUB("2j","1+i")'),
        Case("imsub", 'IMSUB("3","2j")'),
        Case("imdiv", 'IMDIV("2j","i")'),
        Case("imdiv", 'IMDIV("4","2j")'),
        Case("imsum", 'IMSUM("j","i")'),
        Case("imsum", 'IMSUM("2","3j","1")'),
        Case("improduct", 'IMPRODUCT("j","2","i")'),
        Case("improduct", 'IMPRODUCT("2j","3j")'),
        Case("imabs", 'IMABS(" 3+4i ")'),
        Case("imabs", 'IMABS("")'),
        Case("imabs", 'IMABS("  ")'),
        Case("imreal", 'IMREAL(CHAR(9)&"3+4i")'),
    ]
    return cases


# Code page and text order ------------------------------------------------------------------
# The same cases on any Excel: which character each code is, which characters CLEAN removes, and
# how text compares, sorts and matches, so that two Excel builds can be compared case by case.

_OUTSIDE = (
    0x2603, 0x1F600, 0x3A9, 0x109, 0x2264, 0x3C0, 0xF8FF, 0x2122, 0x2020, 0x152, 0x20AC, 0x192,
)  # fmt: skip
"""Code points in one 8-bit code page and not another, or in neither (``CODE`` of ``UNICHAR``)."""


def codepage() -> list[Case]:
    """``CHAR``, ``UNICODE(CHAR)`` and ``CODE(CHAR)`` for 0 to 256; ``CODE(UNICHAR)`` past 126."""
    cases = [Case("char", "CHAR({1})", (float(n),)) for n in range(257)]
    cases += [Case("unicode", "_xlfn.UNICODE(CHAR({1}))", (float(n),)) for n in range(257)]
    cases += [Case("code", "CODE(CHAR({1}))", (float(n),)) for n in range(257)]
    code_unichar = "CODE(_xlfn.UNICHAR({1}))"
    cases += [Case("code_unichar", code_unichar, (float(n),)) for n in range(127, 256)]
    cases += [Case("code_unichar", code_unichar, (float(n),)) for n in _OUTSIDE]
    return cases


def clean_controls() -> list[Case]:
    """Which characters ``CLEAN`` removes: ``UNICHAR(n)`` alone and between two letters."""
    cases = [Case("clean", "CLEAN(_xlfn.UNICHAR({1}))", (float(n),)) for n in range(1, 256)]
    cases += [
        Case("clean_len", 'LEN(CLEAN("a"&_xlfn.UNICHAR({1})&"b"))', (float(n),))
        for n in range(1, 256)
    ]
    return cases


_COLLATE_CHARS = [chr(n) for n in range(32, 127)] + list("æßœéñüøåÆŒÉÑÜØÅçÇðþÞÿµªº¡¿«»§¶")
"""The printable ASCII characters, then 28 Latin-1 letters and signs, and ``œ``, ``Œ``."""


def collate_chars() -> list[Case]:
    """``<`` over every ordered pair of different characters, ``=`` over every unordered pair."""
    chars = _COLLATE_CHARS
    cases = [Case("lt", "{1}<{2}", (x, y)) for x in chars for y in chars if x != y]
    cases += [Case("eq", "{1}={2}", (x, y)) for i, x in enumerate(chars) for y in chars[i:]]
    return cases


_COLLATE_WORDS = (
    "co-op", "coop", "co--op", "-coop", "coop-", "co'op", "coops", "a-b", "ab", "aa", "a'b", "a b",
    "-a", "a", "A", "aB", "Ab", "AB", "ae", "æ", "Æ", "AE", "ss", "ß", "SS", "oe", "œ", "Œ", "a9",
    "a10", "a1", "a01", "résumé", "resume", "Resume", "naïve", "naive", "a_b", "a.b", "a/b",
)  # fmt: skip
"""Words that separate the rules of a word sort: hyphens and apostrophes inside, leading and
trailing, case, expansions (``æ``, ``ß``, ``œ``), digits and accents."""


def collate_words() -> list[Case]:
    """``<`` over every ordered pair of two different words, ``=`` over every unordered pair."""
    words = _COLLATE_WORDS
    cases = [Case("lt", "{1}<{2}", (x, y)) for x in words for y in words if x != y]
    cases += [Case("eq", "{1}={2}", (x, y)) for i, x in enumerate(words) for y in words[i:]]
    return cases


_FUNCTIONS_WORDS = (
    "coop", "co-op", "co'op", "a-b", "ab", "aa", "a b", "-a", "a", "A", "ae", "æ", "ss", "ß", "oe",
    "œ", "a9", "a10", "résumé", "resume", "naive", "naïve", "a_b", "b",
)  # fmt: skip
_FUNCTIONS_RANGE = f"BA1:BA{len(_FUNCTIONS_WORDS)}"
_FUNCTIONS_TABLE: dict[str, Input] = {f"BA{i}": w for i, w in enumerate(_FUNCTIONS_WORDS, 1)}
_SORTED = f"_xlfn._xlws.SORT({_FUNCTIONS_RANGE})"


def collate_functions() -> list[Case]:
    """Whether sorting, criteria and lookups order and match text as ``<`` and ``=`` do."""
    r, n = _FUNCTIONS_RANGE, len(_FUNCTIONS_WORDS)
    cases = [Case("sort", f"INDEX({_SORTED},{{1}})", (float(k),)) for k in range(1, n + 1)]
    cases.append(Case("unique", f"ROWS(_xlfn.UNIQUE({r}))"))
    for w in _FUNCTIONS_WORDS:
        cases += [
            Case("countif_lt", f'COUNTIF({r},"<"&{{1}})', (w,)),
            Case("countif_eq", f"COUNTIF({r},{{1}})", (w,)),
            Case("match_exact", f"MATCH({{1}},{r},0)", (w,)),
            Case("match_sorted", f"MATCH({{1}},{_SORTED},1)", (w,)),
            Case("xmatch_binary", f"_xlfn.XMATCH({{1}},{_SORTED},0,2)", (w,)),
            Case("vlookup_sorted", f"VLOOKUP({{1}},{_SORTED},1,TRUE)", (w,)),
        ]
    return cases


# Bessel functions ---------------------------------------------------------------------------

_BESSEL_X = (
    0.0, 1e-10, 0.1, 0.5, *[k / 2 for k in range(2, 41)], 25.0, 30.0, 50.0, 100.0, 1e3, 1e5,
    1e8, 1e10, 1e15, 1e100,
)  # fmt: skip
_BESSEL_N = (0.0, 1.0, 2.0, 3.0, 5.0, 10.0, 20.0, 50.0, 100.0)
_BESSEL_N_EDGES: tuple[Input, ...] = (
    1.5, 2.9, -1.0, -0.5, 1e3, 1e5, 1e9, "2", "abc", True, False, None, NA,
)  # fmt: skip


def bessel_family() -> list[Case]:
    """``BESSELI``, ``BESSELJ``, ``BESSELK``, ``BESSELY`` (x, n): a grid, dense sweeps across the
    x where common approximations switch (3.75 for I, 2 for K, 8 for J and Y), n's edges and x's
    (coercion, domain, the largest n), so that the rows point to Excel's algorithm."""
    cases: list[Case] = []
    for name in ("BESSELI", "BESSELJ", "BESSELK", "BESSELY"):
        tag = name.lower()
        xs = list(_BESSEL_X)
        if name in ("BESSELI", "BESSELJ"):
            xs += [-x for x in _BESSEL_X if 0 < x <= 100]
        else:
            xs += [-1.0, -1e-10]
        cases += [Case(tag, f"{name}({{1}},{{2}})", (x, n)) for x in xs for n in _BESSEL_N]
        low, high, step = {"BESSELI": (3.0, 4.5, 0.01), "BESSELK": (1.5, 2.5, 0.01)}.get(
            name, (7.5, 8.5, 0.005)
        )
        count = round((high - low) / step)
        sweep = [round(low + k * step, 6) for k in range(count + 1)]
        cases += [
            Case(f"{tag}_sweep", f"{name}({{1}},{{2}})", (x, n)) for x in sweep for n in (0.0, 1.0)
        ]
        cases += [Case(f"{tag}_n", f"{name}({{1}},{{2}})", (2.5, n)) for n in _BESSEL_N_EDGES]
        cases += [Case(f"{tag}_x", f"{name}({{1}},{{2}})", (x, 1.0)) for x in _EDGES]
    # rows at the limits, which they establish: n up to 1E7 for all four (10,000,001 is #NUM!, K too
    # where nothing overflows); K and Y overflow to #NUM! from n = 180 at x = 2.5; J and Y are #NUM!
    # once x - 0.785398164 (order 0) or x - 2.356194491 (order 1) reaches 2^27 - 1; I is computed at
    # x = 709.7 and #NUM! from 709.71
    for name, ns in (
        ("BESSELI", _BESSEL_N_LARGE),
        ("BESSELJ", _BESSEL_N_LARGE),
        ("BESSELK", _BESSEL_N_MIDDLE),
        ("BESSELY", _BESSEL_N_MIDDLE),
    ):
        cases += [Case(f"{name.lower()}_limit", f"{name}({{1}},{{2}})", (2.5, n)) for n in ns]
    probes: list[tuple[str, float, float]] = [
        *((f, 2.5, n) for f in ("BESSELK", "BESSELY") for n in (179.0, 180.0)),
        *((f, 2.5, n) for f in ("BESSELI", "BESSELJ") for n in (1.5e7, 2e7, 3e7, 5e7, 7e7)),
        *(("BESSELK", 1e6, n) for n in (1e7, 2e7, 1e8)),
        *(
            (f, x, n)
            for f in ("BESSELJ", "BESSELY")
            for x in (134217727.0, 134217728.0)
            for n in (0.0, 1.0)
        ),
        *(("BESSELI", x, n) for x in (709.78, 709.9, 710.0) for n in (0.0, 1.0)),
    ]
    cases += [Case(f"{f.lower()}_edge", f"{f}({{1}},{{2}})", (x, n)) for f, x, n in probes]
    narrow: list[tuple[str, float, float]] = [
        *(
            ("BESSELI", 2.5, n)
            for n in (10000001.0, 10500000.0, 11000000.0, 12000000.0, 13000000.0)
        ),
        *(("BESSELK", 1e6, n) for n in (10000001.0, 11000000.0, 13000000.0)),
        *(("BESSELJ", 134217727.0 + d, 0.0) for d in (0.5, 0.75, 0.8, 0.9)),
        *(("BESSELJ", 134217727.0 + d, 1.0) for d in (2.0, 2.3, 2.4, 2.5, 3.0, 3.5)),
        *(("BESSELY", 134217727.0 + d, 0.0) for d in (0.75, 0.8)),
        *(("BESSELY", 134217727.0 + d, 1.0) for d in (2.3, 2.4, 3.0, 3.5)),
        *(("BESSELI", x, 0.0) for x in (200.0, 400.0, 600.0, 700.0, 705.0, 708.0, 709.0, 709.5)),
        *(("BESSELI", x, 1.0) for x in (700.0, 709.0)),
        *(("BESSELI", x, 0.0) for x in (709.6, 709.7, 709.75, 709.77, 709.779, 709.7799)),
        *(("BESSELI", x, 1.0) for x in (709.77, 709.779)),
        *(("BESSELI", x, 0.0) for x in (709.71, 709.72, 709.73, 709.735, 709.74, 709.745)),
    ]
    cases += [Case(f"{f.lower()}_edge2", f"{f}({{1}},{{2}})", (x, n)) for f, x, n in narrow]
    return cases


_BESSEL_N_LARGE = (2e5, 5e5, 1e6, 1e7, 1e8, 2147483647.0, 2147483648.0, 4294967296.0)
_BESSEL_N_MIDDLE = (120.0, 150.0, 200.0, 250.0, 300.0, 400.0, 500.0, 700.0)


# CONVERT ------------------------------------------------------------------------------------

_UNITS: dict[str, tuple[str, ...]] = {
    "g": ("g", "sg", "lbm", "u", "ozm", "grain", "cwt", "shweight", "uk_cwt", "lcwt", "stone",
          "ton", "uk_ton", "LTON", "brton"),
    "m": ("m", "mi", "Nmi", "in", "ft", "yd", "ang", "ell", "ly", "parsec", "pc", "Picapt", "Pica",
          "pica", "survey_mi"),
    "sec": ("sec", "s", "yr", "day", "d", "hr", "mn", "min"),
    "Pa": ("Pa", "p", "atm", "at", "mmHg", "psi", "Torr"),
    "N": ("N", "dyn", "dy", "lbf", "pond"),
    "J": ("J", "e", "c", "cal", "eV", "ev", "HPh", "hh", "Wh", "wh", "flb", "BTU", "btu"),
    "W": ("W", "w", "HP", "h", "PS"),
    "T": ("T", "ga"),
    "K": ("K", "kel", "C", "cel", "F", "fah", "Rank", "Reau"),
    "m3": ("m3", "m^3", "tsp", "tspm", "tbs", "oz", "cup", "pt", "us_pt", "uk_pt", "qt", "uk_qt",
           "gal", "uk_gal", "l", "L", "lt", "ang3", "ang^3", "barrel", "bushel", "ft3", "ft^3",
           "in3", "in^3", "ly3", "ly^3", "mi3", "mi^3", "yd3", "yd^3", "Nmi3", "Nmi^3", "Pica3",
           "Pica^3", "Picapt3", "Picapt^3", "GRT", "regton", "MTON"),
    "m2": ("m2", "m^2", "uk_acre", "us_acre", "ang2", "ang^2", "ar", "ft2", "ft^2", "ha", "in2",
           "in^2", "ly2", "ly^2", "mi2", "mi^2", "Nmi2", "Nmi^2", "Pica2", "Pica^2", "Picapt2",
           "Picapt^2", "yd2", "yd^2", "Morgen"),
    "bit": ("bit", "byte"),
    "m/s": ("m/s", "m/sec", "m/h", "m/hr", "mph", "kn", "admkn"),
}  # fmt: skip
"""Units by category, keyed by the category's base unit, as Excel's documentation names them."""
_DECIMAL_PREFIXES = ("Y", "Z", "E", "P", "T", "G", "M", "k", "h", "da", "e", "d", "c", "m", "u",
                     "n", "p", "f", "a", "z", "y")  # fmt: skip
_BINARY_PREFIXES = ("Yi", "Zi", "Ei", "Pi", "Ti", "Gi", "Mi", "ki")


def convert_family() -> list[Case]:
    """``CONVERT``: every unit to and from its category's base, pairs within categories, the
    prefixes, temperatures, case and spelling, and the number's coercion."""
    cases: list[Case] = []
    form = "CONVERT({1},{2},{3})"
    for base, units in _UNITS.items():
        for unit in units:
            cases.append(Case("to_base", form, (1.0, unit, base)))
            cases.append(Case("from_base", form, (1.0, base, unit)))
        pairs = [(a, b) for a in units for b in units if a != b]
        cases += [Case("pair", form, (2.5, a, b)) for a, b in pairs[:: max(1, len(pairs) // 120)]]
    for prefix in _DECIMAL_PREFIXES:
        for unit in ("g", "m", "sec", "Pa", "J", "W", "l", "bit", "byte", "K", "in", "lbm"):
            cases.append(Case("prefix", form, (1.0, prefix + unit, unit)))
    for prefix in _BINARY_PREFIXES:
        for unit in ("bit", "byte", "m"):
            cases.append(Case("binary_prefix", form, (1.0, prefix + unit, unit)))
    temperatures = ("C", "F", "K", "Rank", "Reau", "mK", "cel", "fah", "kel")
    for value in (-40.0, 0.0, 37.0, 100.0, 1e6):
        cases += [
            Case("temperature", form, (value, a, b)) for a in temperatures for b in temperatures
        ]
    for a, b in (
        ("kg", "KG"), ("KG", "kg"), ("Kg", "g"), ("kg", "g "), (" kg", "g"), ("m", "M"),
        ("mi", "MI"), ("ft", "Ft"), ("g", "m"), ("C", "J"), ("x", "m"), ("m", "x"), ("", "m"),
        ("m", ""), ("lbm", "kg"), ("ozm", "kg"), ("in", "cm"), ("km", "mi"), ("kmi", "m"),
        ("Mmph", "m/s"), ("k m", "m"), ("m2", "cm2"), ("m3", "cm3"), ("m^2", "km^2"),
        ("Gbyte", "byte"), ("Gibyte", "byte"), ("kibit", "bit"), ("dam", "m"), ("em", "m"),
    ):  # fmt: skip
        cases.append(Case("spelling", form, (1.0, a, b)))
    for value in _EDGES:
        cases.append(Case("number", form, (value, "m", "ft")))
    cases.append(Case("unit_number", form, (1.0, 1.0, "m")))
    cases.append(Case("unit_blank", form, (1.0, None, "m")))
    cases.append(Case("unit_error", form, (1.0, NA, "m")))
    # which units take a prefix: k, m and ki on every unit, to the unit itself
    for units in _UNITS.values():
        for unit in units:
            cases += [Case("any_prefix", form, (1.0, p + unit, unit)) for p in ("k", "m", "ki")]
    return cases


def convert_pairs() -> list[Case]:
    """``CONVERT`` at 1, 2.5 and 3 over every ordered pair of units within each category: the
    ratio Excel uses for each pair, and whether its result is that ratio times the number."""
    form = "CONVERT({1},{2},{3})"
    return [
        Case(base.replace("/", "_per_"), form, (v, a, b))
        for base, units in _UNITS.items()
        for a in units
        for b in units
        if a != b
        for v in (1.0, 2.5, 3.0)
    ]


_ODD_NUMBERS = (0.1, 7.3, 1 / 3, 123456.789, 1e-7, math.e, 0.7, 19.99)


def convert_odd() -> list[Case]:
    """``CONVERT`` at odd numbers: each unit to the next in its category and the reverse, each
    unit to itself, prefixes on both sides (decimal, binary, and the two mixed), prefixed units
    to other units, and every pair of temperature scales."""
    form = "CONVERT({1},{2},{3})"
    cases: list[Case] = []
    i = 0
    for units in _UNITS.values():
        for k, unit in enumerate(units):
            other = units[(k + 1) % len(units)]
            cases.append(Case("odd", form, (_ODD_NUMBERS[i % 8], unit, other)))
            cases.append(Case("odd", form, (_ODD_NUMBERS[(i + 3) % 8], other, unit)))
            cases.append(Case("same", form, (_ODD_NUMBERS[(i + 5) % 8], unit, unit)))
            i += 1
    pairs = (("k", "m"), ("m", "k"), ("M", "u"), ("u", "M"), ("G", "n"), ("da", "d"), ("h", "c"),
             ("k", "M"), ("c", "k"), ("E", "a"))  # fmt: skip
    for unit in ("m", "g", "J", "Pa", "l", "sec", "W", "m2", "m3"):
        for a, b in pairs:
            cases += [Case("prefixes", form, (v, a + unit, b + unit)) for v in (7.3, 1 / 3)]
    prefixed = (("km", "mi"), ("mi", "km"), ("kJ", "BTU"), ("mg", "ozm"), ("kPa", "psi"),
                ("ml", "tsp"), ("km2", "ha"), ("ha", "km2"), ("cm3", "in3"),
                ("kW", "HP"))  # fmt: skip
    for a, b in prefixed:
        cases += [Case("prefixed_unit", form, (v, a, b)) for v in (0.1, 7.3, 123456.789)]
    for a, b in (("kibyte", "kbyte"), ("Mibit", "kbit"), ("kbyte", "Mibit"), ("Gibyte", "Mbyte"),
                 ("Mibyte", "kibyte"), ("kbit", "kibit")):  # fmt: skip
        cases += [Case("binary", form, (v, a, b)) for v in (7.3, 1 / 3)]
    scales = ("C", "F", "K", "Rank", "Reau")
    for a in scales:
        for b in scales:
            if a != b:
                cases += [Case("temperature", form, (v, a, b)) for v in (7.3, 1 / 3, 98.6)]
    cases += [Case("temperature", form, (v, "fah", "Reau")) for v in (-0.1, 123456.789, 212.0)]
    return cases


def iteration_steps() -> list[Case]:
    """``IRR`` and ``RATE`` where the number of Newton steps decides the outcome: ``IRR`` of -1
    and X from 3E6 to 1E9 (from 0.1, 27 to 38 of xlrecalc's steps), ``RATE(n,-1,n/2)``, and
    ``RATE`` from far guesses chosen to take 26 to 40 steps of Newton's method on the
    present-value form, halving at -100% (``RATE``'s method takes other counts)."""
    cases = [
        Case("irr_x", f"IRR({{-1,{x}}})")
        for x in (3000000, 4000000, 5000000, 6000000, 7000000, 8000000, 9000000, 10000000,
                  15000000, 20000000, 40000000, 100000000, 300000000, 1000000000)
    ]  # fmt: skip
    cases += [
        Case("rate_n", "RATE({1},-1,{2})", (n, n / 2))
        for n in (100.0, 200.0, 300.0, 500.0, 1000.0, 1500.0)
    ]
    for loan, guesses in (
        ((48.0, -200.0, 8000.0), (8.0, 20.0, 40.0, 80.0)),
        ((60.0, -50.0, 2000.0), (8.0, 10.0, 20.0, 40.0, 80.0, 200.0)),
        ((120.0, -100.0, 8000.0), (5.0, 12.0, 25.0, 100.0, 200.0)),
        ((360.0, -1000.0, 200000.0), (60.0,)),
    ):
        cases += [Case("rate_guess", "RATE({1},{2},{3},0,0,{4})", (*loan, g)) for g in guesses]
    return cases


_RATE_TILES = ((60, 7), (70, 5), (138, 1.5), (58, 8), (62, 7), (72, 5), (94, 3), (60, 8), (68, 6),
               (64, 7), (122, 2), (84, 4), (62, 8), (66, 7), (86, 4), (78, 5), (64, 8), (68, 7),
               (74, 6), (66, 8), (70, 7), (82, 5), (76, 6), (92, 4))  # fmt: skip
"""(n, guess) of RATE(n,-200,120*n): Newton's paths of 128 to 152 steps, none overshooting."""


def rate_method() -> list[Case]:
    """``RATE`` where its limits decide the outcome: ``RATE(n,-1,n/2)`` for n from 100 to 2000;
    loans from far guesses whose Newton paths take 128 to 152 steps; and two families of
    negative guesses whose steps multiply the equation's value by from about 20 to about 60,000
    before converging (``RATE(4,0,-1000,1100)`` from -0.47 to -0.75, ``RATE(12,0,-1000,2000)``
    from -0.05 to -0.30, each by 0.01)."""
    cases = [
        Case("n", "RATE({1},-1,{2})", (n, n / 2))
        for n in (100.0, 200.0, 300.0, 500.0, 700.0, 1000.0, 1200.0, 1500.0, 2000.0)
    ]
    form = "RATE({1},{2},{3},{4},0,{5})"
    cases += [
        Case("limit", form, (float(n), -200.0, 120.0 * n, 0.0, float(g))) for n, g in _RATE_TILES
    ]
    cases += [
        Case("growth", form, (4.0, 0.0, -1000.0, 1100.0, round(-k / 100, 2))) for k in range(47, 76)
    ]
    cases += [
        Case("growth", form, (12.0, 0.0, -1000.0, 2000.0, round(-k / 100, 2))) for k in range(5, 31)
    ]
    return cases


_XM_D0 = 44000.0
"""The first date of every ``xirr_method`` flow (2020-06-19); a year later is 365 days on."""
_XM_TWO = "XIRR({1}:{2},{3}:{4},{5})"
_XM_THREE = "XIRR({1}:{3},{4}:{6},{7})"


def _xm_two_roots(r1: float, r2: float, k: float) -> tuple[float, float, float]:
    """Yearly flows (a, b, c) whose XNPV has the roots r1 and r2: k(u - u1)(u - u2), u = 1/(1+r)."""
    u1, u2 = 1 / (1 + r1), 1 / (1 + r2)
    return k * u1 * u2, -k * (u1 + u2), k


def xirr_method() -> list[Case]:
    """``XIRR``'s scan and bisection where they decide the outcome.

    The top of the upward scan: roots 1.5 * 2^j for j from 46 to 218 by 4 (about 1E14 to 7E65)
    of two flows a day apart, from the guesses 0, 0.1, 1000 and 1E10, and six roots from 1E18 to
    1E60 over five years. Negative guesses from -0.01 to -0.999999 against roots from -0.9 to
    0.1, a pair of negative roots and a root at 0, and guesses of -1 and below. A root of -0.5
    from guesses of 0.5 to 10. Single roots of random flows on random dates, six on fractional
    dates. Flows with two and three roots, mirrored, from guesses below, between and above them;
    a root at 0 and its twin moved 1E-7 away; roots 0.13 and 23 from the guess 0.02.
    """
    cases: list[Case] = []
    add = cases.append
    for g in (0.0, 0.1, 1000.0, 1e10):
        for j in range(46, 219, 4):
            v = 100.0 * (1.0 + 1.5 * 2.0**j) ** (1 / 365)
            add(Case("top", _XM_TWO, (-100.0, v, _XM_D0, _XM_D0 + 1, g)))
    for e in (18, 24, 30, 40, 50, 60):
        v = 100.0 * (1.0 + 10.0**e) ** (1826 / 365)  # 2020-06-19 to 2025-06-19
        add(Case("top", _XM_TWO, (-100.0, v, _XM_D0, _XM_D0 + 1826, 0.1)))
    for v in (97.0, 70.0, 38.0, 10.0, 110.0):
        for g in (-0.01, -0.1, -0.5, -0.9, -0.999999):
            add(Case("negative guess", _XM_TWO, (-100.0, v, _XM_D0, _XM_D0 + 365, g)))
    for g in (-1.0, -1.000001, -1.5):
        add(Case("negative guess", _XM_TWO, (-100.0, 70.0, _XM_D0, _XM_D0 + 365, g)))
    pair = _xm_two_roots(-0.2, -0.5, -100.0)
    for g in (-0.1, -0.3, -0.6, -0.9, 0.1):
        add(Case("negative guess", _XM_THREE, (*pair, _XM_D0, _XM_D0 + 365, _XM_D0 + 730, g)))
    for g in (-0.1, -0.5):
        add(Case("negative guess", _XM_TWO, (-100.0, 100.0, _XM_D0, _XM_D0 + 365, g)))
    for g in (0.5, 0.9, 0.99, 1.0, 1.5, 2.0, 10.0):
        add(Case("guess one or more", _XM_TWO, (-100.0, 50.0, _XM_D0, _XM_D0 + 365, g)))
    rng = random.Random(20261123)
    for k in range(26):
        n = rng.randint(3, 6)
        flows = [-round(rng.uniform(500, 5000), 2)]
        flows += [round(rng.uniform(50, 3000), 2) for _ in range(n - 1)]
        days = sorted(rng.sample(range(1, 3000), n - 1))
        if k < 20:
            dates = [_XM_D0, *(_XM_D0 + d for d in days)]
            tag = "single"
        else:
            dates = [_XM_D0 + 0.75, *(_XM_D0 + d + round(rng.uniform(0.01, 0.99), 2) for d in days)]
            tag = "fractional dates"
        g = rng.choice((0.1, 0.0, 0.05, 0.5, 3.0))
        form = f"XIRR({{1}}:{{{n}}},{{{n + 1}}}:{{{2 * n}}},{{{2 * n + 1}}})"
        add(Case(tag, form, (*flows, *dates, g)))
    yearly = (_XM_D0, _XM_D0 + 365, _XM_D0 + 730)
    two = (-100.0, 230.0, -132.0)  # roots 0.1 and 0.2
    for flows in (two, tuple(-v for v in two)):
        for g in (0.01, 0.05, 0.15, 0.3, 1.0):
            add(Case("several roots", _XM_THREE, (*flows, *yearly, g)))
    u = [1 / 1.1, 1 / 1.3, 1 / 1.6]  # roots 0.1, 0.3 and 0.6: -100(u-u1)(u-u2)(u-u3)
    three = (
        100.0 * u[0] * u[1] * u[2],
        -100.0 * (u[0] * u[1] + u[0] * u[2] + u[1] * u[2]),
        100.0 * (u[0] + u[1] + u[2]),
        -100.0,
    )
    four = "XIRR({1}:{4},{5}:{8},{9})"
    for flows in (three, tuple(-v for v in three)):
        for g in (0.05, 0.2, 0.4, 1.0):
            add(Case("several roots", four, (*flows, *yearly, _XM_D0 + 1095, g)))
    for flows in ((-1.0, 2.5, -1.5), (1.0, -2.5, 1.5), (-1.0, 2.5, -1.5 + 1e-7)):
        for g in (0.1, 1.0):
            add(Case("several roots", _XM_THREE, (*flows, *yearly, g)))
    far = _xm_two_roots(0.13, 23.0, -1000.0)
    for g in (0.02, 0.1):
        add(Case("several roots", _XM_THREE, (*far, *yearly, g)))
    return cases


_XN_DATES = (_XM_D0, _XM_D0 + 213, _XM_D0 + 578)
"""Three dates of the flows of ``xirr_nan``: a first outflow, a second one 213 days on, a return."""


def _xn_flows(root: float, sign: float) -> tuple[float, float, float]:
    """(-1000, -100, c) times ``sign``, with c making ``root`` XNPV's one root."""
    t = 1.0 + root
    y1, y2 = 213 / 365, 578 / 365
    c = (1000.0 + 100.0 / t**y1) * t**y2
    return -1000.0 * sign, -100.0 * sign, c * sign


def xirr_nan() -> list[Case]:
    """``XIRR`` of flows (-, -, +) with one negative root, where XNPV at -1 is -inf + inf.

    Roots -0.2, -0.5, -0.7 and -0.9, each with no guess and with the guesses 0, 0.5, -0.1 and
    -0.5; then the flows' mirror image (+, +, -) for the roots -0.5 and -0.9, with no guess and
    from -0.5.
    """
    cases: list[Case] = []
    for root in (-0.2, -0.5, -0.7, -0.9):
        flows = _xn_flows(root, 1.0)
        cases.append(Case("nan", "XIRR({1}:{3},{4}:{6})", (*flows, *_XN_DATES)))
        for g in (0.0, 0.5, -0.1, -0.5):
            cases.append(Case("nan", _XM_THREE, (*flows, *_XN_DATES, g)))
    for root in (-0.5, -0.9):
        flows = _xn_flows(root, -1.0)
        cases.append(Case("nan mirrored", "XIRR({1}:{3},{4}:{6})", (*flows, *_XN_DATES)))
        cases.append(Case("nan mirrored", _XM_THREE, (*flows, *_XN_DATES, -0.5)))
    return cases


def xirr_sign_rules() -> list[Case]:
    """``XIRR`` where a sign change below 0 runs away from the first flow's sign, or -1 is NaN.

    Two roots either side of 0 (-0.05 and 0.08, -0.2 and 0.12) from the guesses 0.1, 0.02 and
    0.5, and the first pair mirrored; two positive roots (0.03 and 0.4) from 0.01 and 0.1; two
    negative roots (-0.3 and -0.6, -0.15 and -0.45) from three guesses each; and four yearly
    flows whose latest has the first flow's sign, so that XNPV at -1 is -inf + inf and its limit
    there has the first flow's sign, from 0.1, 0.5 and -0.2.
    """
    cases: list[Case] = []
    yearly = (_XM_D0, _XM_D0 + 365, _XM_D0 + 730)
    for roots, k, guesses in (
        ((-0.05, 0.08), -100.0, (0.1, 0.02, 0.5)),
        ((-0.2, 0.12), -100.0, (0.1, 0.02, 0.5)),
        ((-0.05, 0.08), 100.0, (0.1, 0.02)),
        ((0.03, 0.4), -100.0, (0.01, 0.1)),
        ((-0.3, -0.6), -100.0, (-0.4, -0.2, 0.1)),
        ((-0.15, -0.45), -100.0, (-0.3, -0.05, 0.1)),
    ):
        flows = _xm_two_roots(*roots, k)
        for g in guesses:
            cases.append(Case("two roots", _XM_THREE, (*flows, *yearly, g)))
    four = "XIRR({1}:{4},{5}:{8},{9})"
    dates = (*yearly, _XM_D0 + 1095)
    for flows in ((-1000.0, 600.0, 700.0, -50.0), (-500.0, 900.0, -300.0, -20.0)):
        for g in (0.1, 0.5, -0.2):
            cases.append(Case("latest like first", four, (*flows, *dates, g)))
    return cases


# Whole columns and rows ----------------------------------------------------------------------
#
# References to whole columns and rows, where the cells past the data count: sizes, blanks counted,
# reads past the last value, OFFSET, an empty column, and whole rows. Formulas are plain (not array
# formulas), so a whole column becomes an array only where a function takes one. The data: Z1:Z10
# (text and numbers, Z6 blank), AA1:AA10 (1 to 10), one value at AB1048576, AC empty, and row 1000
# in BA:BE (below the cases).

_WHOLE_TABLE: dict[str, Input] = {
    **{f"Z{r}": v for r, v in enumerate(["a", 2.0, "b", 4.0, "c", None, 7.0, "d", 9.0, "e"], 1)
       if v is not None},
    **{f"AA{r}": float(r) for r in range(1, 11)},
    "AB1048576": 5.0,
    "BA1000": 1.0,
    "BB1000": "x",
    "BD1000": 3.0,
    "BE1000": True,
}  # fmt: skip


def whole_columns() -> list[Case]:
    xm = "_xlfn.XMATCH"
    forms = [
        # sizes
        "ROWS(Z:Z)",
        "ROWS(Z:Z*1)",
        'COLUMNS(Z:AA&"")',
        "COLUMNS(1000:1000)",
        "ROWS(1000:1000)",
        # blanks counted
        "COUNTBLANK(Z:Z)",
        'SUMPRODUCT(--(Z:Z=""))',
        "SUMPRODUCT(--ISBLANK(Z:Z))",
        'COUNTIF(Z:Z,"")',
        'COUNTIF(Z:Z,"<>")',
        "SUMPRODUCT(--ISNUMBER(Z:Z))",
        'SUMPRODUCT(--(Z:AA=""))',
        'SUMPRODUCT(--(AB:AB<>""))',
        # past the last value
        "INDEX(Z:Z,20)",
        "INDEX(Z:Z,1048576)",
        "INDEX(Z:Z*1,1048576)",
        'INDEX(Z:Z&"",20)',
        'MATCH("",Z:Z&"",0)',
        'MATCH(TRUE,INDEX(Z:Z="",0),0)',
        f'{xm}("",Z:Z&"",0,-1)',
        'LOOKUP(2,1/(Z:Z<>""),Z:Z)',
        'LOOKUP(2,1/(AB:AB<>""),AB:AB)',
        'LOOKUP(2,1/(AB:AB<>""),ROW(AB:AB))',
        "MATCH(5,AB:AB,0)",
        "INDEX(AB:AB,1048576)",
        "SUMPRODUCT(AB:AB*1)",
        "SUMPRODUCT((AA:AA>5)*AA:AA)",
        'SUMPRODUCT((Z:Z="b")*AA:AA)',
        "MATCH(0,AA:AA*1,0)",
        f"{xm}(0,AA:AA*1,0,-1)",
        # extremes over the cells past the data
        "SUMPRODUCT(MIN(AA:AA*1))",
        "SUMPRODUCT(MAX(-AA:AA))",
        "SUMPRODUCT(MAX(AA:AA))",
        'SUMPRODUCT(AND(Z:Z<>"x"))',
        'SUMPRODUCT(OR(Z:Z=""))',
        # OFFSET from a whole column
        "ROWS(OFFSET(Z:Z,0,1))",
        "OFFSET(Z:Z,1,0)",
        "ROWS(OFFSET(Z:Z,1,0))",
        "SUM(OFFSET(Z:Z,0,1))",
        "ROWS(OFFSET(Z:Z,0,0,10))",
        "SUM(OFFSET(AA1,0,0,1048576))",
        "ROWS(OFFSET(AA1,1,0,1048576))",
        # an empty column
        "COUNTBLANK(AC:AC)",
        "COUNTA(AC:AC)",
        'SUMPRODUCT((AC:AC="")*1)',
        'SUMPRODUCT(--(AC:AC<>""))',
        "MAX(AC:AC)",
        "SUMPRODUCT(MAX(AC:AC*1))",
        "INDEX(AC:AC,1)",
        "MATCH(0,AC:AC,0)",
        "MATCH(0,AC:AC*1,0)",
        'LOOKUP(2,1/(AC:AC<>""),AC:AC)',
        # whole rows
        'SUMPRODUCT(--(1000:1000<>""))',
        'SUMPRODUCT(--(1000:1000=""))',
        "COUNTBLANK(1000:1000)",
        "SUMPRODUCT(--ISNUMBER(1000:1000))",
        'LOOKUP(2,1/(1000:1000<>""),1000:1000)',
        'SUMPRODUCT(--(BA:BE<>""))',
        'MATCH("x",1000:1000,0)',
        "INDEX(1000:1000,16384)",
    ]
    cases = [Case("whole", f) for f in forms]
    # MATCH given one value as its lookup array (a plain formula reduces Z:Z&"" to its own row)
    scalar = [
        "MATCH(0,0,0)", "MATCH(1,1,0)", 'MATCH("a","a",0)', 'MATCH("","",0)', 'MATCH("",{""},0)',
        'MATCH("",AC1,0)', 'MATCH("",AC1&"",0)', "MATCH(0,AC1*1,0)", "MATCH(1,AA1*1,0)",
        'MATCH("a",Z1&"",0)', "MATCH(1,AA1,0)", "MATCH(TRUE,TRUE,0)", "MATCH(1,1)", "MATCH(1,1,-1)",
        'MATCH("a",Z:Z&"",0)', "MATCH(2,AA:AA*1,0)", 'MATCH("",Z1:Z1&"",0)', 'MATCH("x","",0)',
        'MATCH("","a",0)', 'MATCH("a","a",1)', 'MATCH("a","a",-1)', 'MATCH("a","b")',
        'MATCH(1,"1",0)', 'MATCH(1,"a")', 'MATCH(TRUE,"TRUE",0)', 'MATCH("a",AA1:AB2,0)',
    ]  # fmt: skip
    return cases + [Case("match_scalar", f) for f in scalar]


_AGGREGATE_TABLE: dict[str, Input] = {
    # CA: numbers among text, a logical and a blank; CB: errors among numbers; CC: nested
    # SUBTOTAL and AGGREGATE cells; CD: errors and text only; CE: 1 to 5.
    "CA1": 4.0, "CA2": 2.0, "CA3": "x", "CA4": True, "CA6": 7.0, "CA7": 1.5, "CA8": 10.0,
    "CB1": 3.0, "CB2": FormulaInput("=1/0"), "CB3": 5.0, "CB4": NA, "CB5": 8.0, "CB6": "t",
    "CC1": 2.0, "CC2": 6.0, "CC3": FormulaInput("=SUBTOTAL(9,CC1:CC2)"),
    "CC4": FormulaInput("=_xlfn.AGGREGATE(9,0,CC1:CC2)"), "CC5": 1.0,
    "CC6": FormulaInput("=SUM(CC1:CC2)"),
    "CD1": NA, "CD2": FormulaInput("=1/0"), "CD3": "a",
    "CE1": 1.0, "CE2": 2.0, "CE3": 3.0, "CE4": 4.0, "CE5": 5.0,
    # TRIMRANGE: data in CG3:CH6 inside CF1:CJ10, a formula's empty text in CJ8, a blank
    # between; CL1:CL5 empty.
    "CG3": 1.0, "CH3": 2.0, "CG4": "a", "CH6": 4.0, "CG6": FormulaInput("=CG3+1"),
    "CJ8": FormulaInput('=""'),
}  # fmt: skip


def aggregate_family() -> list[Case]:
    """AGGREGATE over every function and option, PERCENTOF, TRIMRANGE through its sizes."""
    cases: list[Case] = []
    add = cases.append
    refs = ("CA1:CA8", "CB1:CB6", "CC1:CC6", "CD1:CD3")
    for fn in range(1, 14):
        for option in range(8):
            for r in refs:
                add(Case("aggregate", f"_xlfn.AGGREGATE({fn},{option},{r})"))
    ks = {14: "2", 15: "2", 16: "0.3", 17: "1", 18: "0.3", 19: "1"}
    for fn, k in ks.items():
        for option in range(8):
            for r in refs:
                add(Case("aggregate", f"_xlfn.AGGREGATE({fn},{option},{r},{k})"))
    aggregate_more = [
        # the reference form over arrays and several references; the array form over arrays
        "_xlfn.AGGREGATE(9,0,{1,2,3})", "_xlfn.AGGREGATE(9,6,CB1:CB6*1)",
        "_xlfn.AGGREGATE(9,0,CA1:CA3,CE1:CE5)", "_xlfn.AGGREGATE(9,6,CB1:CB6,CE1:CE5)",
        "_xlfn.AGGREGATE(9,0,5)", "_xlfn.AGGREGATE(4,0,CE1:CE5,10)",
        "_xlfn.AGGREGATE(14,6,CE1:CE5/(CE1:CE5>2),1)", "_xlfn.AGGREGATE(15,6,CB1:CB6/1,2)",
        "_xlfn.AGGREGATE(14,0,{4,1,8},1)", "_xlfn.AGGREGATE(14,6,{4,1,8}/{1,0,1},2)",
        "_xlfn.AGGREGATE(14,0,CE1:CE5,{1,2})", "_xlfn.AGGREGATE(16,0,CE1:CE5,{0.25,0.5})",
        # k out of range or fractional; k omitted
        "_xlfn.AGGREGATE(14,0,CE1:CE5,0)", "_xlfn.AGGREGATE(14,0,CE1:CE5,6)",
        "_xlfn.AGGREGATE(14,0,CE1:CE5,1.7)", "_xlfn.AGGREGATE(16,0,CE1:CE5,1.5)",
        "_xlfn.AGGREGATE(17,0,CE1:CE5,4.5)", "_xlfn.AGGREGATE(18,0,CE1:CE5,0)",
        "_xlfn.AGGREGATE(19,0,CE1:CE5,0)", "_xlfn.AGGREGATE(14,0,CE1:CE5)",
        "_xlfn.AGGREGATE(14,0,CE1:CE5,\"2\")", "_xlfn.AGGREGATE(14,0,CE1:CE5,TRUE)",
        # function and option numbers out of range, fractional, as text, as logicals, empty
        "_xlfn.AGGREGATE(0,0,CE1:CE5)", "_xlfn.AGGREGATE(20,0,CE1:CE5)",
        "_xlfn.AGGREGATE(9.7,0,CE1:CE5)", "_xlfn.AGGREGATE(-1,0,CE1:CE5)",
        "_xlfn.AGGREGATE(\"9\",0,CE1:CE5)", "_xlfn.AGGREGATE(TRUE,0,CE1:CE5)",
        "_xlfn.AGGREGATE(9,8,CE1:CE5)", "_xlfn.AGGREGATE(9,-1,CE1:CE5)",
        "_xlfn.AGGREGATE(9,2.5,CE1:CE5)", "_xlfn.AGGREGATE(9,\"6\",CB1:CB6)",
        "_xlfn.AGGREGATE(9,,CB1:CB6)", "_xlfn.AGGREGATE(9,,CC1:CC6)",
        "_xlfn.AGGREGATE(109,0,CE1:CE5)", "_xlfn.AGGREGATE(9,0,CL1:CL5)",
        "_xlfn.AGGREGATE(1,0,CL1:CL5)", "_xlfn.AGGREGATE(4,6,CD1:CD3)",
        "_xlfn.AGGREGATE(#N/A,0,CE1:CE5)", "_xlfn.AGGREGATE(9,#N/A,CE1:CE5)",
        "_xlfn.AGGREGATE(14,6,CE1:CE5,#N/A)", "_xlfn.AGGREGATE(9,0,CE1:CE5 CE3:CE4)",
        "_xlfn.AGGREGATE(9,0,(CE1:CE2,CE4:CE5))", "SUM(_xlfn.AGGREGATE(9,0,CE1:CE5),1)",
    ]  # fmt: skip
    cases += [Case("aggregate", f) for f in aggregate_more]
    percentof = [
        "_xlfn.PERCENTOF(CE1:CE2,CE1:CE5)", "_xlfn.PERCENTOF(CE5,CE1:CE5)",
        "_xlfn.PERCENTOF(CA1:CA8,CA1:CA8)", "_xlfn.PERCENTOF(CA1:CA4,CE1:CE5)",
        "_xlfn.PERCENTOF(CB1:CB3,CE1:CE5)", "_xlfn.PERCENTOF(CE1:CE5,CB1:CB6)",
        "_xlfn.PERCENTOF(CE1,CL1:CL5)", "_xlfn.PERCENTOF(0,CE1:CE5)",
        "_xlfn.PERCENTOF(3,12)", "_xlfn.PERCENTOF(-3,12)", "_xlfn.PERCENTOF(3,-12)",
        "_xlfn.PERCENTOF(3,0)", "_xlfn.PERCENTOF({1,2},{1,2,3,4})",
        "_xlfn.PERCENTOF(\"3\",12)", "_xlfn.PERCENTOF(3,\"12\")", "_xlfn.PERCENTOF(TRUE,4)",
        "_xlfn.PERCENTOF(\"x\",4)", "_xlfn.PERCENTOF(CA3,CE1:CE5)", "_xlfn.PERCENTOF(CA4,CE1:CE5)",
        "_xlfn.PERCENTOF(CA5,CE1:CE5)", "_xlfn.PERCENTOF(#N/A,4)", "_xlfn.PERCENTOF(1,#DIV/0!)",
        "_xlfn.PERCENTOF(CE1:CE5>2,CE1:CE5)", "_xlfn.PERCENTOF(CC1:CC6,CC1:CC6)",
        "_xlfn.PERCENTOF(CE1:CE2,CE1:CE5)*100",
        "_xlfn.PERCENTOF(,4)", "_xlfn.PERCENTOF(1,)",
    ]  # fmt: skip
    cases += [Case("percentof", f) for f in percentof]
    trim = []
    for r in ("CF1:CJ10", "CG3:CH6", "CF1:CF10", "CL1:CL5", "CF1:CH6", "CG1:CI4"):
        for rows_cols in ("", ",0", ",1", ",2", ",3", ",3,0", ",0,1", ",0,2", ",3,3", ",1,2"):
            arg = f"_xlfn.TRIMRANGE({r}{rows_cols})"
            trim += [f"ROWS({arg})", f"COLUMNS({arg})"]
    trim += [
        "SUM(_xlfn.TRIMRANGE(CF1:CJ10))", "COUNTA(_xlfn.TRIMRANGE(CF1:CJ10))",
        "INDEX(_xlfn.TRIMRANGE(CF1:CJ10),1,1)", "INDEX(_xlfn.TRIMRANGE(CF1:CJ10),2,1)",
        "ROW(_xlfn.TRIMRANGE(CF1:CJ10))", "COLUMN(_xlfn.TRIMRANGE(CF1:CJ10))",
        "ISREF(_xlfn.TRIMRANGE(CF1:CJ10))", "ROWS(_xlfn.TRIMRANGE(CF1:CJ10,4))",
        "ROWS(_xlfn.TRIMRANGE(CF1:CJ10,-1))", "ROWS(_xlfn.TRIMRANGE(CF1:CJ10,1.5))",
        "ROWS(_xlfn.TRIMRANGE(CF1:CJ10,,2))", "ROWS(_xlfn.TRIMRANGE(CF1:CJ10,\"2\"))",
        "ROWS(_xlfn.TRIMRANGE(CF1:CJ10,TRUE))", "ROWS(_xlfn.TRIMRANGE({1,2;3,4}))",
        "ROWS(_xlfn.TRIMRANGE(5))", "_xlfn.TRIMRANGE(CG3)", "_xlfn.TRIMRANGE(CL1)",
        "ROWS(_xlfn.TRIMRANGE(CF:CF))", "COLUMNS(_xlfn.TRIMRANGE(3:3))",
        "ROWS(_xlfn.TRIMRANGE(CJ1:CJ10))", "ROWS(_xlfn.TRIMRANGE(CF1:CJ10,#N/A))",
        "SUM(_xlfn.TRIMRANGE(CG3:CH6 CG4:CH10))",
    ]  # fmt: skip
    cases += [Case("trimrange", f) for f in trim]
    return cases


_REGEX_TABLE: dict[str, Input] = {
    "DA1": "apple", "DA2": "Banana", "DA3": "cherry42", "DA4": "date", "DA5": "x.y",
    "DA6": "BANANA", "DB1": 1.0, "DB2": 2.0, "DB3": 3.0, "DB4": 4.0, "DB5": 5.0, "DB6": 6.0,
}  # fmt: skip


def _q(text: str) -> str:
    """``text`` as a formula's string literal, a tab or line break joined in by ``CHAR``."""
    literal = '"' + text.replace('"', '""') + '"'
    for char in "\t\n\r":
        literal = literal.replace(char, f'"&CHAR({ord(char)})&"')
    return literal


def regex_family() -> list[Case]:
    """REGEXTEST, REGEXEXTRACT, REGEXREPLACE and XLOOKUP/XMATCH's regular-expression mode.

    The patterns probe where PCRE2's syntax and Unicode handling might differ from other engines.
    """
    cases: list[Case] = []
    add = cases.append
    pairs = [
        ("abc", "b"),
        ("abc", "^b"),
        ("abc", "c$"),
        ("ABC", "b"),
        ("abc", ""),
        ("", "^$"),
        ("", "a*"),
        ("a1b2", "\\d"),
        ("abc", "\\d"),
        ("é", "\\w"),
        ("ß", "\\w"),
        ("٣", "\\d"),
        ("x y", "\\s"),
        ("x\u00a0y", "\\s"),
        ("x\u3000y", "\\s"),
        ("ab", "\\bb"),
        ("a b", "\\bb"),
        ("é b", "\\b\\w"),
        ("Straße", "(?i)STRASSE"),
        ("ǅ", "(?i)ǆ"),
        ("K", "(?i)\u212a"),
        ("abc", "[[:alpha:]]"),
        ("123", "^[[:digit:]]+$"),
        ("a\tb", "\\h"),
        ("a\tb", "\\t"),
        ("abc", "a\\Kb"),
        ("a.b", "\\Q.\\E"),
        ("abc", "\\Aabc\\z"),
        ("abc", "abc\\Z"),
        ("aaa", "(?>a+)a"),
        ("aaa", "a++a"),
        ("aaa", "a+?"),
        ("xbcx", "(?<=a|bc)x"),
        ("ax", "(?<=a)x"),
        ("abab", "(ab)\\1"),
        ("abab", "(?<n>ab)\\k<n>"),
        ("abab", "(?P<n>ab)(?P=n)"),
        ("abab", "(?'n'ab)\\k'n'"),
        ("ab", "(?|(a)|(b))\\1"),
        ("(a(b))", "\\((?:[^()]|(?R))*\\)"),
        ("ab", "(a)?(?(1)b|c)"),
        ("cb", "(a)?(?(1)b|c)"),
        ("ABC", "(?i)abc"),
        ("abc", "(?x) a b c "),
        ("aéz", "\\p{L}+"),
        ("aBc", "\\p{Lu}"),
        ("é", "^\\X$"),
        ("😀", "^.$"),
        ("😀", "^..$"),
        ("aaa", "a{,2}"),
        ("aa", "^a{2}$"),
        ("abc", "("),
        ("abc", "[a"),
        ("abc", "*a"),
        ("abc", "a{2,1}"),
        ("abc", "\\"),
        ("a+b", "a\\+b"),
        ("abc", "[^a]"),
        ("a-b", "[a\\-z]"),
        ("abc", "a|"),
        ("Ab", "[a-z]"),
        ("abc", "(?-i)ABC"),
        ("abc", "\\x61"),
        ("abc", "\\x{62}"),
        ("abc", "\\o{143}"),
        ("abc", "\\cA"),
        ("abc", "\\N"),
        ("abc", "a(?#note)b"),
        ("abc", "(*UCP)\\w"),
        ("aB", "(?i:b)"),
        ("ab", "a(?=b)"),
        ("ac", "a(?!b)"),
        ("1,234", "^\\d{1,3}(,\\d{3})*$"),
    ]
    for text, pattern in pairs:
        add(Case("regextest", f"_xlfn.REGEXTEST({_q(text)},{_q(pattern)})"))
        add(Case("regexextract", f"_xlfn.REGEXEXTRACT({_q(text)},{_q(pattern)})"))
    for text, pattern in (("a\nb", "a.b"), ("a\nb", "(?s)a.b"), ("a\nb", "^b"),
                          ("a\nb", "(?m)^b"), ("a\nb", "a$"), ("a\r\nb", "a\\Rb"),
                          ("a\nb", "a\\vb"), ("a\nb", "a\\nb")):  # fmt: skip
        add(Case("regextest", f"_xlfn.REGEXTEST({_q(text)},{_q(pattern)})"))
    for case in ("0", "1", "2", "TRUE", '"x"', "-1", "1.5", ""):
        add(Case("regextest", f'_xlfn.REGEXTEST("ABC","b",{case})'))
        add(Case("regexextract", f'_xlfn.REGEXEXTRACT("ABC","b",0,{case})'))
        add(Case("regexreplace", f'_xlfn.REGEXREPLACE("ABC","b","x",0,{case})'))
    for value in ("123", "TRUE", "1.5", "#N/A", '{"a","b"}', "A1:A2", '""'):
        add(Case("regextest", f'_xlfn.REGEXTEST({value},"\\d")'))
    add(Case("regextest", '_xlfn.REGEXTEST("a",#DIV/0!)'))
    add(Case("regextest", '_xlfn.REGEXTEST("a",1)'))
    text = "a1b22c333"
    for mode in ("0", "1", "2", "3", "-1", "1.5", "", '"1"'):
        for pattern in ("\\d+", "([a-z])(\\d+)", "x", "(?<l>[a-z])(?<d>\\d)", "(a)|(b)"):
            arg = f"_xlfn.REGEXEXTRACT({_q(text)},{_q(pattern)},{mode})"
            add(Case("regexextract", f"COLUMNS({arg})"))
            add(Case("regexextract", f"ROWS({arg})"))
            add(Case("regexextract", f'_xlfn.TEXTJOIN("|",FALSE,{arg})'))
    add(Case("regexextract", '_xlfn.REGEXEXTRACT("abc","(x)?b",2)'))
    add(Case("regexextract", '_xlfn.TEXTJOIN("|",FALSE,_xlfn.REGEXEXTRACT("abc","(x)?b",2))'))
    for occurrence in ("0", "1", "2", "3", "-1", "-2", "-3", "5", "1.5", ""):
        add(Case("regexreplace", f'_xlfn.REGEXREPLACE("a1b2c3","\\d","#",{occurrence})'))
    for replacement in ("$1", "$0", "${1}", "$$", "\\1", "$10", "${n}", "$&", "$2$1", "$", "x$9",
                        "${0}", "\\$1", "$+", "$_", "${n}!"):  # fmt: skip
        pattern = "(?<n>[a-z])(\\d)"
        add(Case("regexreplace",
                 f'_xlfn.REGEXREPLACE("a1b2",{_q(pattern)},{_q(replacement)})'))  # fmt: skip
    for text, pattern, rep in (("abc", "", "-"), ("abc", "x*", "-"), ("aaa", "a", ""),
                               ("ABC", "b", "x"), ("abc", "(", "x"), ("é", "\\w", "x"),
                               ("😀b", ".", "x"), ("abc", "(?<=a)", "|")):  # fmt: skip
        add(Case("regexreplace", f"_xlfn.REGEXREPLACE({_q(text)},{_q(pattern)},{_q(rep)})"))
    lookups = [
        '_xlfn.XLOOKUP("^b",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP("^B",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP("\\d+$",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP("a",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP("a",DA1:DA6,DB1:DB6,"none",3,-1)',
        '_xlfn.XLOOKUP("a",DA1:DA6,DB1:DB6,"none",3,2)',
        '_xlfn.XLOOKUP("a",DA1:DA6,DB1:DB6,"none",3,-2)',
        '_xlfn.XLOOKUP("x.y",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP("^x\\.y$",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP("zzz",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP("zzz",DA1:DA6,DB1:DB6,,3)',
        '_xlfn.XLOOKUP("(",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP("",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP("^$",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XLOOKUP(1,DB1:DB6,DA1:DA6,"none",3)',
        '_xlfn.XLOOKUP("^[0-9]$",DB1:DB6,DA1:DA6,"none",3)',
        '_xlfn.XLOOKUP("(?i)^banana$",DA1:DA6,DB1:DB6,"none",3,-1)',
        '_xlfn.XLOOKUP("ANANA",DA1:DA6,DB1:DB6,"none",3)',
        '_xlfn.XMATCH("^b",DA1:DA6,3)',
        '_xlfn.XMATCH("an",DA1:DA6,3,-1)',
        '_xlfn.XMATCH("\\d",DA1:DA6,3)',
        '_xlfn.XMATCH("q",DA1:DA6,3)',
        '_xlfn.XMATCH("[",DA1:DA6,3)',
        '_xlfn.XMATCH({"^a","^d"},DA1:DA6,3)',
        '_xlfn.XMATCH("e$",DA1:DA6,3,2)',
        "_xlfn.XMATCH(TRUE,DA1:DA6,3)",
    ]
    cases += [Case("xlookup_regex", f) for f in lookups]

    # Braces joined in by CHAR: the suite's layout reads {1}, {2}... as its input cells.
    def braced(text: str) -> str:
        return _q(text).replace("{", '"&CHAR(123)&"').replace("}", '"&CHAR(125)&"')

    for text, pattern in (("aa", "^a{2}$"), ("1,234", "^\\d{1,3}(,\\d{3})*$"),
                          ("abc", "\\x{62}"), ("abc", "\\o{143}"), ("😀", "\\x{1F600}"),
                          ("aaa", "^a{2,}$"), ("a{2}", "a\\{2}"), ("abc", "\\x6"),
                          ("abc", "\\x"), ("abc", "\\xZ")):  # fmt: skip
        add(Case("regextest", f"_xlfn.REGEXTEST({braced(text)},{braced(pattern)})"))
    for rep in ("${1}", "${0}", "${2}${n}", "$a", "\\n", "\\a", "$9"):
        add(Case("regexreplace",
                 f'_xlfn.REGEXREPLACE("a1b2","(?<n>[a-z])(\\d)",{braced(rep)})'))  # fmt: skip
    return cases


def filterxml_family() -> list[Case]:
    """FILTERXML (Excel for Windows only; Excel for Mac does not know it: #NAME?)."""
    cases: list[Case] = []
    add = cases.append
    doc = "<r><a>1</a><a>2</a><b x='y'>t</b><c><a>3</a></c><d> 4 </d><e/><f>1E3</f><g>TRUE</g></r>"
    paths = [
        "//a",
        "/r/a",
        "r/a",
        "//a[1]",
        "//a[2]",
        "//a[last()]",
        "//a[position()<3]",
        "//c/a",
        "//b/@x",
        "//@x",
        "//b[@x='y']",
        "//b[@x]",
        "//a[not(@x)]",
        "//a/text()",
        "//b/text()",
        "//*",
        "//r",
        "/r",
        "//z",
        "//c/..",
        "//a | //b",
        "//a[.>1]",
        "//a[.='2']",
        "//a[contains(.,'1')]",
        "//*[local-name()='b']",
        "//a/following-sibling::a",
        "//a/ancestor::r",
        "//d",
        "//e",
        "//f",
        "//g",
        "count(//a)",
        "sum(//a)",
        "name(//b)",
        "string(//b)",
        "concat('x','y')",
        "1+1",
        "'lit'",
        "//a[1]/text()",
        "/r/*[2]",
        "//c//a",
        "//a[../c]",
        "//r/c/a/text()",
        "(//a)[3]",
        "//a[@*]",
        "//node()",
        "//comment()",
        "//[",
        "",
        "a b",
        "//a[",
        "translate(//b,'t','T')",
        "//*[self::a]",
    ]
    q = lambda t: _q(t)  # noqa: E731
    for path in paths:
        call = f"_xlfn.FILTERXML({q(doc)},{q(path)})"
        add(Case("filterxml", call))
        add(Case("filterxml", f"ROWS({call})"))
        add(Case("filterxml", f'_xlfn.TEXTJOIN("|",FALSE,{call})'))
        add(Case("filterxml", f"ISNUMBER(INDEX({call},1))"))
    others = [
        ("<a>&amp;&lt;</a>", "//a"),
        ("<a><![CDATA[x<y]]></a>", "//a"),
        ("<a>", "//a"),
        ("", "//a"),
        ("<r xmlns='u'><a>1</a></r>", "//a"),
        ("<r xmlns:p='u'><p:a>1</p:a></r>", "//p:a"),
        ("<r><a> </a></r>", "//a"),
        ("<r><a>-1.5</a></r>", "//a"),
        ("<r><a>1,5</a></r>", "//a"),
        ("<r><a>$5</a></r>", "//a"),
        ("<r><a>50%</a></r>", "//a"),
        ("<r><a>1/2/2024</a></r>", "//a"),
        ("<?xml version='1.0'?><a>x</a>", "/a"),
        ("<a>x</a><b/>", "/a"),
        ("<a b='1' b='2'/>", "//a"),
        ("<r><a>é😀</a></r>", "//a"),
        ("<r><a>x</a></r>", "//A"),
        ("<r><a>line1&#10;line2</a></r>", "//a"),
    ]
    for xml, path in others:
        call = f"_xlfn.FILTERXML({q(xml)},{q(path)})"
        add(Case("filterxml", call))
        add(Case("filterxml", f"ISNUMBER({call})"))
    add(Case("filterxml", '_xlfn.FILTERXML(123,"//a")'))
    add(Case("filterxml", '_xlfn.FILTERXML("<a>1</a>",1)'))
    add(Case("filterxml", '_xlfn.FILTERXML(#N/A,"//a")'))
    add(Case("filterxml", '_xlfn.FILTERXML("<a>1</a>",#N/A)'))
    add(Case("filterxml", 'COLUMNS(_xlfn.FILTERXML("<r><a>1</a><a>2</a></r>","//a"))'))
    return cases


_AT_FORMULAS = (
    "HB1:HB3",
    "HB1:HB3+1",
    "SUM(HB1:HB3)",
    "ABS(HB1:HB3)",
    "-HB1:HB3",
    "HB1",
    "$HB$1:$HB$3",
    "INDEX(HB1:HB3,1)",
    "INDEX(HB1:HB3,0)",
    "INDEX(HB1:HC3,1,0)",
    "ROW(HB1:HB3)",
    "ROWS(HB1:HB3)",
    "SUMPRODUCT(HB1:HB3*2)",
    "IF(HB1:HB3>1,1,0)",
    "VLOOKUP(1,HB1:HC3,2,FALSE)",
    "OFFSET(HB1,0,0,2)",
    "OFFSET(HB1,0,0,1)",
    'INDIRECT("HB1:HB3")',
    'INDIRECT("HB1")',
    'HB1:HB3&"x"',
    "LEN(HB1:HB3)",
    "{1,2}",
    "{1,2}+1",
    "SUM({1,2})",
    "MMULT({1,2},{3;4})",
    "TRANSPOSE(HB1:HB3)",
    "_xlfn.SEQUENCE(2)",
    "_xlfn.UNIQUE(HB1:HB3)",
    "_xlfn._xlws.FILTER(HB1:HB3,HB1:HB3>1)",
    "MAX(HB1:HB3)+HB1:HB3",
    "COUNTIF(HB1:HB3,HB1:HB3)",
    "CHOOSE(1,HB1:HB3,HB1)",
    "HB1:HB3 HB2:HB4",
    "AND(HB1:HB3>0)",
    "ISNUMBER(HB1:HB3)",
    "N(HB1:HB3)",
    "T(HB1:HB3)",
    "MATCH(1,HB1:HB3,0)",
    "IFERROR(HB1:HB3,0)",
    "HB:HB",
    "SUM(HB:HB)",
    "_xlfn.XLOOKUP(1,HB1:HB3,HC1:HC3)",
    "_xlfn.XLOOKUP(1,HB1:HB3,HC1:HD3)",
    "_xlfn.LET(_xlpm.x,HB1:HB3,_xlpm.x)",
    "_xlfn.LET(_xlpm.x,HB1:HB3,SUM(_xlpm.x))",
    "SUM(HB1:HB3*HC1:HC3)",
    "HB1:HB3*HC1:HC3",
    'TEXT(HB1:HB3,"0")',
    "CONCATENATE(HB1:HB3)",
    "_xlfn.CONCAT(HB1:HB3)",
    '_xlfn.TEXTJOIN(",",TRUE,HB1:HB3)',
    "SUM(IF(HB1:HB3>1,1))",
    "_xlfn.RANDARRAY()",
    "HB1:HB3=1",
    "NOT(HB1:HB3)",
    "SUMIF(HB1:HB3,1)",
    "AVERAGE(HB1:HB3,HB1)",
    "HB1+HB2:HB3",
    "INDEX(HB1:HB3,MATCH(1,HB1:HB3,0))",
    "LOOKUP(2,HB1:HB3)",
    "_xlfn.ANCHORARRAY(HB1)",
    "SUM(OFFSET(HB1,0,0,3))",
    "OFFSET(HB1:HB3,0,1)",
    "INDEX((HB1:HB3,HC1:HC3),1,1,2)",
    "_xlfn.SINGLE(HB1:HB3)",
    "TODAY()",
    'CELL("row",HB1:HB3)',
)
_AT_TABLE: dict[str, Input] = {
    "HB1": 1.0, "HB2": 2.0, "HB3": 3.0, "HB4": 4.0, "HC1": 10.0, "HC2": 20.0, "HC3": 30.0,
    **{f"HA{k}": FormulaInput("=" + f) for k, f in enumerate(_AT_FORMULAS, 1)},
}  # fmt: skip


def formulatext_at() -> list[Case]:
    """FORMULATEXT of legacy formulas: where Excel's text shows ``@`` (implicit intersection)."""
    return [
        Case("formulatext", f"_xlfn.FORMULATEXT($HA${k})") for k in range(1, len(_AT_FORMULAS) + 1)
    ]


def bahttext_family() -> list[Case]:
    """BAHTTEXT over the places where Thai's spelling of a number changes."""
    numbers = [
        0,
        1,
        2,
        9,
        10,
        11,
        12,
        19,
        20,
        21,
        22,
        30,
        99,
        100,
        101,
        102,
        110,
        111,
        120,
        121,
        200,
        999,
        1000,
        1001,
        1010,
        1011,
        1100,
        10000,
        10001,
        100000,
        1000000,
        1000001,
        1000010,
        1000011,
        1010000,
        10000000,
        11000000,
        21000000,
        100000000,
        1000000000,
        1000000000000,
        1000001000000,
        1234567.89,
        0.5,
        0.25,
        0.01,
        0.1,
        0.11,
        0.21,
        0.99,
        0.995,
        0.994,
        1.005,
        1.5,
        21.21,
        101.01,
        -1,
        -0.5,
        -1234.56,
        1e15,
        9.99999999999999e14,
        123456789012.34,
        0.004,
        2.675,
        1e-10,
        99999999999999,
        12345678901234.5,
    ]
    cases = [Case("bahttext", "BAHTTEXT({1})", (float(x),)) for x in numbers]
    cases += [
        Case("bahttext", 'BAHTTEXT("12")'), Case("bahttext", "BAHTTEXT(TRUE)"),
        Case("bahttext", 'BAHTTEXT("x")'), Case("bahttext", "BAHTTEXT(#N/A)"),
        Case("bahttext", "BAHTTEXT({1})", (None,)), Case("bahttext", "BAHTTEXT(1E16)"),
        Case("bahttext", "LEN(BAHTTEXT(21))"), Case("bahttext", "BAHTTEXT({1,2})"),
    ]  # fmt: skip
    return cases


def regex_limit() -> list[Case]:
    """Where PCRE2's match limit stops REGEXTEST, REGEXEXTRACT, REGEXREPLACE and XMATCH.

    Patterns that backtrack exponentially (a nested quantifier before a failing end) over texts
    of growing length, so the rows bracket the length where Excel stops a search; deep groups
    and long texts for its depth and heap limits; and the same searches wrapped in ISERROR and
    ERROR.TYPE.
    """
    cases: list[Case] = []
    add = cases.append

    def test(pattern: str, n: int, tail: str = "b", unit: str = "a") -> str:
        return f'_xlfn.REGEXTEST(REPT("{unit}",{n})&"{tail}","{pattern}")'

    for n in (10, 15, 18, 20, 21, 22, 23, 24, 25, 26, 28, 30, 40, 100):
        add(Case("nested", test("^(a+)+$", n)))
    for n in (10, 20, 25, 30, 32, 34, 36, 40, 60):
        add(Case("alternation", test("^(a|aa)+$", n)))
    for n in (10, 15, 20, 25, 30, 40):
        add(Case("two_plus", test("(x+x+)+y", n, tail="", unit="x")))
    for n in (10, 20, 30):
        add(Case("words", f'_xlfn.REGEXTEST(REPT("word ",{n})&"!","^(\\w+\\s?)*$")'))
    for n in (15, 30):
        text = f'REPT("a",{n})&"b"'
        add(Case("extract", f'_xlfn.REGEXEXTRACT({text},"^(a+)+$")'))
        add(Case("extract", f'_xlfn.REGEXEXTRACT({text},"(a+)+$",1)'))
        add(Case("replace", f'_xlfn.REGEXREPLACE({text},"(a+)+$","x")'))
        add(Case("xmatch", f'_xlfn.XMATCH("^(a+)+$",{text},0,3)'))
        add(Case("iserror", f"ISERROR({test('^(a+)+$', n)})"))
        add(Case("error_type", f"ERROR.TYPE({test('^(a+)+$', n)})"))
        add(Case("iferror", f'IFERROR({test("^(a+)+$", n)},"caught")'))
    for n in (100, 1000, 10000, 32767):
        add(Case("long_linear", f'_xlfn.REGEXTEST(REPT("a",{n}),"^a*$")'))
        add(Case("long_group", f'_xlfn.REGEXTEST(REPT("ab",{n // 2}),"^(ab)*$")'))
        add(Case("long_lazy", f'_xlfn.REGEXTEST(REPT("a",{n}),"^(a|b)*?$")'))
        add(Case("long_replace", f'LEN(_xlfn.REGEXREPLACE(REPT("a",{n}),"(a)","$1$1"))'))
    for depth in (10, 100, 249, 250, 251, 1000):
        pattern = f'"^"&REPT("(",{depth})&"a"&REPT(")",{depth})&"$"'
        add(Case("deep_groups", f'_xlfn.REGEXTEST("a",{pattern})'))
    add(Case("nested", test("^(a+)+$", 19)))
    for n in (26, 27, 28, 29):
        add(Case("alternation", test("^(a|aa)+$", n)))
    for n in (3, 5, 7):
        add(Case("words", f'_xlfn.REGEXTEST(REPT("word ",{n})&"!","^(\\w+\\s?)*$")'))
    for n in (15, 30):
        text = f'REPT("a",{n})&"b"'
        add(Case("xmatch", f'_xlfn.XMATCH("^(a+)+$",{text},3)'))
        add(Case("xlookup", f'_xlfn.XLOOKUP("^(a+)+$",{text},"found","none",3)'))
    for n in (10, 20, 30, 40, 60, 100):
        add(Case("polynomial", test("^a*a*a*a*a*$", n)))
    for n in (67, 68):  # 971,636 and 1,028,791 PCRE2 steps (capture/pcre2_steps.txt)
        add(Case("polynomial", test("^a*a*a*a*a*$", n)))
    return cases


def info_types() -> list[Case]:
    """``INFO`` with each of its type texts, in other cases and spellings, and given other values.

    Its answers come from the platform (``system``, ``release``, ``osversion``), the workbook
    (``recalc``, ``origin``, ``numfile``) and the machine (``directory``); the three memory
    types Excel no longer computes."""
    kinds = (
        "directory", "numfile", "origin", "osversion", "recalc", "release", "system",
        "memavail", "memused", "totmem",
    )  # fmt: skip
    # The folder is the machine's: only its form is recorded (a capture holds no user's path).
    cases = [
        Case("info", f'INFO("{k}")') if k != "directory" else Case("info", f'RIGHT(INFO("{k}"),1)')
        for k in kinds
    ]
    cases += [
        Case("info_case", 'INFO("SYSTEM")'),
        Case("info_case", 'INFO("Release")'),
        Case("info_spaced", 'INFO(" system")'),
        Case("info_spaced", 'INFO("system ")'),
        Case("info_other", 'INFO("x")'),
        Case("info_other", 'INFO("")'),
        Case("info_other", "INFO(1)"),
        Case("info_other", "INFO(TRUE)"),
        Case("info_other", "INFO(#N/A)"),
        Case("info_type", 'TYPE(INFO("numfile"))'),
        Case("info_type", 'TYPE(INFO("release"))'),
        Case("info_type", 'LEN(INFO("osversion"))'),
        Case("info_type", 'ISTEXT(INFO("directory"))'),
    ]
    return cases


def euroconvert_family() -> list[Case]:
    """``EUROCONVERT`` written in the file, with Excel for Windows' Euro Currency Tools loaded.

    Its job names the add-in, and every call is ``#NAME?``: a file holds the add-in's calls as calls
    to its workbook (``[1]!EUROCONVERT``), which ``capture/euroconvert_probe.py`` enters.

    Each currency code to and from the euro, plain and at full precision; triangulation between
    two national currencies at each precision from 1 to 7; codes in lower case, unknown and empty;
    other values given for the number and the flags. Excel for Mac has no such add-in.
    """
    codes = (
        "EUR", "BEF", "LUF", "DEM", "ESP", "FRF", "IEP", "ITL", "NLG", "ATS", "PTE", "FIM", "GRD",
        "SIT", "CYP", "MTL", "SKK", "EEK", "LVL", "LTL", "HRK", "XEU", "USD",
    )  # fmt: skip
    x = "1234.5678"
    cases = [Case("to", f'EUROCONVERT({x},"EUR","{c}")') for c in codes]
    cases += [Case("from", f'EUROCONVERT({x},"{c}","EUR")') for c in codes]
    cases += [Case("full", f'EUROCONVERT({x},"EUR","{c}",TRUE)') for c in codes]
    cases += [Case("full", f'EUROCONVERT({x},"{c}","EUR",TRUE)') for c in codes]
    for pair in (("FRF", "DEM"), ("DEM", "ITL"), ("ITL", "BEF"), ("IEP", "PTE")):
        a, b = pair
        cases += [Case("cross", f'EUROCONVERT({x},"{a}","{b}")')]
        cases += [Case("cross", f'EUROCONVERT({x},"{a}","{b}",FALSE,{k})') for k in range(1, 8)]
        cases += [Case("cross", f'EUROCONVERT({x},"{a}","{b}",TRUE,{k})') for k in (3, 6)]
    cases += [
        Case("codes", 'EUROCONVERT(1,"dem","eur")'),
        Case("codes", 'EUROCONVERT(1,"DEM","DEM")'),
        Case("codes", 'EUROCONVERT(1,"EUR","EUR")'),
        Case("codes", 'EUROCONVERT(1,"","EUR")'),
        Case("codes", 'EUROCONVERT(1," DEM","EUR")'),
        Case("values", 'EUROCONVERT(-2.5,"DEM","EUR")'),
        Case("values", 'EUROCONVERT(0,"DEM","EUR")'),
        Case("values", 'EUROCONVERT("10","DEM","EUR")'),
        Case("values", 'EUROCONVERT(TRUE,"DEM","EUR")'),
        Case("values", 'EUROCONVERT("x","DEM","EUR")'),
        Case("values", 'EUROCONVERT(#N/A,"DEM","EUR")'),
        Case("values", 'EUROCONVERT(1E300,"EUR","ITL")'),
        Case("values", 'EUROCONVERT(0.005,"DEM","EUR")'),
        Case("values", 'EUROCONVERT(0.015,"DEM","EUR")'),
        Case("values", 'EUROCONVERT(1,"DEM","EUR",1)'),
        Case("values", 'EUROCONVERT(1,"DEM","EUR","TRUE")'),
        Case("values", 'EUROCONVERT(1,"FRF","DEM",FALSE,2.9)'),
        Case("values", 'EUROCONVERT(1,"FRF","DEM",FALSE,-1)'),
    ]
    return cases


_UNION = "($AA$1:$AA$2,$AA$4)"
"""Two areas of one column, of different sizes: the union every case of ``union_args`` gives."""
_UNION_SKIP = frozenset({"_XLFN.LAMBDA", "_XLFN.LET", "_XLFN.ANCHORARRAY", "_XLFN.SINGLE"})


def union_args() -> list[Case]:
    """From the registry: a union given where each function takes a reference or an array."""
    from xlrecalc._functions import SPECS

    cases = []
    for key, spec in sorted(SPECS.items()):
        if (
            key in _EMPTY_SKIP
            or key in _UNION_SKIP
            or key in _EMPTY_EXPLICIT
            or key in _EMPTY_REPEATING
            or not spec.kinds
        ):
            continue
        name = key
        for upper, lower in (("_XLFN.", "_xlfn."), ("_XLWS.", "_xlws.")):
            if name.startswith(upper) or name.startswith("_xlfn." + upper):
                name = name.replace(upper, lower, 1)
        count = len(spec.kinds)
        full = [_EMPTY_VALUE[spec.kinds[i]] for i in range(count)]
        valid = _EMPTY_VALID.get(key, ())
        full[: len(valid)] = valid[:count]
        for i, kind in enumerate(spec.kinds):
            if kind not in ("raw", "array", "matrix"):
                continue
            args = [*full[:i], _UNION, *full[i + 1 :]]
            cases.append(Case(key.lower().replace("_xlfn.", ""), f"{name}({','.join(args)})"))
    return list(dict.fromkeys(cases))


_CELL_TYPES = (
    "address", "col", "row", "contents", "type", "width", "prefix", "protect", "format", "color",
    "parentheses",
)  # fmt: skip


def union_spills() -> list[Case]:
    """The results ``union_args`` holds only the first cell of, read whole: each one's rows,
    columns and the cells of its first four rows and three columns, and ``CELL`` of the union
    with each type but ``filename`` (the machine's folder)."""
    exprs = [
        ("hstack", f"_xlfn.HSTACK({_UNION})"),
        ("vstack", f"_xlfn.VSTACK({_UNION})"),
        ("tocol", f"_xlfn.TOCOL({_UNION})"),
        ("tocol", f"_xlfn.TOCOL({_UNION},1,TRUE)"),
        ("torow", f"_xlfn.TOROW({_UNION})"),
        ("torow", f"_xlfn.TOROW({_UNION},1,TRUE)"),
        ("frequency", f"FREQUENCY({_UNION},$AA$1:$AA$4)"),
        ("frequency", f"FREQUENCY($AA$1:$AA$4,{_UNION})"),
    ]
    cases = []
    for tag, x in exprs:
        cases += [Case(tag, f"ROWS({x})"), Case(tag, f"COLUMNS({x})")]
        cases += [Case(tag, f"INDEX({x},{r},{c})") for r in range(1, 5) for c in range(1, 4)]
    cases += [Case("cell", f'CELL("{kind}",{_UNION})') for kind in _CELL_TYPES]
    cases += [Case("abs", "ABS(($AA$1,$AA$2))"), Case("abs", f"ABS({_UNION})")]
    return cases


_FORMS_TABLE: dict[str, Input] = {
    "AA1": "a",
    "AA2": 2.0,
    "AA3": 4.0,
    "AB1": "4",
    **{f"AC{i + 1}": v for i, v in enumerate((1.0, 2.0, 3.0))},
    "AD1": 4.0,
    "AE1": 5.0,
    "AF1": 6.0,
    "AD2": 1.0,
    "AE2": 2.0,
    "AD3": 3.0,
    "AE3": 4.0,
    **{f"AG{i + 1}": v for i, v in enumerate((50.0, 40.0, 30.0, 30.0, 20.0))},
    **{f"AH{i + 1}": v for i, v in enumerate((60.0, 50.0, 30.0, 30.0, 30.0, 10.0))},
    **{f"AI{i + 1}": v for i, v in enumerate(("DOUBLE", "BLANK", "STRING", "REF", "AREA"))},
    **{f"AJ{i + 1}": v for i, v in enumerate((1.0, 2.0, 3.0, 4.0, 5.0))},
    **{f"AK{i + 1}": v for i, v in enumerate((10.0, 20.0, 30.0, 30.0, 40.0))},
    "AL1": 1.0,
    "AM1": "x",
    "AL2": 2.0,
    "AM2": "y",
    "AL3": 3.0,
    "AM3": "z",
    "AO1": 1.0,
    **{
        f"AP{i + 1}": v
        for i, v in enumerate((90.0, 80.0, 70.0, 60.0, 50.0, 50.0, 50.0, 40.0, 30.0))
    },
    **{f"AQ{i + 1}": v for i, v in enumerate((8.0, 7.0, 7.0, 7.0, 7.0, 7.0, 7.0, 1.0))},
    **{f"AR{i + 1}": v for i, v in enumerate((1.0, 7.0, 7.0, 7.0, 7.0, 7.0, 7.0, 8.0))},
}  # AN1 stays empty


def argument_forms() -> list[Case]:
    """Arguments in forms a function may not expect: a reference in parentheses, an error
    constant where a range goes, text and an empty cell given to ``MODE`` directly, a row paired
    with a column of as many cells, a lookup's checks in their order (an empty key, a column
    past the table), a long ``HYPERLINK`` target, and sorted searches through equal values and
    unsorted text."""
    cases = [
        Case("paren", f)
        for f in (
            "SUM((AA1))",
            "SUM((AA2))",
            "SUM((AA1),AA2)",
            "COUNT((AA1:AA3))",
            "SUM(((AA2)))",
            "AVERAGE((AA1),(AA2))",
            "SUM((AB1))",
            "COUNTA((AN1))",
            "ISREF((AA1))",
            "ROWS((AA1:AA3))",
            "MAX((AA1:AA3))",
            "SUMPRODUCT((AA2:AA3))",
        )
    ]
    cases += [
        Case("error_range", f)
        for f in (
            "SUMIF(#REF!,1)",
            "COUNTIF(#REF!,1)",
            "SUBTOTAL(109,#REF!)",
            "SUMIFS(AA2:AA3,#REF!,1)",
            "_xlfn.COUNTIFS(#REF!,1)",
            "AVERAGEIF(#REF!,1)",
            "SUMIF(AA1:AA3,1,#REF!)",
            "COUNTBLANK(#REF!)",
            "ROWS(#REF!)",
            "AGGREGATE(9,0,#REF!)",
            "SUMIF(AA1:AA3,#REF!)",
        )
    ]
    cases += [
        Case("mode", f)
        for f in (
            'MODE(AA2,"1",2,3)',
            'MODE("1",1,2,2)',
            "MODE(2,2,AN1)",
            "MODE(2,2,AA1)",
            "MODE(2,2,AB1)",
            "MODE(2,2,TRUE)",
            'MODE("1",1,#DIV/0!,2,2)',
            'MODE(2,2,"a")',
            'MODE(2,2,"2")',
            "MODE(AN1,2,2)",
            "MODE(2,2,(AN1))",
            'MODE(2,2,"")',
            '_xlfn.MODE.SNGL(2,2,"1")',
            "_xlfn.MODE.SNGL(2,2,AN1)",
            '_xlfn.MODE.MULT(2,2,"1")',
            "_xlfn.MODE.MULT(2,2,AN1)",
            'MEDIAN(2,2,"1")',
            "MEDIAN(2,2,AN1)",
        )
    ]
    pairs = ("AC1:AC3", "AD1:AF1")
    cases += [
        Case(f.split("(")[0].lower(), f"{f}({pairs[0]},{pairs[1]})")
        for f in (
            "SUMX2PY2",
            "SUMX2MY2",
            "SUMXMY2",
            "SUMPRODUCT",
            "CORREL",
            "COVAR",
            "PEARSON",
            "SLOPE",
            "INTERCEPT",
            "RSQ",
            "STEYX",
            "_xlfn.COVARIANCE.S",
        )
    ]
    cases += [
        Case("sumx2py2", "SUMX2PY2(AD2:AE3,AC1:AC3)"),
        Case("sumx2py2", "SUMX2PY2(AD2:AE3,AC1:AF1)"),
        Case("sumxmy2", "SUMXMY2({1,2,3},AC1:AC3)"),
        Case("sumxmy2", "SUMXMY2({1;2;3},AD1:AF1)"),
        Case("sumx2py2", "SUMX2PY2(AC1:AC3,{4,5,6})"),
        Case("forecast", "FORECAST(1,AC1:AC3,AD1:AF1)"),
        Case("sumproduct", "SUMPRODUCT(AB1:AB1,AA2:AA2)"),
        Case("sumproduct", "SUMPRODUCT(AB1,AA2)"),
        Case("sumproduct", "SUMPRODUCT(AA1:AA2,AA2:AA3)"),
    ]
    table = "AL1:AM3"
    cases += [
        Case(f.split("(")[0].lower(), f)
        for f in (
            f"VLOOKUP(AN1,{table},3)",
            f"VLOOKUP(AN1,{table},0)",
            f"VLOOKUP(AN1,{table},3,FALSE)",
            f"VLOOKUP(AN1,{table},2)",
            f"VLOOKUP(99,{table},3,FALSE)",
            f"VLOOKUP(99,{table},0,FALSE)",
            f"VLOOKUP(0,{table},3)",
            f"VLOOKUP(0,{table},0)",
            f"VLOOKUP(2,{table},3)",
            f"VLOOKUP(2,{table},0)",
            f'VLOOKUP("",{table},3)',
            f"VLOOKUP(AN1,{table},-1)",
            f"HLOOKUP(AN1,{table},4)",
            f"HLOOKUP(99,{table},9,FALSE)",
            f"HLOOKUP(1,{table},9)",
            "VLOOKUP(AO1,AO1,AO1,3)",
            "VLOOKUP(AO1,AO1,1,TRUE)",
            "VLOOKUP(AN1,AN1,AN1,3)",
            "VLOOKUP(AO1,AO1,1,2)",
            "VLOOKUP(AO1,AO1,1,-1)",
            "VLOOKUP(AO1,AO1,1,0.5)",
            f"MATCH(AN1,{table})",
            "MATCH(AN1,AL1:AL3,0)",
        )
    ]
    cases += [
        Case("hyperlink", f)
        for f in (
            'HYPERLINK(REPT("a",254))',
            'HYPERLINK(REPT("a",255))',
            'HYPERLINK(REPT("a",256))',
            'HYPERLINK(REPT("a",257))',
            'HYPERLINK(REPT("a",255),"x")',
            'HYPERLINK(REPT("a",256),"x")',
            'HYPERLINK("u",REPT("b",300))',
            'HYPERLINK(REPT("a",2000),"x")',
            'LEN(HYPERLINK(REPT("a",255)))',
            'ISERROR(HYPERLINK(REPT("a",256),"x"))',
        )
    ]
    cases += [
        Case("match", f)
        for f in (
            "MATCH(30,AG1:AG5,-1)",
            "MATCH(30,AH1:AH6,-1)",
            "MATCH(35,AG1:AG5,-1)",
            "MATCH(30,AK1:AK5,1)",
            "MATCH(30,AK1:AK5)",
            "MATCH(50,AP1:AP9,-1)",
            "MATCH(60,AP1:AP9,-1)",
            "MATCH(55,AP1:AP9,-1)",
            "MATCH(7,AQ1:AQ8,-1)",
            "MATCH(7,AR1:AR8,1)",
            "MATCH(7.5,AR1:AR8,1)",
            "MATCH(6,AQ1:AQ8,-1)",
        )
    ]
    for key in ("DOUBLE", "BLANK", "STRING", "REF", "AREA", "C", "Z"):
        cases += [
            Case("lookup", f'LOOKUP("{key}",AI1:AI5,AJ1:AJ5)'),
            Case("match", f'MATCH("{key}",AI1:AI5)'),
            Case("vlookup", f'VLOOKUP("{key}",AI1:AJ5,2)'),
        ]
    return cases


_KIND_SHEETS = ("1月", "2024", "1abc", "abc1", "A1", "R1C1", "Sheet 1", "TRUE")
_KINDS_TABLE: dict[str, Input] = {
    **{f"BA{i + 1}": v for i, v in enumerate((1.0, "a", 3.0, "c", 5.0, "e", 7.0, True, 9.0))},
    **{f"BB{i + 1}": v for i, v in enumerate(("a", 2.0, "b", 4.0, "c", 6.0, "d", 8.0, "e"))},
    **{f"BC{i + 1}": v for i, v in enumerate((1.0, 2.0, 3.0, "x", "y", "z"))},
    **{f"BD{i + 1}": v for i, v in enumerate(("x", "y", "z", 1.0, 2.0, 3.0))},
    **{f"BE{i + 1}": v for i, v in enumerate((1.0, None, 3.0, None, 5.0, None, 7.0))},
    **{f"BF{i + 1}": v for i, v in enumerate(("INTEGRAL", "DOUBLE", "BLANK", "STRING", "REF"))},
    "BF6": "AREA (rows)",
    **{f"BG{i + 1}": float(10 * (i + 1)) for i in range(9)},
    **{
        f"{sheet}!A{r}": float(100 * k + r)
        for k, sheet in enumerate(_KIND_SHEETS, 1)
        for r in (1, 2, 3)
    },
}  # BF7 and BF8 stay empty


def lookup_kinds() -> list[Case]:
    """Sorted searches over cells of mixed kinds (numbers and text alternating, in runs, with blank
    cells between and after), and ``INDIRECT`` of a sheet's name unquoted where it begins with a
    digit, looks like a cell or a number, holds a space or is a logical's."""
    cases = []
    keys = (0.0, 1.0, 3.0, 4.0, 5.0, 7.0, 9.0, 10.0, '"a"', '"b"', '"c"', '"e"', '"z"', "TRUE")
    for col, last in (("BA", 9), ("BB", 9), ("BC", 6), ("BD", 6), ("BE", 7)):
        for key in keys:
            cases.append(Case("match", f"MATCH({key},{col}1:{col}{last},1)"))
        for key in (3.0, '"c"', 5.0):
            cases.append(Case("match", f"MATCH({key},{col}1:{col}{last},-1)"))
    for key in ("INTEGRAL", "DOUBLE", "BLANK", "STRING", "REF", "AREA (rows)", "C", "Z"):
        cases.append(Case("match", f'MATCH("{key}",BF1:BF8,1)'))
        cases.append(Case("lookup", f'LOOKUP("{key}",BF1:BF8,BG1:BG8)'))
        cases.append(Case("vlookup", f'VLOOKUP("{key}",BF1:BG8,2,TRUE)'))
    cases += [
        Case("hlookup", 'HLOOKUP("STRING",_xlfn.TRANSPOSE(BF1:BG8),2,TRUE)'),
        Case("lookup", "LOOKUP(4,BA1:BA9,BG1:BG9)"),
        Case("vlookup", "VLOOKUP(4,BA1:BG9,7,TRUE)"),
    ]
    for sheet in _KIND_SHEETS:
        quoted = "'" + sheet + "'"
        for written in (sheet, quoted):
            text = written.replace('"', '""')
            cases += [
                Case("indirect", f'INDIRECT("{text}!A1")'),
                Case("indirect", f'SUM(INDIRECT("{text}!A1:A3"))'),
                Case("indirect", f'SUM(INDIRECT("{text}!A:A"))'),
            ]
    return cases


# Currency signs in a number's text -----------------------------------------------------------

_CURRENCY_SYMBOLS = (
    "$", "\u20ac", "\xa3", "\xa5", "\xa2", "\u20a9", "\u20b9", "\u20bd", "\u20ba", "\u20aa",
    "\u0e3f", "\u20ab", "\u20b1", "\u20b4", "\u20a6", "\u20a1", "\u20b2", "\u20b5", "\u20b8",
    "\u20bc", "\u20be", "\xa4", "kr", "z\u0142", "CHF", "R$", "US$",
)  # fmt: skip
"""Currency signs and names: dollar, euro, pound, yen, cent, won, rupee, ruble, lira, shekel,
baht, dong, peso, hryvnia, naira, colon, guarani, cedi, tenge, manat, lari, the generic sign,
and the names kr, z\u0142, CHF, R$, US$."""
_CURRENCY_FORMS = (
    "5{s}", "5 {s}", "{s}5", "{s} 5", "-5{s}", "-5 {s}", "{s}-5", "-{s}5", "5{s}-", "(5{s})",
    "({s}5)", "(5 {s})", "+5 {s}", "1,234.5 {s}", "{s}1,234.5", "5 {s} ", "5.5{s}",
)  # fmt: skip
_CURRENCY_TABLE: dict[str, Input] = {"BB1": 5.0, "BB2": -5.0, "BB3": 1234.5, "BB4": 5.5}


def currency_text() -> list[Case]:
    """Which currency signs a number's text may hold, and where: each form read by ``VALUE``, by
    arithmetic and as a ``COUNTIF`` criterion over the numbers 5, -5, 1234.5 and 5.5."""
    texts = [form.format(s=s) for s in _CURRENCY_SYMBOLS for form in _CURRENCY_FORMS]
    cases = [Case("value", "VALUE({1})", (t,)) for t in texts]
    cases += [Case("times", "{1}*1", (t,)) for t in texts]
    cases += [Case("countif", "COUNTIF(BB1:BB4,{1})", (t,)) for t in texts]
    return cases


# Case maps -----------------------------------------------------------------------------------

_CASED_RANGES = (
    (0x0041, 0x005A), (0x0061, 0x007A), (0x00B5, 0x00B5), (0x00C0, 0x00D6), (0x00D8, 0x00F6),
    (0x00F8, 0x01BA), (0x01BC, 0x01BF), (0x01C4, 0x0293), (0x0295, 0x02AF), (0x0345, 0x0345),
    (0x0370, 0x0373), (0x0376, 0x0377), (0x037B, 0x037D), (0x037F, 0x037F), (0x0386, 0x0386),
    (0x0388, 0x038A), (0x038C, 0x038C), (0x038E, 0x03A1), (0x03A3, 0x03F5), (0x03F7, 0x0481),
    (0x048A, 0x052F), (0x0531, 0x0556), (0x0560, 0x0588), (0x10A0, 0x10C5), (0x10C7, 0x10C7),
    (0x10CD, 0x10CD), (0x10D0, 0x10FA), (0x10FD, 0x10FF), (0x13A0, 0x13F5), (0x13F8, 0x13FD),
    (0x1C80, 0x1C8A), (0x1C90, 0x1CBA), (0x1CBD, 0x1CBF), (0x1D00, 0x1D2B), (0x1D6B, 0x1D77),
    (0x1D79, 0x1D9A), (0x1E00, 0x1F15), (0x1F18, 0x1F1D), (0x1F20, 0x1F45), (0x1F48, 0x1F4D),
    (0x1F50, 0x1F57), (0x1F59, 0x1F59), (0x1F5B, 0x1F5B), (0x1F5D, 0x1F5D), (0x1F5F, 0x1F7D),
    (0x1F80, 0x1FB4), (0x1FB6, 0x1FBC), (0x1FBE, 0x1FBE), (0x1FC2, 0x1FC4), (0x1FC6, 0x1FCC),
    (0x1FD0, 0x1FD3), (0x1FD6, 0x1FDB), (0x1FE0, 0x1FEC), (0x1FF2, 0x1FF4), (0x1FF6, 0x1FFC),
    (0x2102, 0x2102), (0x2107, 0x2107), (0x210A, 0x2113), (0x2115, 0x2115), (0x2119, 0x211D),
    (0x2124, 0x2124), (0x2126, 0x2126), (0x2128, 0x2128), (0x212A, 0x212D), (0x212F, 0x2134),
    (0x2139, 0x2139), (0x213C, 0x213F), (0x2145, 0x2149), (0x214E, 0x214E), (0x2160, 0x217F),
    (0x2183, 0x2184), (0x24B6, 0x24E9), (0x2C00, 0x2C7B), (0x2C7E, 0x2CE4), (0x2CEB, 0x2CEE),
    (0x2CF2, 0x2CF3), (0x2D00, 0x2D25), (0x2D27, 0x2D27), (0x2D2D, 0x2D2D), (0xA640, 0xA66D),
    (0xA680, 0xA69B), (0xA722, 0xA76F), (0xA771, 0xA787), (0xA78B, 0xA78E), (0xA790, 0xA7CD),
    (0xA7D0, 0xA7D1), (0xA7D3, 0xA7D3), (0xA7D5, 0xA7DC), (0xA7F5, 0xA7F6), (0xA7FA, 0xA7FA),
    (0xAB30, 0xAB5A), (0xAB60, 0xAB68), (0xAB70, 0xABBF), (0xFB00, 0xFB06), (0xFB13, 0xFB17),
    (0xFF21, 0xFF3A), (0xFF41, 0xFF5A), (0x10400, 0x1044F), (0x104B0, 0x104D3), (0x104D8, 0x104FB),
    (0x10570, 0x1057A), (0x1057C, 0x1058A), (0x1058C, 0x10592), (0x10594, 0x10595),
    (0x10597, 0x105A1), (0x105A3, 0x105B1), (0x105B3, 0x105B9), (0x105BB, 0x105BC),
    (0x10C80, 0x10CB2), (0x10CC0, 0x10CF2), (0x10D50, 0x10D65), (0x10D70, 0x10D85),
    (0x118A0, 0x118DF), (0x16E40, 0x16E7F), (0x1D400, 0x1D454), (0x1D456, 0x1D49C),
    (0x1D49E, 0x1D49F), (0x1D4A2, 0x1D4A2), (0x1D4A5, 0x1D4A6), (0x1D4A9, 0x1D4AC),
    (0x1D4AE, 0x1D4B9), (0x1D4BB, 0x1D4BB), (0x1D4BD, 0x1D4C3), (0x1D4C5, 0x1D505),
    (0x1D507, 0x1D50A), (0x1D50D, 0x1D514), (0x1D516, 0x1D51C), (0x1D51E, 0x1D539),
    (0x1D53B, 0x1D53E), (0x1D540, 0x1D544), (0x1D546, 0x1D546), (0x1D54A, 0x1D550),
    (0x1D552, 0x1D6A5), (0x1D6A8, 0x1D6C0), (0x1D6C2, 0x1D6DA), (0x1D6DC, 0x1D6FA),
    (0x1D6FC, 0x1D714), (0x1D716, 0x1D734), (0x1D736, 0x1D74E), (0x1D750, 0x1D76E),
    (0x1D770, 0x1D788), (0x1D78A, 0x1D7A8), (0x1D7AA, 0x1D7C2), (0x1D7C4, 0x1D7CB),
    (0x1DF00, 0x1DF09), (0x1DF0B, 0x1DF1E), (0x1DF25, 0x1DF2A), (0x1E900, 0x1E943),
)  # fmt: skip
"""Every code point some Unicode version (14 and 16) gives a case mapping or a cased category, fixed
here so the suite does not change with Python's own tables."""


def _cased() -> list[str]:
    return [chr(n) for a, b in _CASED_RANGES for n in range(a, b + 1)]


def case_maps() -> list[Case]:
    """``UPPER``, ``LOWER``, ``PROPER`` alone and after a letter, of every cased character."""
    chars = _cased()
    cases = [Case("upper", "UPPER({1})", (c,)) for c in chars]
    cases += [Case("lower", "LOWER({1})", (c,)) for c in chars]
    cases += [Case("proper", "PROPER({1})", (c,)) for c in chars]
    cases += [Case("proper_inner", 'PROPER("x"&{1})', (c,)) for c in chars]
    return cases


SUITES = {
    "number_text": Suite(number_text),
    "text_number": Suite(text_number),
    "compare": Suite(compare),
    "cancellation": Suite(cancellation),
    "dates": Suite(dates),
    "dates_1904": Suite(dates, date1904=True),
    "sums": Suite(sums),
    "functions": Suite(functions, fixed=TABLE),
    "literals": Suite(literals),
    "n_lookup": Suite(n_lookup, fixed=TABLE),
    "finance": Suite(finance, fixed=FIN_TABLE),
    "iterative": Suite(iterative, fixed={**FIN_TABLE, **ITER_TABLE, **ODD_FLOW_TABLE}),
    "bonds": Suite(bonds),
    "workdays": Suite(workdays, fixed=WORK_TABLE),
    "statistics": Suite(statistics, fixed=STAT_TABLE),
    "misc": Suite(misc, fixed=MISC_TABLE),
    "textfmt": Suite(textfmt),
    "rounding": Suite(rounding),
    "modern": Suite(modern, fixed=MODERN_TABLE),
    "criteria": Suite(criteria, fixed=CRITERIA_TABLE),
    "math_trig": Suite(math_trig),
    "math_integers": Suite(math_integers, fixed=_INTEGERS_TABLE),
    "iteration": Suite(iteration),
    "mac_gaps": Suite(mac_gaps),
    "combin_limit": Suite(combin_limit),
    "cum_large": Suite(cum_large),
    "empty_args": Suite(empty_args, fixed=_EMPTY_TABLE),
    "database_family": Suite(
        database_family, fixed={**MISC_TABLE, **_DB_EXTRA, **_DB_NUMBER_TEXT, **_DB_COMPUTED}
    ),
    "engineering_family": Suite(engineering_family),
    "statistics_family": Suite(statistics_family, fixed=_STATS_FAMILY_TABLE),
    "finance_family": Suite(finance_family, fixed=_FINANCE_FAMILY_TABLE),
    "text_family": Suite(text_family, fixed=_TEXT_TABLE),
    "dates_family": Suite(dates_family),
    "info_family": Suite(info_family, fixed=_INFO_TABLE),
    "matrix_family": Suite(matrix_family, fixed=_matrix_layout()[0]),
    "distributions_family": Suite(distributions_family),
    "continuous_family": Suite(continuous_family, fixed=_CONTINUOUS_TABLE),
    "complex_family": Suite(complex_family),
    "codepage": Suite(codepage),
    "clean_controls": Suite(clean_controls),
    "collate_chars": Suite(collate_chars),
    "collate_words": Suite(collate_words),
    "collate_functions": Suite(collate_functions, fixed=_FUNCTIONS_TABLE),
    "bessel_family": Suite(bessel_family),
    "convert_family": Suite(convert_family),
    "convert_pairs": Suite(convert_pairs),
    "whole_columns": Suite(whole_columns, fixed=_WHOLE_TABLE),
    "convert_odd": Suite(convert_odd),
    "iteration_steps": Suite(iteration_steps),
    "rate_method": Suite(rate_method),
    "xirr_method": Suite(xirr_method),
    "xirr_nan": Suite(xirr_nan),
    "xirr_sign_rules": Suite(xirr_sign_rules),
    "function_names": Suite(function_names, fixed={"Z1": 1.0, "Z2": 2.0}),
    "encodeurl": Suite(encodeurl),
    "bare_names": Suite(bare_names, fixed={"Z1": 1.0, "Z2": 2.0}),
    "ties_tiny": Suite(ties_tiny),
    "three_d": Suite(three_d, fixed=_THREE_D_TABLE),
    "unions": Suite(unions, fixed=_UNIONS_TABLE),
    "three_d_snap": Suite(three_d_snap, fixed=_THREE_D_SNAP_TABLE),
    "linest_multi": Suite(linest_multi, fixed=_regression_layout()[0]),
    "linest_ill": Suite(linest_ill, fixed=_ill_layout()),
    "linest_shift": Suite(linest_shift, fixed=_shift_layout()[0]),
    "error_text": Suite(error_text, fixed=_error_text_table()),
    "bonds_more": Suite(bonds_more),
    "aggregate_family": Suite(aggregate_family, fixed=_AGGREGATE_TABLE),
    "regex_family": Suite(regex_family, fixed=_REGEX_TABLE),
    "filterxml_family": Suite(filterxml_family),
    "formulatext_at": Suite(formulatext_at, fixed=_AT_TABLE),
    "bahttext_family": Suite(bahttext_family),
    "regex_limit": Suite(regex_limit),
    "info_types": Suite(info_types),
    "euroconvert_family": Suite(euroconvert_family),
    "union_args": Suite(union_args, fixed=_EMPTY_TABLE),
    "union_spills": Suite(union_spills, fixed=_EMPTY_TABLE),
    "argument_forms": Suite(argument_forms, fixed=_FORMS_TABLE),
    "lookup_kinds": Suite(lookup_kinds, fixed=_KINDS_TABLE),
    "currency_text": Suite(currency_text, fixed=_CURRENCY_TABLE),
    "case_maps": Suite(case_maps),
}
