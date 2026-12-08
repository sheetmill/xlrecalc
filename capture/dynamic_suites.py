"""Cases for ``capture/dynamic_probe.py``: the functions that make arrays.

Each case is a dynamic-array formula in file form at the anchor of its own block of ``BLOCK``
rows in column B; it may put constants in its way (``way``: offsets from the anchor), read it
from plain formulas in column N (``readers``: ``{a}`` is the anchor), or be written as a plain
formula without the dynamic-array marker (``legacy``) or as a legacy array formula over a range
of ``(rows, columns)`` from the anchor (``cse``, as Ctrl+Shift+Enter enters one). The data, in
columns AA on, holds a first and a second set of values for each kind of input; a suite with a
table of its own (``SUITE_DATA``) has it beside that data, in its own workbook only. New cases go
at the end of a suite.
"""

from __future__ import annotations

import math
from dataclasses import dataclass, field

from xlrecalc._values import ErrorValue

BLOCK = 12
NA, DIV0 = ErrorValue.NA, ErrorValue.DIV0

SEQ = "_xlfn.SEQUENCE"
UNQ = "_xlfn.UNIQUE"
SRT = "_xlfn._xlws.SORT"
SBY = "_xlfn.SORTBY"
FLT = "_xlfn._xlws.FILTER"
ANC = "_xlfn.ANCHORARRAY"


@dataclass(frozen=True)
class DynCase:
    formula: str
    way: dict[tuple[int, int], object] = field(default_factory=dict)
    readers: tuple[str, ...] = ()
    legacy: bool = False
    cse: tuple[int, int] | None = None


def _below(x: float, k: int) -> float:
    """``x`` moved ``k`` units in the last place down."""
    for _ in range(k):
        x = math.nextafter(x, -math.inf)
    return x


_CANCEL = ((1.5, 1), (0.3, 4), (123.456, 7), (1.5, 8), (0.3, 16))

# Data: column letter -> values from row 1 (None is a blank; "=..." is a plain formula).
DATA: dict[str, list[object]] = {
    # first set
    "AA": [3.0, 1.0, 4.0, 1.0, 5.0, 9.0, 2.0, 6.0],
    "AB": ["pear", "Apple", "apple", "Pear", "fig", "APPLE", "kiwi", "fig"],
    "AC": [2.0, "b", True, NA, None, "A", -1.0, False, "a", 10.0, DIV0, '=""'],
    "AD": ["b", "a", "c", "a", "b", "a"],
    "AE": [1.0, 2.0, 3.0, 4.0, 5.0, 6.0],
    "AF": ["1", 1.0, "1", 2.0, True, "TRUE", 1.0],
    # a table by rows for by_col: AG1:AL2
    "AG": [3.0, 1.0],
    "AH": ["x", 2.0],
    "AI": [1.0, 1.0],
    "AJ": [3.0, 1.0],
    "AK": ["X", 2.0],
    "AL": [2.0, 3.0],
    # matrices: AN1:AO2, AP1:AR2, AS1:AS3, and 2x2 ones holding a text, a blank, a logical,
    # an error, a number as text
    "AN": [1.0, 3.0],
    "AO": [2.0, 4.0],
    "AP": [1.0, -1.0],
    "AQ": [0.0, 3.0],
    "AR": [2.0, 1.0],
    "AS": [2.0, 0.5, -1.0],
    "AT": [1.0, 3.0],
    "AU": ["x", 4.0],
    "AV": [1.0, 3.0],
    "AW": [None, 4.0],
    "AX": [1.0, 3.0],
    "AY": [True, 4.0],
    "AZ": [1.0, 3.0],
    "BA": [NA, 4.0],
    "BB": ["1", 3.0],
    "BC": [2.0, 4.0],
    # second set
    "BE": [0.5, -2.0, 7.0, 7.0, 0.0, -2.0, 1e10, 3.25, 0.5, -0.1],
    "BF": ["Zeta", "alpha", "Beta", "zeta", "ALPHA", "beta", "gamma", "Gamma", "delta", "Delta"],
    "BG": [2.0, 1.0, 2.0, 3.0, 1.0, 2.0],
    "BH": ["p", "q", "r", "s", "t", "u"],
    "BJ": [2.0, -1.0, 0.0],
    "BK": [-1.0, 2.0, -1.0],
    "BL": [0.0, -1.0, 2.0],
    "BM": [0.1, 0.2, 0.3],
    "BN": [0.3],
    "BO": [0.2],
    "BP": [0.1],
    "BR": [True, "x", 5.0, None, NA, '=""', -3.0, False, "X", 5.0],
    # tables for the reshaping functions: BT1:BV4 (first set), BX1:CA3 (second set)
    "BT": [1.0, 2.0, 3.0, 4.0],
    "BU": ["a", None, "c", '=""'],
    "BV": [True, NA, False, 0.5],
    "BX": [-1.5, 0.0, 1e10],
    "BY": ["x", DIV0, False],
    "BZ": [7.0, "z", None],
    "CA": ["Y", 8.0, "w"],
    # FREQUENCY and MODE.MULT: data with a text, a blank and a logical, unsorted bins (first set);
    # data and bins (second set); a column with two modes
    "CC": [79.0, 85.0, 78.0, 85.0, 50.0, 81.0, 95.0, 88.0, 97.0, "x", None, True, 70.0],
    "CD": [80.0, 70.0, 90.0],
    "CE": [1.5, 2.5, 2.5, -1.0, 0.0, 3.0, 3.0, 3.0, 10.0],
    "CF": [0.0, 2.5, 3.0],
    "CG": [1.0, 2.0, 2.0, 3.0, 3.0, 4.0],
    # TEXTSPLIT: texts and delimiters
    "CH": ["a,b,c", "x;y,z", "", "one", "a,,b", "A-b-C", "1,2;3,4"],
    "CI": [",", ";"],
    # TEXTSPLIT, delimiters that overlap: texts, delimiters in either order or one inside another
    "CJ": ["p--q-r", "m-pqr", "u;;v", "u,;v", "u;,v"],
    "CK": ["-", "--"],
    "CL": ["--", "-"],
    "CM": ["-p", "pqr"],
    # cancellation: a left operand (CO) and a right one (CP) k units in the last place of the left
    # below it, k 1, 4, 7 (Excel's rule snaps a scalar's result to 0), 8 and 16 (it does not);
    # 0.1+0.2 less 0.3; then a pair far apart. CQ is CP negated, for an addition. CR sums to
    # 5.55E-17 in order, as 0.1+0.2-0.3 does; CS weights it by 1.
    "CO": [1.5, 0.3, 123.456, 1.5, 0.3, 0.1 + 0.2, 5.0],
    "CP": [*(_below(a, k) for a, k in _CANCEL), 0.3, 2.0],
    "CQ": [*(-_below(a, k) for a, k in _CANCEL), -0.3, -2.0],
    "CR": [0.1, 0.2, -0.3],
    "CS": [1.0, 1.0, 1.0],
}


READ = (f"SUM({ANC}({{a}}))", f"ROWS({ANC}({{a}}))", f"COLUMNS({ANC}({{a}}))")

SEQUENCE = [
    DynCase(f"{SEQ}(3)", readers=READ),
    DynCase(f"{SEQ}(3,2)"),
    DynCase(f"{SEQ}(2,3,10,5)"),
    DynCase(f"{SEQ}(4,1,-1,-0.5)"),
    DynCase(f"{SEQ}(1,5,0,0)"),
    DynCase(f"{SEQ}(2.7)"),
    DynCase(f"{SEQ}(3,2.9)"),
    DynCase(f"{SEQ}(0)"),
    DynCase(f"{SEQ}(-1)"),
    DynCase(f'{SEQ}("3")'),
    DynCase(f"{SEQ}(TRUE)"),
    DynCase(f"{SEQ}(3,,5)"),
    DynCase(f"{SEQ}(,3)"),
    DynCase(f"{SEQ}(3,1,AA1)"),
    DynCase(f"{SEQ}(AA2:AA3)"),
    DynCase(f"{SEQ}({{2,3}})"),
    DynCase(f"{SEQ}(1048577)"),
    DynCase(f"{SEQ}(2,2,9E+307,9E+307)"),
    DynCase(f'{SEQ}(3,1,"a")'),
    DynCase(f"{SEQ}(#N/A)"),
    DynCase(f"{SEQ}(5)", way={(2, 0): "in the way"}, readers=READ),
    DynCase(f"{SEQ}(3)*2"),
    DynCase(f"SUM({SEQ}(10))"),
    DynCase(f"{SEQ}(3)", legacy=True),
    DynCase("SEQUENCE(3)"),
    # second set
    DynCase(f"{SEQ}(5,1,100,-7)", readers=READ),
    DynCase(f"{SEQ}(2,4,0.5,0.25)"),
    DynCase(f"{SEQ}(1,1,7,3)"),
    DynCase(f"{SEQ}(2,3)", way={(1, 2): 0.0}),
    DynCase(f"{SEQ}(0.5)"),
    DynCase(f"{SEQ}(2,0)"),
    DynCase(f"{SEQ}(3,1,1,0.1)"),
]

MMULT = [
    DynCase("MMULT(AN1:AO2,AN1:AO2)", readers=READ),
    DynCase("MMULT(AN1:AO2,AP1:AR2)"),
    DynCase("MMULT(AP1:AR2,AN1:AO2)"),
    DynCase("MMULT(AP1:AR2,AS1:AS3)"),
    DynCase("MMULT({1,2},{3;4})"),
    DynCase("MMULT({1,2;3,4},{5;6})"),
    DynCase("MMULT(AT1:AU2,AN1:AO2)"),
    DynCase("MMULT(AV1:AW2,AN1:AO2)"),
    DynCase("MMULT(AX1:AY2,AN1:AO2)"),
    DynCase("MMULT(AZ1:BA2,AN1:AO2)"),
    DynCase("MMULT(BB1:BC2,AN1:AO2)"),
    DynCase('MMULT({"1",2;3,4},{1;1})'),
    DynCase("MMULT({1,TRUE},{1;1})"),
    DynCase("MMULT(2,3)"),
    DynCase("MMULT(AN1,AO1)"),
    DynCase("MMULT({9E+307,9E+307},{10;10})"),
    DynCase("MMULT(AN1:AO2,AN1:AO2)", way={(1, 1): "x"}),
    DynCase("MMULT(AN1:AO2,AN1:AO2)", legacy=True),
    DynCase("SUM(MMULT(AN1:AO2,AN1:AO2))"),
    DynCase("MMULT(#N/A,AN1:AO2)"),
    DynCase("MMULT(AN1:AO2,AS1:AS3)"),
    # second set
    DynCase("MMULT(BJ1:BL3,BJ1:BL3)", readers=READ),
    DynCase("MMULT(BJ1:BL3,BM1:BM3)"),
    DynCase("MMULT(BN1:BP1,BM1:BM3)"),
    DynCase("MMULT(BM1:BM3,BN1:BP1)"),
    DynCase("MMULT(BN1:BP1,BJ1:BL3)"),
    DynCase("MMULT({0.1,0.2,0.3},{0.3;0.2;0.1})"),
    DynCase("MMULT(BJ1:BL3,BN1:BP1)"),
]

UNIQUE = [
    DynCase(f"{UNQ}(AA1:AA8)", readers=READ),
    DynCase(f"{UNQ}(AB1:AB8)"),
    DynCase(f"{UNQ}(AA1:AA8,,TRUE)"),
    DynCase(f"{UNQ}(AB1:AB8,FALSE,TRUE)"),
    DynCase(f"{UNQ}(AD1:AE6)"),
    DynCase(f"{UNQ}(AD1:AD6)"),
    DynCase(f"{UNQ}(AG1:AL2,TRUE)"),
    DynCase(f"{UNQ}(AG1:AL1,TRUE)"),
    DynCase(f"{UNQ}(AG1:AL1,TRUE,TRUE)"),
    DynCase(f"{UNQ}(AC1:AC12)"),
    DynCase(f"{UNQ}(AF1:AF7)"),
    DynCase(f"{UNQ}({{1,1,2}})"),
    DynCase(f"{UNQ}({{1;1;2}})"),
    DynCase(f"{UNQ}({{1,1,2}},TRUE)"),
    DynCase(f"{UNQ}({{1;1;2;2}},,TRUE)"),
    DynCase(f'{UNQ}(AA1:AA8,"x")'),
    DynCase(f"{UNQ}(5)"),
    DynCase(f"{UNQ}(AA1:AA8)", way={(3, 0): 1.0}),
    DynCase(f"{UNQ}(AA1:AA8)", legacy=True),
    DynCase(f"ROWS({UNQ}(AB1:AB8))"),
    DynCase(f"{UNQ}(AA1:AA8,1,0)"),
    # second set
    DynCase(f"{UNQ}(BE1:BE10)", readers=READ),
    DynCase(f"{UNQ}(BF1:BF10)"),
    DynCase(f"{UNQ}(BF1:BF10,,TRUE)"),
    DynCase(f"{UNQ}(BG1:BH6)"),
    DynCase(f"{UNQ}(BG1:BG6,,TRUE)"),
    DynCase(f"{UNQ}(BR1:BR10)"),
    DynCase(f"{UNQ}(BR1:BR10,,TRUE)"),
    DynCase("UNIQUE(AA1:AA8)"),
]

SORT = [
    DynCase(f"{SRT}(AA1:AA8)", readers=READ),
    DynCase(f"{SRT}(AA1:AA8,,-1)"),
    DynCase(f"{SRT}(AB1:AB8)"),
    DynCase(f"{SRT}(AC1:AC12)"),
    DynCase(f"{SRT}(AC1:AC12,,-1)"),
    DynCase(f"{SRT}(AD1:AE6)"),
    DynCase(f"{SRT}(AD1:AE6,2,-1)"),
    DynCase(f"{SRT}(AD1:AE6,{{1,2}},{{1,-1}})"),
    DynCase(f"{SRT}(AD1:AE6,{{1,2}},-1)"),
    DynCase(f"{SRT}(AG1:AL2,1,1,TRUE)"),
    DynCase(f"{SRT}(AG1:AL2,2,-1,TRUE)"),
    DynCase(f"{SRT}(AD1:AE6,3)"),
    DynCase(f"{SRT}(AD1:AE6,0)"),
    DynCase(f"{SRT}(AD1:AE6,1,0)"),
    DynCase(f"{SRT}(AD1:AE6,1,2)"),
    DynCase(f'{SRT}(AD1:AE6,"1")'),
    DynCase(f"{SRT}({{3,1,2}})"),
    DynCase(f"{SRT}({{3,1,2}},1,1,TRUE)"),
    DynCase(f"{SRT}({{3;1;2}})"),
    DynCase(f"{SRT}(AF1:AF7)"),
    DynCase(f"{SRT}(5)"),
    DynCase(f"{SRT}(AA1:AA8)", way={(4, 0): "x"}),
    DynCase(f"{SRT}(AA1:AA8)", legacy=True),
    DynCase(f"{SRT}(AD1:AE6,1.9)"),
    # second set
    DynCase(f"{SRT}(BE1:BE10)", readers=READ),
    DynCase(f"{SRT}(BF1:BF10)"),
    DynCase(f"{SRT}(BF1:BF10,,-1)"),
    DynCase(f"{SRT}(BG1:BH6)"),
    DynCase(f"{SRT}(BG1:BH6,1,-1)"),
    DynCase(f"{SRT}(BR1:BR10)"),
    DynCase(f"{SRT}(BR1:BR10,,-1)"),
]

SORTBY = [
    DynCase(f"{SBY}(AE1:AE6,AD1:AD6)", readers=READ),
    DynCase(f"{SBY}(AE1:AE6,AD1:AD6,-1)"),
    DynCase(f"{SBY}(AD1:AE6,AD1:AD6,1,AE1:AE6,-1)"),
    DynCase(f"{SBY}(AD1:AE6,AD1:AD6,-1,AE1:AE6,1)"),
    DynCase(f"{SBY}(AB1:AB8,AA1:AA8)"),
    DynCase(f"{SBY}(AA1:AA8,AB1:AB8)"),
    DynCase(f"{SBY}(AG1:AL2,AG2:AL2)"),
    DynCase(f"{SBY}(AG1:AL2,AG1:AL1,-1)"),
    DynCase(f"{SBY}(AE1:AE6,AD1:AD5)"),
    DynCase(f"{SBY}(AE1:AE6,AG1:AL1)"),
    DynCase(f"{SBY}(AE1:AE6,{{3;1;2;6;5;4}})"),
    DynCase(f"{SBY}({{10;20;30}},{{3;1;2}})"),
    DynCase(f"{SBY}(AE1:AE6,AD1:AD6,0)"),
    DynCase(f"{SBY}(AE1:AE6,AD1:AD6,2)"),
    DynCase(f"{SBY}(AC1:AC12,AC1:AC12)"),
    DynCase(f"{SBY}(AE1:AE6,AD1:AD6)", way={(1, 0): 0.0}),
    DynCase(f"{SBY}(AE1:AE6,AD1:AD6)", legacy=True),
    DynCase(f"{SBY}(AE1:AE6,AD1:AE6)"),
    # second set
    DynCase(f"{SBY}(BH1:BH6,BG1:BG6)", readers=READ),
    DynCase(f"{SBY}(BH1:BH6,BG1:BG6,-1)"),
    DynCase(f"{SBY}(BF1:BF10,BE1:BE10)"),
    DynCase(f"{SBY}(BE1:BE10,BF1:BF10,-1)"),
    DynCase(f"{SBY}(BR1:BR10,BR1:BR10,-1)"),
    DynCase(f"{SBY}(BG1:BH6,BG1:BG6,1,BH1:BH6,-1)"),
    DynCase("SORTBY(AE1:AE6,AD1:AD6)"),
]

FILTER = [
    DynCase(f"{FLT}(AD1:AE6,AE1:AE6>2)", readers=READ),
    DynCase(f'{FLT}(AE1:AE6,AD1:AD6="a")'),
    DynCase(f"{FLT}(AE1:AE6,AE1:AE6>10)"),
    DynCase(f'{FLT}(AE1:AE6,AE1:AE6>10,"none")'),
    DynCase(f"{FLT}(AE1:AE6,AE1:AE6>10,{{1,2}})"),
    DynCase(f"{FLT}(AE1:AE6,AE1:AE6>10,AA1:AA3)"),
    DynCase(f"{FLT}(AE1:AE6,AE1:AE6-3)"),
    DynCase(f"{FLT}(AE1:AE6,AD1:AD6)"),
    DynCase(f"{FLT}(AA1:AA8,AC1:AC8)"),
    DynCase(f"{FLT}(AE1:AE6,AE1:AE5>2)"),
    DynCase(f"{FLT}(AG1:AL2,AG2:AL2=1)"),
    DynCase(f"{FLT}(AG1:AL2,AG1:AL1=3)"),
    DynCase(f"{FLT}({{1;2;3}},{{TRUE;FALSE;TRUE}})"),
    DynCase(f"{FLT}({{1,2,3}},{{1,0,1}})"),
    DynCase(f"{FLT}(AD1:AE6,AD1:AE6=1)"),
    DynCase(f"{FLT}(AE1:AE6,TRUE)"),
    DynCase(f'{SRT}({FLT}(AE1:AE6,AD1:AD6<>"b"),,-1)'),
    DynCase(f'{FLT}(AE1:AE6,(AD1:AD6="a")*(AE1:AE6>2))'),
    DynCase(f"{FLT}(AE1:AE6,AE1:AE6>2)", way={(1, 0): "x"}),
    DynCase(f"{FLT}(AE1:AE6,AE1:AE6>2)", legacy=True),
    DynCase(f"{FLT}(AE1:AE6,AE1:AE6>10,#N/A)"),
    DynCase(f'{FLT}(AE1:AE6,AE1:AE6>10,"")'),
    # second set
    DynCase(f"{FLT}(BG1:BH6,BG1:BG6=2)", readers=READ),
    DynCase(f"{FLT}(BF1:BF10,BE1:BE10>0)"),
    DynCase(f"{FLT}(BE1:BE10,BE1:BE10>1E11)"),
    DynCase(f"{FLT}(BE1:BE10,BE1:BE10>1E11,0)"),
    DynCase(f"{FLT}(BR1:BR10,BE1:BE10>0)"),
    DynCase(f"{FLT}(BE1:BE10,BR1:BR10)"),
]

# The reshaping functions, over BT1:BV4 (T1, first set) and BX1:CA3 (T2, second set).
T1, T2 = "BT1:BV4", "BX1:CA3"
CC, CR = "_xlfn.CHOOSECOLS", "_xlfn.CHOOSEROWS"
TK, DR, EX = "_xlfn.TAKE", "_xlfn.DROP", "_xlfn.EXPAND"
VS, HS = "_xlfn.VSTACK", "_xlfn.HSTACK"
TC, TR = "_xlfn.TOCOL", "_xlfn.TOROW"
WR, WC = "_xlfn.WRAPROWS", "_xlfn.WRAPCOLS"

CHOOSE = [
    DynCase(f"{CC}({T1},1)", readers=READ),
    DynCase(f"{CC}({T1},1,3)"),
    DynCase(f"{CC}({T1},-1)"),
    DynCase(f"{CC}({T1},-3)"),
    DynCase(f"{CC}({T1},0)"),
    DynCase(f"{CC}({T1},4)"),
    DynCase(f"{CC}({T1},-4)"),
    DynCase(f"{CC}({T1},{{1,1,-1}})"),
    DynCase(f"{CC}({T1},{{2;3}})"),
    DynCase(f"{CC}({T1},2.9)"),
    DynCase(f"{CC}({T1},-1.9)"),
    DynCase(f'{CC}({T1},"2")'),
    DynCase(f"{CC}({T1},TRUE)"),
    DynCase(f"{CC}({T1},#N/A)"),
    DynCase(f"{CC}({T1},)"),
    DynCase(f"{CC}({T1},BT1:BT2)"),
    DynCase(f"{CC}({T1},BT1:BT2)", legacy=True),
    DynCase(f"{CC}({T1},1)", legacy=True),
    DynCase(f"{CC}(5,1)"),
    DynCase(f"{CC}({{1,2,3;4,5,6}},{{3,1}})"),
    DynCase(f"{CC}({T1},1,{{2,3}})"),
    DynCase(f"{CC}({T1},{{1,0}})"),
    DynCase(f"{CC}({T1},{{1,#N/A}})"),
    DynCase(f"{CC}({T1},BU2)"),
    DynCase(f"{CC}({T1},2)", way={(1, 0): "in the way"}),
    DynCase(f"CHOOSECOLS({T1},1)"),
    DynCase(f'{CC}({T1},"x")'),
    DynCase(f"{CC}({T1},BT1)"),
    DynCase(f"SUM({CC}({T1},1))"),
    DynCase(f"{CR}({T1},1)", readers=READ),
    DynCase(f"{CR}({T1},2)"),
    DynCase(f"{CR}({T1},-1)"),
    DynCase(f"{CR}({T1},{{1;1;-1}})"),
    DynCase(f"{CR}({T1},{{2,4}})"),
    DynCase(f"{CR}({T1},0)"),
    DynCase(f"{CR}({T1},5)"),
    DynCase(f"{CR}({T1},-5)"),
    DynCase(f"{CR}({T1},1.5)"),
    DynCase(f"{CR}({T1},-1.5)"),
    DynCase(f"{CR}({T1},0.5)"),
    DynCase(f'{CR}("x",1)'),
    DynCase(f'{CR}("x",2)'),
    DynCase(f"{CR}({T1},{{1,#N/A}})"),
    DynCase(f"{CR}({T1},BT1:BT2)"),
    DynCase(f"{CR}({T1},3)", legacy=True),
    DynCase(f"CHOOSEROWS({T1},1)"),
    # second set
    DynCase(f"{CC}({T2},-2,2)", readers=READ),
    DynCase(f"{CR}({T2},3,1)"),
    DynCase(f"{CR}({T2},-3)"),
    DynCase(f"{CC}({T2},{{4,4}})"),
    DynCase(f"{CR}({T2},{{2;2}},1)"),
    DynCase(f"{CC}({T2},5)"),
    DynCase(f"{CR}({T2},4)"),
    DynCase(f"{CC}(BX1:BX3,1,1,1)"),
    DynCase(f"{CR}({{1;2;3}},-1,-2,-3)"),
    DynCase(f"{CC}({T2},BY2)"),
    # plain formulas over a whole column; a two-dimensional array of indexes; an error as the array,
    # inside it and in a cell given as it
    DynCase(f"{CC}(BT:BT,1)", legacy=True),
    DynCase(f"{CR}(BT:BT,1)", legacy=True),
    DynCase(f"{CC}({T1},{{1,2;3,1}})"),
    DynCase(f"{CC}(#N/A,1)"),
    DynCase(f"{CR}({{1,#N/A;3,4}},2)"),
    DynCase(f"{CC}(BY2,1)"),
    # an empty array argument
    DynCase(f"{CC}(,1)"),
    DynCase(f"{CR}(,-1)"),
]

DROPTAKE = [
    DynCase(f"{TK}({T1},2)", readers=READ),
    DynCase(f"{TK}({T1},-2)"),
    DynCase(f"{TK}({T1},,2)"),
    DynCase(f"{TK}({T1},2,-1)"),
    DynCase(f"{TK}({T1},0)"),
    DynCase(f"{TK}({T1},10)"),
    DynCase(f"{TK}({T1},-10,-10)"),
    DynCase(f"{TK}({T1},1.9)"),
    DynCase(f'{TK}({T1},"2")'),
    DynCase(f"{TK}({T1},TRUE)"),
    DynCase(f"{TK}({T1},#N/A)"),
    DynCase(f"{TK}({T1},{{1,2}})"),
    DynCase(f"{TK}({T1},,)"),
    DynCase(f"{TK}(5,1)"),
    DynCase(f"{TK}({{1,2,3;4,5,6}},-1,2)"),
    DynCase(f"{TK}({T1},1,0)"),
    DynCase(f"{TK}({T1},-1.9)"),
    DynCase(f"{TK}({T1},BT1:BT2)"),
    DynCase(f"{TK}({T1},2)", legacy=True),
    DynCase(f"{TK}({T1},BT1:BT2)", legacy=True),
    DynCase(f"TAKE({T1},1)"),
    DynCase(f"{TK}({T1},2)", way={(0, 1): "in the way"}),
    DynCase(f'{TK}({T1},"x")'),
    DynCase(f"{TK}({T1},1048577)"),
    DynCase(f"{DR}({T1},2)", readers=READ),
    DynCase(f"{DR}({T1},-2)"),
    DynCase(f"{DR}({T1},,1)"),
    DynCase(f"{DR}({T1},1,-1)"),
    DynCase(f"{DR}({T1},0)"),
    DynCase(f"{DR}({T1},4)"),
    DynCase(f"{DR}({T1},-4)"),
    DynCase(f"{DR}({T1},10)"),
    DynCase(f"{DR}({T1},0,3)"),
    DynCase(f"{DR}({T1},1.9)"),
    DynCase(f'{DR}({T1},"x")'),
    DynCase(f"{DR}(5,0)"),
    DynCase(f"{DR}(5,1)"),
    DynCase(f"{DR}({T1},{{0,1}})"),
    DynCase(f"{DR}({T1},)"),
    DynCase(f"{DR}({T1},#DIV/0!)"),
    DynCase(f"{EX}({{1,2;3,4}},3,3)", readers=READ),
    DynCase(f"{EX}({{1,2;3,4}},3,3,0)"),
    DynCase(f'{EX}({{1,2;3,4}},3,,"x")'),
    DynCase(f"{EX}({{1,2;3,4}},,3)"),
    DynCase(f"{EX}({{1,2;3,4}},1,2)"),
    DynCase(f"{EX}({{1,2;3,4}},2,2)"),
    DynCase(f'{EX}({T1},5,4,"")'),
    DynCase(f"{EX}({T1},5)"),
    DynCase(f"{EX}(1,2,2)"),
    DynCase(f"{EX}({{1,2}},2,2,{{9,8}})"),
    DynCase(f"{EX}({{1,2}},2,2,#DIV/0!)"),
    DynCase(f"{EX}({{1,2}},-1)"),
    DynCase(f"{EX}({{1,2}},1.5,3.9)"),
    DynCase(f"{EX}({{1,2}},2,2,BU2)"),
    DynCase(f"{EX}({{1,2}},1048577)"),
    DynCase(f"{EX}({{1,2}},2,,)"),
    DynCase(f"{EX}({{1,2}},2,0)"),
    DynCase(f'{EX}({{1,2}},"2")'),
    DynCase(f"{EX}({{1,2}},TRUE)"),
    DynCase(f"{EX}({{1,2}},#N/A)"),
    DynCase("EXPAND({1,2},2)"),
    # second set
    DynCase(f"{TK}({T2},2,-3)", readers=READ),
    DynCase(f"{TK}({T2},-1)"),
    DynCase(f"{DR}({T2},-1,1)"),
    DynCase(f"{DR}({T2},1,-2)"),
    DynCase(f'{EX}({T2},4,5,"-")'),
    DynCase(f"{EX}(BX1:BX3,3,2,TRUE)"),
    DynCase(f"{TK}(BY1:BY3,-2)"),
    DynCase(f"{DR}({T2},{{1;2}})"),
    # plain formulas over constants, ranges and whole columns (TAKE and DROP give ranges); counts
    # given as arrays over constants; an error as the array; EXPAND's empty pad_with
    DynCase(f"{TK}({{1,2;3,4}},1)", legacy=True),
    DynCase(f"{TK}(BT:BT,2)", legacy=True),
    DynCase(f"{DR}({T1},0)", legacy=True),
    DynCase(f"{EX}({T1},4)", legacy=True),
    DynCase(f"{TK}(5,{{1,1}})"),
    DynCase(f"{TK}({{1,2;3,4}},{{1,2}})"),
    DynCase(f"{DR}(5,{{0,0}})"),
    DynCase(f"{EX}(1,{{1,2}})"),
    DynCase(f"{TK}(#N/A,1)"),
    DynCase(f"{EX}(#N/A,2)"),
    DynCase(f"{EX}({{1,2}},2,3,)"),
    DynCase(f"{DR}(BT:BT,1)", legacy=True),
    # an empty array argument
    DynCase(f'{EX}(,2,2,"x")'),
    DynCase(f"{EX}(,1)"),
    DynCase(f"{TK}(,,)"),
    DynCase(f"{DR}(,0)"),
]

STACK = [
    DynCase(f"{VS}({{1,2}},{{3,4}})", readers=READ),
    DynCase(f"{VS}({{1,2,3}},{{4}})"),
    DynCase(f'{VS}(1,"a",TRUE)'),
    DynCase(f"{VS}({T1},BX1:BZ3)"),
    DynCase(f"{VS}(BT1:BT2,BU1:BU2)"),
    DynCase(f"{VS}(#N/A,1)"),
    DynCase(f"{VS}({{1,2}},{{3,4}})", way={(1, 1): 0.0}),
    DynCase(f"{VS}(BU2:BU2,)"),
    DynCase(f"{VS}({T1})"),
    DynCase(f"{VS}({{1;2}},{{3,4,5}})"),
    DynCase(f'{VS}("",BU4)'),
    DynCase(f"{VS}({{1,2}},{{3,4}})", legacy=True),
    DynCase("VSTACK(1,2)"),
    DynCase(f"SUM({VS}(1,2,3))"),
    DynCase(f'{VS}({SEQ}(2),{{"a","b"}})'),
    DynCase(f"{HS}({{1;2}},{{3;4}})", readers=READ),
    DynCase(f"{HS}({{1;2;3}},5)"),
    DynCase(f'{HS}(1,"",FALSE)'),
    DynCase(f"{HS}(BT1:BT3,BV1:BV3)"),
    DynCase(f"{HS}(BU2)"),
    DynCase(f"{HS}({{1,2;3,4}},{{5;6;7}})"),
    DynCase(f"{HS}({T1},{T1})"),
    DynCase(f'{HS}(#DIV/0!,"x")'),
    DynCase(f"{HS}({{1;2}},{{3;4}})", way={(1, 0): "in the way"}),
    DynCase("HSTACK(1,2)"),
    # second set
    DynCase(f"{HS}(BX1:BX3,BY1:BY3,CA1:CA3)", readers=READ),
    DynCase(f"{VS}(BX1:CA1,BX3:CA3)"),
    DynCase(f"{HS}(BZ1:BZ3,{{1;2}})"),
    DynCase(f"{VS}(BY1:BY3,BX2)"),
    # plain formulas over a range; errors given directly, by reference and inside an array; an
    # empty argument
    DynCase(f"{VS}({T1})", legacy=True),
    DynCase(f"{HS}({T1})", legacy=True),
    DynCase(f"{VS}(1,#N/A)"),
    DynCase(f"{HS}({{1,2}},#N/A)"),
    DynCase(f"{VS}(BY2,1)"),
    DynCase(f"{VS}({{1,#N/A}})"),
    DynCase(f"{HS}(1,)"),
    # an empty array argument
    DynCase(f"{VS}(,)"),
    DynCase(f"{HS}(,{{1;2}})"),
]

TOCOL = [
    DynCase(f"{TC}({T1})", readers=READ),
    DynCase(f"{TC}({T1},1)"),
    DynCase(f"{TC}({T1},2)"),
    DynCase(f"{TC}({T1},3)"),
    DynCase(f"{TC}({T1},0,TRUE)"),
    DynCase(f"{TC}({T1},4)"),
    DynCase(f"{TC}({T1},-1)"),
    DynCase(f"{TC}({T1},1.5)"),
    DynCase(f'{TC}({T1},"1")'),
    DynCase(f"{TC}(5)"),
    DynCase(f"{TC}(BU2)"),
    DynCase(f"{TC}(BU2,1)"),
    DynCase(f"{TC}({{1,2;3,4}},,1)"),
    DynCase(f"{TC}(#N/A,2)"),
    DynCase(f'{TC}({T1},0,"x")'),
    DynCase(f"{TC}({T1},TRUE)"),
    DynCase(f"{TC}({T1},{{0,1}})"),
    DynCase(f"{TC}({T1})", legacy=True),
    DynCase(f"TOCOL({T1})"),
    DynCase(f"{TC}({{1,2}})", way={(1, 0): "in the way"}),
    DynCase(f"{TC}({T1},#N/A)"),
    DynCase(f"{TR}(BT1:BV3)", readers=READ),
    DynCase(f"{TR}(BT1:BV3,3,TRUE)"),
    DynCase(f"{TR}({{1,2;3,4}})"),
    DynCase(f"{TR}(BT1:BV3,1)"),
    DynCase(f"{TR}(BU1:BU4,1)"),
    # second set
    DynCase(f"{TC}({T2})", readers=READ),
    DynCase(f"{TC}({T2},3,TRUE)"),
    DynCase(f"{TR}({T2},2)"),
    DynCase(f"{TR}(BZ1:BZ3,1)"),
    DynCase(f"{TC}(BY1:BZ3,1,1)"),
    # plain formulas over a range and a whole column; an error cell and an error inside an array,
    # ignored
    DynCase(f"{TR}({T1})", legacy=True),
    DynCase(f"{TC}(BY2,2)"),
    DynCase(f"{TC}({{1,#N/A}},2)"),
    DynCase(f"{TC}(BT:BT,1)", legacy=True),
    # an empty array argument
    DynCase(f"{TC}(,0)"),
    DynCase(f"{TR}(,1,TRUE)"),
]

WRAP = [
    DynCase(f"{WR}({{1,2,3,4,5}},2)", readers=READ),
    DynCase(f"{WR}({{1,2,3,4,5}},2,0)"),
    DynCase(f"{WR}({{1;2;3;4;5}},3)"),
    DynCase(f"{WR}({{1,2;3,4}},2)"),
    DynCase(f"{WR}({{1,2,3}},0)"),
    DynCase(f"{WR}({{1,2,3}},5)"),
    DynCase(f"{WR}({{1,2,3}},1.9)"),
    DynCase(f'{WR}({{1,2,3}},"2")'),
    DynCase(f'{WR}(BT1:BT4,3,"")'),
    DynCase(f"{WR}(BU1:BU4,2)"),
    DynCase(f"{WR}(7,2)"),
    DynCase(f"{WR}({{1,2,3}},-1)"),
    DynCase(f"{WR}({{1,2,3}},#N/A)"),
    DynCase(f"{WR}({{1,2,3}},2,#DIV/0!)"),
    DynCase(f"{WR}({{1,2,3}},2,{{8,9}})"),
    DynCase(f"{WR}({{1,2,3}},{{1,2}})"),
    DynCase(f"{WR}(BT1:BV1,2)"),
    DynCase(f"{WR}({T1},2)"),
    DynCase(f"{WR}({{1,2,3}},2)", legacy=True),
    DynCase("WRAPROWS({1,2,3},2)"),
    DynCase(f"{WR}({{1,2,3,4}},2)", way={(1, 1): "in the way"}),
    DynCase(f"{WR}({{1,2,3}},2,)"),
    DynCase(f"{WR}({{1,2,3}},16385)"),
    DynCase(f"{WC}({{1,2,3,4,5}},2)", readers=READ),
    DynCase(f'{WC}({{1,2,3,4,5}},2,"x")'),
    DynCase(f"{WC}({{1;2;3}},3)"),
    DynCase(f"{WC}({{1,2;3,4}},2)"),
    DynCase(f"{WC}({{1,2,3}},0)"),
    DynCase(f"{WC}(BV1:BV4,3)"),
    DynCase(f"{WC}({{1,2,3}},5)"),
    DynCase(f"{WC}({{1,2,3}},1048577)"),
    # second set
    DynCase(f'{WR}(BX1:CA1,3,"-")', readers=READ),
    DynCase(f"{WC}(BY1:BY3,2)"),
    DynCase(f"{WR}(BZ1:BZ3,2)"),
    DynCase(f"{WC}(CA1:CA3,1)"),
    # plain formulas over a range; pad_with empty and an array; an error as the vector; counts as
    # an array and fractional
    DynCase(f"{WR}(BT1:BT4,2)", legacy=True),
    DynCase(f"{WC}(BT1:BT4,2)", legacy=True),
    DynCase(f"{WC}({{1,2,3}},2,)"),
    DynCase(f"{WR}(#N/A,1)"),
    DynCase(f"{WC}({{1,2,3}},2,{{8,9}})"),
    DynCase(f"{WR}({{1,2,3}},{{2;3}})"),
    DynCase(f"{WR}(BX1:CA1,2.5)"),
    # an empty array argument
    DynCase(f"{WR}(,1)"),
    DynCase(f"{WC}(,3,0)"),
]

# INDEX with a 0 index over a single row or column (a typed INDEX(Z1:Z1,0,1) is 1).
INDEX = [
    DynCase("INDEX(BT1:BT4,0,1)", readers=READ),
    DynCase("INDEX(BT1:BT4,0,2)"),
    DynCase("INDEX(BT1:BV1,0,2)"),
    DynCase("INDEX(BT1:BV1,1,0)"),
    DynCase("INDEX(BT1:BT1,0,1)"),
    DynCase("INDEX(BT1:BT4,0,1)", legacy=True),
    DynCase("INDEX(BT1:BT4,0)"),
    DynCase("INDEX({1;2;3},0,1)"),
    DynCase("INDEX({1,2,3},0,3)"),
    # second set
    DynCase("INDEX(BX1:BX3,0,1)", readers=READ),
    DynCase("INDEX(BX2:CA2,0,4)"),
    # a column index of 0 given, against one left out
    DynCase("INDEX(BT1:BV1,2,0)"),
    DynCase("INDEX(BT1:BT4,2,0)"),
    DynCase("INDEX(BT1:BV1,2)"),
    DynCase("INDEX(BT1:BT4,1,)"),
]

MU, MI = "_xlfn.MUNIT", "MINVERSE"
MATRIX = [
    DynCase(f"{MU}(3)", readers=READ),
    DynCase(f"{MU}(1)"),
    DynCase(f"{MU}(0)"),
    DynCase(f"{MU}(2.9)"),
    DynCase(f'{MU}("3")'),
    DynCase(f"{MU}(TRUE)"),
    DynCase(f"{MU}(#N/A)"),
    DynCase(f"{MU}({{1,2}})"),
    DynCase(f"{MU}(BT1:BT2)"),
    DynCase(f"{MU}(3)", legacy=True),
    DynCase(f"{MU}(3)", way={(1, 1): "in the way"}),
    DynCase("MUNIT(2)"),
    DynCase(f"{MU}(11)"),
    DynCase(f"{MI}({{1,2;3,4}})", readers=READ),
    DynCase(f"{MI}(AN1:AO2)"),
    DynCase(f"{MI}({{1,2;2,4}})"),
    DynCase(f"{MI}(AT1:AU2)"),
    DynCase(f"{MI}(AV1:AW2)"),
    DynCase(f"{MI}(AX1:AY2)"),
    DynCase(f"{MI}(AZ1:BA2)"),
    DynCase(f"{MI}(BB1:BC2)"),
    DynCase(f"{MI}({{1,2,3}})"),
    DynCase(f"{MI}(5)"),
    DynCase(f"{MI}({{1,2;3,4}})", legacy=True),
    DynCase(f"{MI}({{0,1;1,0}})"),
    DynCase(f"{MI}({{1,2;3,4}})", way={(1, 0): 0.0}),
    DynCase("MDETERM(AN1:AO2)"),
    DynCase(f"{MI}({MU}(3))"),
    # second set
    DynCase(f"{MI}(BJ1:BL3)", readers=READ),
    DynCase(f"{MU}(BJ1)"),
    DynCase("MDETERM(BJ1:BL3)"),
]

FQ, MM, TS, RA = "FREQUENCY", "_xlfn.MODE.MULT", "_xlfn.TEXTSPLIT", "_xlfn.RANDARRAY"
FREQUENCY_MODE = [
    DynCase(f"{FQ}(CC1:CC13,CD1:CD3)", readers=READ),
    DynCase(f"{FQ}(CC1:CC13,{{70;80;90}})"),
    DynCase(f"{FQ}(CC1:CC13,80)"),
    DynCase(f"{FQ}(CC1:CC13,{{70,80,90}})"),
    DynCase(f"{FQ}({{1,2,2,3}},{{2,2}})"),
    DynCase(f"{FQ}({{1,2,3}},CZ1:CZ2)"),
    DynCase(f'{FQ}("a",{{1;2}})'),
    DynCase(f"{FQ}(#N/A,{{1;2}})"),
    DynCase(f"{FQ}({{1,#N/A}},{{1;2}})"),
    DynCase(f'{FQ}({{1,2}},"x")'),
    DynCase(f"{FQ}(CC1:CC13,CD1:CD3)", legacy=True),
    DynCase(f"{FQ}(CC1:CC13,CD1:CD3)", way={(1, 0): "in the way"}),
    DynCase(f"{FQ}(5,5)"),
    DynCase(f"{FQ}({{-1,0,1}},{{0;0.5}})"),
    DynCase(f"{MM}(CG1:CG6)", readers=READ),
    DynCase(f"{MM}({{1,2,3}})"),
    DynCase(f"{MM}({{1,1,2}})"),
    DynCase(f"{MM}({{3,1,3,1,2}})"),
    DynCase(f"{MM}(1,1,2,2)"),
    DynCase(f"{MM}(CC1:CC13)"),
    DynCase(f'{MM}({{"a","a",1}})'),
    DynCase(f"{MM}({{1,#N/A,1}})"),
    DynCase(f"{MM}(CG1:CG6)", legacy=True),
    DynCase(f"{MM}({{1,1,2,2}},{{3,3}})"),
    DynCase(f"{MM}(TRUE,TRUE)"),
    DynCase("MODE.MULT(CG1:CG6)"),
    # second set
    DynCase(f"{FQ}(CE1:CE9,CF1:CF3)", readers=READ),
    DynCase(f"{FQ}(CE1:CE9,{{3;0}})"),
    DynCase(f"{MM}(CE1:CE9)"),
    # bins with no number among them, against negative data; logicals and text given directly
    DynCase(f'{FQ}({{-1,1}},"x")'),
    DynCase(f"{FQ}({{-1,1}},CZ1)"),
    DynCase(f"{FQ}({{-2,-1,0.5}},CZ1:CZ3)"),
    DynCase(f'{FQ}({{1,2}},{{"x";1}})'),
    DynCase(f"{MM}(TRUE,TRUE,1,1)"),
    DynCase(f"{MM}({{TRUE,TRUE,1}})"),
    DynCase(f'{MM}("1","1")'),
]

TEXTSPLIT = [
    DynCase(f'{TS}("a,b,c",",")', readers=READ),
    DynCase(f'{TS}("a,b;c,d",",",";")'),
    DynCase(f'{TS}("a,b;c",",",";")'),
    DynCase(f'{TS}("a,b;c",",",";",,,"-")'),
    DynCase(f'{TS}("a,,b",",")'),
    DynCase(f'{TS}("a,,b",",",,TRUE)'),
    DynCase(f'{TS}("a1b2c",{{"1","2"}})'),
    DynCase(f'{TS}("aXbxc","x")'),
    DynCase(f'{TS}("aXbxc","x",,,1)'),
    DynCase(f'{TS}("",",")'),
    DynCase(f'{TS}("abc","")'),
    DynCase(f'{TS}("abc",",")'),
    DynCase(f'{TS}("a,b",,";")'),
    DynCase(f'{TS}("a;b",,";")'),
    DynCase(f'{TS}(CH1:CH2,",")'),
    DynCase(f"{TS}(123,2)"),
    DynCase(f'{TS}("a,b",",")', legacy=True),
    DynCase(f'{TS}(#N/A,",")'),
    DynCase(f'{TS}("a,b",#N/A)'),
    DynCase(f'{TS}("a, b",{{","," "}})'),
    DynCase(f'{TS}("a,b;c,d;",",",";",TRUE)'),
    DynCase(f'{TS}("a,b;c,d;",",",";")'),
    DynCase(f'{TS}("a,b",",")', way={(0, 1): "in the way"}),
    DynCase(f'{TS}("a,b",",",,,2)'),
    DynCase(f'{TS}("a,b",",",,"x")'),
    DynCase('TEXTSPLIT("a,b",",")'),
    # second set
    DynCase(f'{TS}(CH5,",")', readers=READ),
    DynCase(f'{TS}(CH6,"-",,,1)'),
    DynCase(f'{TS}(CH7,",",";")'),
    DynCase(f"{TS}(CH4,CI1:CI2)"),
    # delimiters that overlap: the same start in either order, a shorter one starting first, one
    # inside another, a column and a row delimiter overlapping or the same, case
    DynCase(f'{TS}("a--b-c",{{"-","--"}})'),
    DynCase(f'{TS}("a--b-c",{{"--","-"}})'),
    DynCase(f'{TS}("x-abc",{{"-a","abc"}})'),
    DynCase(f'{TS}("abc",{{"bc","ab"}})'),
    DynCase(f'{TS}("a-->b",{{"->","--"}})'),
    DynCase(f'{TS}("a;;b",";;",";")'),
    DynCase(f'{TS}("a;;b",";",";;")'),
    DynCase(f'{TS}("a,;b",",;",";")'),
    DynCase(f'{TS}("a;b",";",";")'),
    DynCase(f'{TS}("aXxb",{{"x","XX"}},,,1)'),
    DynCase(f'{TS}("aXxb",{{"x","XX"}})'),
    # second set
    DynCase(f"{TS}(CJ1,CK1:CK2)"),
    DynCase(f"{TS}(CJ1,CL1:CL2)"),
    DynCase(f"{TS}(CJ2,CM1:CM2)"),
    DynCase(f'{TS}(CJ3,";;",";")'),
    DynCase(f'{TS}(CJ4,",;",";")'),
    # a row delimiter starting before a column one inside it; the same start, the column one
    # shorter; the same delimiter in both without regard to case; overlapping row delimiters alone
    DynCase(f'{TS}("a;,b",",",";,")'),
    DynCase(f'{TS}("a,;b",",",",;")'),
    DynCase(f'{TS}("aXb","x","X",,1)'),
    DynCase(f'{TS}("a;;b",,{{";",";;"}})'),
    DynCase(f'{TS}("a;;b;c",",",{{";;",";"}},TRUE)'),
    # second set
    DynCase(f'{TS}(CJ5,",",";,")'),
]

LT, PM = "_xlfn.LET", "_xlpm."


def _let(*parts: str) -> str:
    """``_xlfn.LET`` over its parts, a leading ``~`` marking a name (written with ``_xlpm.``)."""
    return f"{LT}(" + ",".join(PM + p[1:] if p.startswith("~") else p for p in parts) + ")"


def _at(i: int) -> str:
    """The anchor of case ``i`` (``anchor_of``), for a case that reads its own cell."""
    return f"B{1 + i * BLOCK}"


# LET: scoping, defined names shadowed (x is 100, rate 0.5: NAMES), bindings never used, a binding
# reading the formula's own cell, references bound and spilled, errors in a binding
LET = [
    DynCase(_let("~x", "AA1:AA3", "~x"), legacy=True),
    DynCase(_let("~x", "1", "~x+1")),
    DynCase(_let("~x", "2", "~y", f"{PM}x*3", f"{PM}x+{PM}y")),
    DynCase(_let("~x", "1", _let("~x", f"{PM}x+10", f"{PM}x*2"))),
    DynCase(_let("~x", "1", "~y", _let("~x", "5", "~x"), f"{PM}x+{PM}y")),
    DynCase(_let("~x", "1", "~X+1")),
    DynCase("x"),
    DynCase(_let("~x", "1", "~x")),
    DynCase(_let("~y", "x", "~x", "2", f"{PM}y+{PM}x")),
    DynCase(_let("~x", "1", "x+1")),
    DynCase(_let("~x", "~y", "~y", "1", "~x")),
    DynCase(_let("~x", "1")),
    DynCase(_let("~sum", "1", "~sum+1")),
    DynCase(_let("~a1", "1", "~a1")),
    DynCase(_let("~x.y", "1", "~x.y")),
    DynCase(_let("~x", _at(15), "5")),
    DynCase(_let("~x", _at(16), f"IF(FALSE,{PM}x,5)")),
    DynCase(_let("~x", "RAND()", f"{PM}x-{PM}x")),
    DynCase(_let("~x", "AA1:AA3", "~x"), readers=READ),
    DynCase(_let("~x", "AA1:AA3", f"ROWS({PM}x)")),
    DynCase(_let("~x", "AA1:AA3", f"ISREF({PM}x)")),
    DynCase(_let("~x", "AA1", f"ISREF({PM}x)")),
    DynCase(_let("~x", "AA1:AA3", "~x*2")),
    DynCase(_let("~x", "AA1:AA3", f"SUM({PM}x)")),
    DynCase(_let("~x", "AA1:AA3", f"INDEX({PM}x,2)")),
    DynCase(_let("~x", "AA1", f"SUM({PM}x:AA3)")),
    DynCase(_let("~x", "{1,2;3,4}", "~x*10")),
    DynCase(_let("~x", f"{SEQ}(3)", f"SUM({PM}x)")),
    DynCase(_let("~x", "1/0", "~x+1")),
    DynCase(_let("~x", "1/0", f"ISERROR({PM}x)")),
    DynCase(_let("~x", "#N/A", "1")),
    DynCase(_let("~x", "AA1:AA3*2", "1")),
    DynCase(_let("~s", '"ab"', f"{PM}s&{PM}s")),
    DynCase(_let("~x", "1", "~y", f"{PM}x+1", "~z", f"{PM}y+1", "~z")),
    DynCase(_let("~x", "AA1:AA3", "~x*2"), legacy=True),
    DynCase(_let("~x", "AA1:AA3", f"SUM({PM}x)"), legacy=True),
    DynCase(_let("~x", "AA1:AA3", "~x"), way={(1, 0): "in the way"}),
    DynCase(_let("~x", "ROW(AA1:AA3)", "~x")),
    DynCase(_let("~x", "AA1:AA3", f"_xlfn.SINGLE({PM}x)")),
    # second set
    DynCase(_let("~x", "AE1:AE6", f"SUM({PM}x*{PM}x)")),
    DynCase(_let("~x", "AB1:AB3", f"UPPER({PM}x)")),
    DynCase(_let("~n", "AE3", f"{SEQ}({PM}n)")),
    DynCase(_let("~x", "rate", f"{PM}x*AE2")),
    DynCase(_let("~x", _at(43), f"IF(TRUE,7,{PM}x)")),
    DynCase(_let("~x", "AE1:AE6", "~y", f"{PM}x*2", f"INDEX({PM}y,6)")),
    DynCase(_let("~x", "AE1:AE6", f"MAX({PM}x)-MIN({PM}x)")),
    # no calculation after the bindings: their last value, or another reading
    DynCase(_let("~x", "2", "~y", f"{PM}x*3")),
    DynCase(_let("~x", "AA1:AA3")),
    DynCase(_let("~x", "1/0")),
    DynCase(_let("~x", "AE2", "~y", f"{PM}x*AE3")),
]

# RANDARRAY's values are random: its anchors are read by formulas that hold whatever it draws,
# counting the elements within the bounds (and whole, with the integer flag).
SHAPE = (
    "ROWS(_xlfn.ANCHORARRAY({a}))",
    "COLUMNS(_xlfn.ANCHORARRAY({a}))",
    "SUMPRODUCT((_xlfn.ANCHORARRAY({a})>=0)*(_xlfn.ANCHORARRAY({a})<1))",
)
RANDARRAY = [
    DynCase(f"{RA}(3,2)", readers=SHAPE),
    DynCase(f"{RA}()", readers=SHAPE),
    DynCase(
        f"{RA}(2,3,5,7)",
        readers=(
            "ROWS(_xlfn.ANCHORARRAY({a}))",
            "COLUMNS(_xlfn.ANCHORARRAY({a}))",
            "SUMPRODUCT((_xlfn.ANCHORARRAY({a})>=5)*(_xlfn.ANCHORARRAY({a})<=7))",
        ),
    ),
    DynCase(
        f"{RA}(4,2,1,6,TRUE)",
        readers=(
            "ROWS(_xlfn.ANCHORARRAY({a}))",
            "SUMPRODUCT((_xlfn.ANCHORARRAY({a})>=1)*(_xlfn.ANCHORARRAY({a})<=6))",
            "SUMPRODUCT(--(INT(_xlfn.ANCHORARRAY({a}))=_xlfn.ANCHORARRAY({a})))",
        ),
    ),
    DynCase(f"{RA}(2,2,5,5)"),
    DynCase(f"{RA}(0)"),
    DynCase(f"{RA}(-1)"),
    DynCase(f"{RA}(2,2,5,1)"),
    DynCase(f"{RA}(2,2,1.5,2.5,TRUE)"),
    DynCase(f'{RA}("a")'),
    DynCase(f"{RA}(#N/A)"),
    DynCase(
        f"{RA}(2.7)", readers=("ROWS(_xlfn.ANCHORARRAY({a}))", "COLUMNS(_xlfn.ANCHORARRAY({a}))")
    ),
    DynCase(f"{RA}(1,1,5,5)", legacy=True),
    DynCase(f"{RA}(2,2)", way={(1, 1): "in the way"}),
    DynCase("RANDARRAY(2)"),
    # second set
    DynCase(
        f"{RA}(1,4,-3,-1,TRUE)",
        readers=(
            "COLUMNS(_xlfn.ANCHORARRAY({a}))",
            "SUMPRODUCT((_xlfn.ANCHORARRAY({a})>=-3)*(_xlfn.ANCHORARRAY({a})<=-1)*(INT(_xlfn.ANCHORARRAY({a}))=_xlfn.ANCHORARRAY({a})))",
        ),
    ),
    DynCase(f"{RA}(2,1,0,0,TRUE)"),
    # counts given as arrays, the bounds leaving one value
    DynCase(f"{RA}({{2,3}},1,5,5)"),
    DynCase(f"{RA}(2,{{1,2}},5,5)"),
]

# Formulas that make Excel refuse the file (error -50 on opening, each alone in a workbook):
# SORT and FILTER without their prefix (UNIQUE, SORTBY and SEQUENCE without theirs open), and
# argument counts the functions do not take. The reshaping functions without their prefix open.
REFUSED = (
    "SORT(AA1:AA8)",
    "FILTER(AE1:AE6,AE1:AE6>2)",
    f"{SBY}(AE1:AE6)",
    f"{SBY}(AE1:AE6,AD1:AD6,1,AE1:AE6)",
    f"{SBY}(AE1:AE6,AD1:AD6,1,AE1:AE6,1,AE1:AE6)",
    f"{FLT}(AE1:AE6)",
    f"{SRT}()",
    f"{UNQ}()",
    f"{SEQ}()",
    # the reshaping functions with too few or too many arguments (capture/refusal_probe.py)
    f"{CC}({T1})",
    f"{CR}({T1})",
    f"{DR}({T1})",
    f"{TK}({T1})",
    f"{EX}({T1})",
    f"{HS}()",
    f"{VS}()",
    f"{TC}()",
    f"{TR}()",
    f"{WC}({{1,2}})",
    f"{WR}({{1,2}})",
    f"{DR}({T1},1,1,1)",
    f"{TK}({T1},1,1,1)",
    f"{EX}({T1},5,5,0,0)",
    f"{TC}({T1},0,0,0)",
    f"{TR}({T1},0,0,0)",
    f"{WC}({{1,2}},1,0,0)",
    f"{WR}({{1,2}},1,0,0)",
    # the matrix functions with no argument or two
    f"{MU}()",
    f"{MU}(2,3)",
    f"{MI}()",
    f"{MI}(AN1:AO2,AN1:AO2)",
    "MDETERM()",
    "MDETERM(AN1:AO2,AN1:AO2)",
    # FREQUENCY, MODE.MULT, TEXTSPLIT and RANDARRAY with argument counts they do not take
    f"{FQ}(CC1:CC13)",
    f"{FQ}(CC1:CC13,CD1:CD3,1)",
    f"{MM}()",
    f'{TS}("a")',
    f'{TS}("a",",",";",TRUE,0,"-",1)',
    f"{RA}(1,1,1,1,TRUE,1)",
    # LET: a name bound twice, names without _xlpm., a number where a name goes
    _let("~x", "1", "~x", "2", "~x"),
    f"{LT}(x,1,x+1)",
    f"{LT}(1,1,1)",
)

# Whole columns as arrays: array-evaluated, where every cell past the data counts. Column Z is
# empty; AA holds 8 numbers, AC a mix with a blank (AC5) and an empty text (AC12). The bare
# whole-column array, last, cannot spill a million rows from its anchor.
WHOLE = [
    DynCase('SUM(IF(AC:AC="",1))'),
    DynCase('MAX(IF(AA:AA<>"",ROW(AA:AA)))'),
    DynCase("_xlfn.TAKE(AC:AC,12)"),
    DynCase(f"ROWS({UNQ}(AA:AA))"),
    DynCase(f"COUNTA({UNQ}(AC:AC))"),
    DynCase(f'ROWS({FLT}(AC:AC,AC:AC<>""))'),
    DynCase(f"ROWS({SRT}(AA:AA))"),
    DynCase(f"INDEX({SRT}(AA:AA),1)"),
    DynCase(f"INDEX({SRT}(AA:AA,,-1),1)"),
    DynCase(f"INDEX({SRT}(AA:AA),1048576)"),
    DynCase('SUM(--(Z:Z=""))'),
    DynCase("MIN(AA:AA*1)"),
    DynCase("MAX(-AA:AA)"),
    DynCase('_xlfn.XMATCH("",AC:AC&"",0,-1)'),
    DynCase('LOOKUP(2,1/(AC:AC<>""),AC:AC)'),
    DynCase('ROWS(AA:AA&"")'),
    DynCase("INDEX(AA:AA*1,1048576)"),
    DynCase("MATCH(0,AA:AA*1,0)"),
    DynCase("SUM(IF(ISBLANK(AC:AC),1))"),
    DynCase("AA:AA*1"),
]

# Cancellation snapping (QUIRKS.md, cancellation_snapping) inside arrays: a subtraction or an
# addition of arrays as the formula's last operation, in a dynamic array and a legacy array
# formula; the same nested, or under a function; SUM and SUMPRODUCT of an array expression, and
# their own additions (CR: 0.1, 0.2, -0.3)
_D = "CO1:CO7-CP1:CP7"
CANCEL = [
    DynCase(_D),
    DynCase("CO1:CO7+CQ1:CQ7"),
    DynCase(f"({_D})*1"),
    DynCase(f"{_D}+0"),
    DynCase("CO1:CO7*1-CP1:CP7"),
    DynCase(f"IF(TRUE,{_D})"),
    DynCase(_let("~x", "CO1:CO7", f"{PM}x-CP1:CP7")),
    DynCase("CO1:CO7-CP1"),
    DynCase("CO1-CP1:CP7"),
    DynCase(_D, cse=(7, 1)),
    DynCase(f"({_D})*1", cse=(7, 1)),
    DynCase(f"SUM({_D})"),
    DynCase(f"SUMPRODUCT({_D})"),
    DynCase("SUM(CR1:CR3)"),
    DynCase("SUM(CR1:CR3*1)"),
    DynCase("SUMPRODUCT(CR1:CR3)"),
    DynCase("SUMPRODUCT(CR1:CR3,CS1:CS3)"),
    DynCase("SUMPRODUCT(CR1:CR3)", legacy=True),
    DynCase("SUM({0.1,0.2,-0.3})"),
    DynCase(f"TRANSPOSE({_D})"),
    DynCase("SUM(CR1:CR3*1)", cse=(1, 1)),
]

# GROUPBY and PIVOTBY read their own table (SUITE_DATA), so the other suites' workbooks keep
# their bytes.
GBY = "_xlfn.GROUPBY"
PBY = "_xlfn.PIVOTBY"
_HS = "_xlfn.HSTACK"
_LAM = "_xlfn.LAMBDA"
# Region: two spellings of East, a blank key; Product, Amount, Qty; mixed keys; values with an
# error, text and a logical; numeric keys; a filter; a year.
GROUP_DATA: dict[str, list[object]] = {
    "DA": ["Region", "East", "West", "east", "North", "West", "East", None, "North"],
    "DB": ["Product", "A", "B", "A", "B", "A", "B", "A", "B"],
    "DC": ["Amount", 10.0, 20.0, 30.0, 40.5, 50.0, 60.0, 70.0, 80.0],
    "DD": ["Qty", 1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 7.0, 8.0],
    "DE": ["Key", 2.0, "b", True, 2.0, "B", False, 1.0, "a"],
    "DF": ["Val", 1.0, "x", 3.0, NA, 5.0, True, 7.0, None],
    "DG": ["N", 1.5, 0.5, 1.5, -1.0, 0.5, 1e10, -1.0, 0.0],
    "DH": ["F", True, False, True, True, False, True, True, False],
    "DJ": ["Year", 2023.0, 2024.0, 2023.0, 2024.0, 2023.0, 2024.0, 2023.0, 2023.0],
    "DK": ["Text", "p", "q", "r", "s", "t", "u", "v", "w"],
}
_R, _P, _V, _Q = "DA2:DA9", "DB2:DB9", "DC2:DC9", "DD2:DD9"
_RH, _PH, _VH = "DA1:DA9", "DB1:DB9", "DC1:DC9"


def _eta(name: str) -> str:
    return f"_xleta.{name}"


_SUM = _eta("SUM")

GROUPBY = [
    DynCase(f"{GBY}({_R},{_V},{_SUM})", readers=READ),
    DynCase(f"{GBY}({_R},{_V},{_SUM},0)"),
    DynCase(f"{GBY}({_RH},{_VH},{_SUM})"),
    DynCase(f"{GBY}({_RH},{_VH},{_SUM},1)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},2)"),
    DynCase(f"{GBY}({_RH},{_VH},{_SUM},3)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,0)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,-1)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,2)"),
    DynCase(f"{GBY}({_RH},{_VH},{_SUM},3,2,-2)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,,-1)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,,2)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,,-2)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,,3)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,,0)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,,,DH2:DH9)"),
    DynCase(f"{GBY}({_R},{_V},{_SUM},,,,DC2:DC9>1000)"),
    DynCase(f"{GBY}(DA2:DB9,{_V},{_SUM})"),
    DynCase(f"{GBY}(DA2:DB9,{_V},{_SUM},,2)"),
    DynCase(f"{GBY}(DA2:DB9,{_V},{_SUM},,-2)"),
    DynCase(f"{GBY}(DA2:DB9,{_V},{_SUM},,1,,,1)"),
    DynCase(f"{GBY}(DA2:DB9,{_V},{_SUM},,0,{{-1,2}})"),
    DynCase(f"{GBY}({_R},DC2:DD9,{_SUM})"),
    DynCase(f"{GBY}(DA1:DA9,DC1:DD9,{_SUM},3)"),
    DynCase(f"{GBY}({_R},{_V},{_eta('AVERAGE')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('COUNT')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('COUNTA')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('MAX')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('MIN')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('PRODUCT')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('STDEV.S')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('STDEV.P')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('VAR.S')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('MEDIAN')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('PERCENTOF')})"),
    DynCase(f"{GBY}({_R},{_V},{_eta('ARRAYTOTEXT')})"),
    DynCase(f"{GBY}({_R},DK2:DK9,{_eta('CONCAT')})"),
    DynCase(f"{GBY}({_R},{_P},{_eta('COUNTA')})"),
    DynCase(f"{GBY}({_R},{_V},{_HS}({_SUM},{_eta('AVERAGE')}))"),
    DynCase(f"{GBY}({_RH},{_VH},{_HS}({_SUM},{_eta('COUNT')}),3)"),
    DynCase(f"{GBY}({_R},{_V},{_LAM}(_xlpm.x,MAX(_xlpm.x)-MIN(_xlpm.x)))"),
    DynCase(f"{GBY}({_R},{_V},{_LAM}(_xlpm.x,_xlpm.y,SUM(_xlpm.x)/SUM(_xlpm.y)))"),
    DynCase(f"{GBY}({_R},{_V},{_LAM}(_xlpm.x,_xlpm.x))"),
    DynCase(f"{GBY}({_R},{_V},{_LAM}(_xlpm.x,ROWS(_xlpm.x)))"),
    DynCase(f"{GBY}(DE2:DE9,{_Q},{_SUM})"),
    DynCase(f"{GBY}({_R},DF2:DF9,{_SUM})"),
    DynCase(f"{GBY}({_R},DF2:DF9,{_eta('COUNT')})"),
    DynCase(f"{GBY}(DG2:DG9,{_Q},{_SUM})"),
    DynCase(f'{GBY}({{"b";"a";"b"}},{{1;2;3}},{_SUM})'),
    DynCase(f"{GBY}({_R},DC2:DC5,{_SUM})"),
    DynCase(f"_xlfn.BYROW(DC2:DD9,{_SUM})"),
    DynCase(f"_xlfn.BYCOL(DC2:DD9,{_eta('MAX')})"),
    DynCase(f"_xlfn.MAP(DC2:DC9,{_eta('SQRT')})"),
    DynCase(f"_xlfn.REDUCE(0,DC2:DC9,{_SUM})"),
    DynCase(f"_xlfn.SCAN(0,DD2:DD9,{_SUM})"),
    DynCase(f"_xlfn.BYROW(DC2:DD9,{_eta('STDEV.S')})"),
    DynCase(f"_xlfn.MAP(DK2:DK9,{_eta('UPPER')})"),
]

_PCT = _eta("PERCENTOF")
PIVOTBY = [
    DynCase(f"{PBY}({_R},{_P},{_V},{_SUM})", readers=READ),
    DynCase(f"{PBY}({_RH},{_PH},{_VH},{_SUM},3)"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_SUM},0)"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_SUM},,0,,0)"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_SUM},,-1,,-1)"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_SUM},,,-1,,-1)"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_SUM},,,2,,2)"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_SUM},,,,,,DH2:DH9)"),
    DynCase(f"{PBY}({_R},DJ2:DJ9,{_V},{_SUM})"),
    DynCase(f"{PBY}({_R},{_HS}({_P},DJ2:DJ9),{_V},{_SUM})"),
    DynCase(f"{PBY}({_R},{_HS}({_P},DJ2:DJ9),{_V},{_SUM},,,,2)"),
    DynCase(f"{PBY}(DA2:DB9,DJ2:DJ9,{_V},{_SUM},,2)"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_PCT})"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_PCT},,,,,,,1)"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_PCT},,,,,,,2)"),
    DynCase(f"{PBY}(DA2:DB9,DJ2:DJ9,{_V},{_PCT},,2,,,,,3)"),
    DynCase(f"{PBY}(DA2:DB9,DJ2:DJ9,{_V},{_PCT},,2,,,,,4)"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_eta('COUNT')})"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_eta('AVERAGE')})"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_eta('ARRAYTOTEXT')})"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_HS}({_SUM},{_eta('COUNT')}))"),
    DynCase(f"{PBY}({_R},{_P},{_V},{_LAM}(_xlpm.x,_xlpm.y,SUM(_xlpm.x)/SUM(_xlpm.y)))"),
    DynCase(f"{PBY}(DE2:DE9,{_P},{_Q},{_SUM})"),
    DynCase(f"{PBY}({_P},DE2:DE9,{_Q},{_SUM})"),
    DynCase(f"{PBY}({_R},{_P},DF2:DF9,{_SUM})"),
    DynCase(f"{PBY}({_R},{_P},DC2:DD9,{_SUM})"),
]

SUITE_DATA: dict[str, dict[str, list[object]]] = {"groupby": GROUP_DATA, "pivotby": GROUP_DATA}
"""Data only a suite's own workbook holds, by column letter, as ``DATA``."""

SUITES: dict[str, list[DynCase]] = {
    "sequence": SEQUENCE,
    "mmult": MMULT,
    "unique": UNIQUE,
    "sort": SORT,
    "sortby": SORTBY,
    "filter": FILTER,
    "choose": CHOOSE,
    "droptake": DROPTAKE,
    "stack": STACK,
    "tocol": TOCOL,
    "wrap": WRAP,
    "index": INDEX,
    "matrix": MATRIX,
    "frequency": FREQUENCY_MODE,
    "textsplit": TEXTSPLIT,
    "randarray": RANDARRAY,
    "let": LET,
    "whole_columns": WHOLE,
    "cancel": CANCEL,
    "groupby": GROUPBY,
    "pivotby": PIVOTBY,
}


def _letter(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def anchor_of(i: int) -> tuple[int, int]:
    """The anchor of case ``i``: (row, column), 1-based."""
    return 1 + i * BLOCK, 2


NAMES: dict[str, dict[str, str]] = {"let": {"x": "100", "rate": "0.5"}}
"""Defined names of a suite's workbook, by name, with what they refer to (file form)."""


def layout(suite: str) -> list[tuple[str, str, str]]:
    """(kind, cell, text) for a suite: data and way constants as reprs, formulas in file form.

    A defined name is ``("name", name, text)``.
    """
    out: list[tuple[str, str, str]] = [
        ("name", name, text) for name, text in NAMES.get(suite, {}).items()
    ]
    for letters, values in (DATA | SUITE_DATA.get(suite, {})).items():
        for r, v in enumerate(values, 1):
            if v is None:
                continue
            where = f"{letters}{r}"
            if isinstance(v, str) and v.startswith("="):
                out.append(("legacy", where, v[1:]))
            else:
                out.append(("data", where, repr(v)))
    for i, case in enumerate(SUITES[suite]):
        row, col = anchor_of(i)
        anchor = f"{_letter(col)}{row}"
        for (dr, dc), v in case.way.items():
            out.append(("way", f"{_letter(col + dc)}{row + dr}", repr(v)))
        if case.cse is not None:
            last = f"{_letter(col + case.cse[1] - 1)}{row + case.cse[0] - 1}"
            out.append(("cse", f"{anchor}:{last}", case.formula))
        else:
            out.append(("legacy" if case.legacy else "dynamic", anchor, case.formula))
        for j, text in enumerate(case.readers):
            out.append(("reader", f"N{row + j}", text.replace("{a}", anchor)))
    return out


__all__ = [
    "BLOCK",
    "DATA",
    "NAMES",
    "REFUSED",
    "SUITES",
    "SUITE_DATA",
    "DynCase",
    "anchor_of",
    "layout",
]
