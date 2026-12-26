"""The engine against results captured from Excel (``tests/captures``, ``CAPTURING.md``).

Each suite becomes one engine sheet laid out as Excel's workbook was: case k's formula in
A{k}, its inputs from B{k} on, and the suite's fixed cells. The engine recalculates everything;
each formula cell must equal what Excel saved, kind and value, bit for bit. A row calling a
function the engine does not implement yet is counted as not evaluated, never skipped
silently; known deviations need a reason.
"""

from __future__ import annotations

import dataclasses
import datetime as dt
import functools
import math
import platform
import re
import struct
import sys
from pathlib import Path

import pytest
import xlformat
from xlformat import RegionalSettings

from tests.capture_report import REPORT
from tests.captures import Formula, Row, Suite, _expected, load
from xlrecalc._engine import Engine
from xlrecalc._formula._template import cell_axes
from xlrecalc._functions import SPECS
from xlrecalc._numtext import DBL_MIN
from xlrecalc._platform import PlatformName
from xlrecalc._quirks import Quirks
from xlrecalc._values import Value

# (suite, case) -> reason.
_IPMT_TAIL = (
    "IPMT at a fractional period or late in a long term: Excel's balance computation is not "
    "reproduced in the last bits (13 to 109 units in the last place); other rows within 4"
)
# IRR and RATE: Excel's Newton iterates rest on its own NPV, whose last bits are not reproduced (see
# NPV's tolerance), so where its iteration stops differs. Methods compared with the capture, each in
# at most five variants of its parameters: Newton on the rate, on 1 + rate and on 1 / (1 + rate),
# analytic and numerical derivatives, stopping on the step (absolute, relative, returning either
# iterate) or on the NPV, 20 to 100 iterations, damping.
# Kept: Newton on 1 + rate, halving instead of stepping to 1 + rate <= 0, a step below 1E-7.
_ITER_NEAR_ZERO = (
    "IRR where the rate is 0: Excel's last iterate is within 1E-15 of 0 (-6.7E-16, 1.1E-14) "
    "or exactly 0, where a relative tolerance cannot apply"
)
_ITER_OUTCOME = (
    "IRR, RATE: from this guess Excel's iteration reaches a different result (another root, a "
    "rate where this iteration gives #NUM!, or the reverse; a double root left near 1E-7)"
)
_RATE_SAFEGUARD = (
    "RATE: Excel gives #NUM! after a step that multiplies the equation's value by 22,620, which "
    "the growth bound fitted to the other rows (45,000) allows; Excel's safeguard is not known"
)
_RATE_LAST_DIGITS = (
    "RATE: Excel stops at a step below 1E-7 on an iterate a little short of the root; its last "
    "digits differ from this iteration's by about 1.07E-9 relative, just past the tolerance"
)
_XIRR_ROOTS = (
    "XIRR: flows with roots 0 and 0.5, where Excel bisects 0.5 and the change met here at the "
    "scan point 0 gives #NUM! or another bracket"
)
_XIRR_NEGATIVE = "XIRR: the negative bracket Excel bisects for this root is not known"
_XIRR_NEGATIVE_POWER = (
    "XIRR: the negative bracket Excel bisects for this root is not known, and a sign read here, at "
    "the root -0.5 on the scan point -0.5, rests on powers at a rounding midpoint"
)
_XIRR_POWER = (
    "XIRR: a sign the bisection reads rests on a power within 0.05 units in the last place of a "
    "rounding midpoint, which another platform's pow may round the other way"
)
_XIRR_HALVING = (
    "XIRR: Excel returns the guess halved down to the width tolerance (0.02/2^22, 0.1/2^25), "
    "not a root, for flows with roots 0.13 and 23; #NUM! here"
)
_KINDS_SEARCH = (
    "a sorted search bisects only the cells of the key's kind; Excel's search is moved by every "
    "position, blank cells included, and gives #N/A for a descending search through ascending cells"
)
_ITER_NEAR_ZERO_CASES = (77, 82, 84)
_ITER_OUTCOME_CASES = (
    5,
    16,
    18,
    34,
    37,
    41,
    42,
    44,
    45,
    48,
    49,
    51,
    63,
    64,
    65,
    66,
    67,
    68,
    70,
    71,
    72,
    73,
    74,
    128,
    186,
    192,
    200,
)
_YIELD_ZERO_COUPON = (
    "YIELD of a zero-coupon bond over 20 periods: Excel's iteration stops 1.3E-9 (relative) "
    "from this one, just beyond the relative tolerance"
)
_FEB29_MATURITY = (
    "a bond maturing on February 29: Excel's COUPDAYS in basis 1 counts 366 days for the "
    "period from February 28 of the year before, where the other captured periods follow "
    "EDATE from the previous coupon date"
)
_PRICE_EXTREME = (
    "PRICE at a yield of 1000%: 64 units in the last place from Excel, beyond its tolerance"
)
_LINEST_CANCEL = (
    "LINEST near cancellation (an intercept of -0.02 from means of 7.05 and 3.5, 512 units in the "
    "last place; R squared of values near 1E9, 25,087 units): Excel's regression differs past "
    "the tolerance (plain and compensated means, two intercept and sum-of-squares forms tried)"
)
_NORMAL_TAIL = (
    "the normal distribution's lower tail (z of -2.3 and below): 5 to 80 units in the last "
    "place from Excel, which is closer to the true value there than math.erfc and not Cody's "
    "algorithm either"
)
_LIBM_CANCELLATION = (
    "a difference that cancels a value from the platform's erfc, exp, log1p or expm1 (GAUSS near "
    "0, IPMT due in advance): it matches Excel on the reference platform (REFERENCE_PLATFORM), "
    "and on another a last-bit difference before the cancellation shows in the result"
)
_COMPLEX_TEXT_BOUNDARY = (
    "a complex part computed through sin, cos, exp, log, sinh, cosh or atan2 within one unit in "
    "the last place of a midpoint between 15-digit decimals, or an imaginary part of exactly 1 "
    "(written i): it matches Excel on the reference platform (REFERENCE_PLATFORM), and another "
    "platform's last bit can round the text the other way (tests/test_complex_boundary.py)"
)
_VDB_FRACTIONAL = (
    "VDB from a fractional start or late in a schedule: Excel's rule is reproduced, its last "
    "bits are not (5 to 1,131 units in the last place); the book value carried period by period "
    "rounds differently, and a straight-line amount computed once or a closed-form book value "
    "fit no more rows"
)
_VDB_ROUNDING = (
    "VDB over the last period of a long schedule: the book value carried over nine periods "
    "rounds differently from Excel's (7 to 48 units in the last place); a closed form fits "
    "one row and a difference of cumulative values another"
)
_VDB_EDGES = (
    "VDB: Excel gives #DIV/0! for start = end = life at a rate of 1 per period, and "
    "cost - salvage (a negative value) when salvage exceeds cost; not reproduced"
)
_RANDOM = (
    "a random result: RANDBETWEEN(1.5,2.5) is 2 or 3, two random draws compared, and RANDARRAY's"
    " draws with bounds that leave a range"
)
_REGEX_REPORTED = (
    "a PCRE2 construct with no faithful rewriting in Python's re (\\K, a look-behind of varying "
    "length, branch reset, recursion, \\p{...}, \\X): the cell is reported, not computed"
)
_GROUPBY_EMPTY = (
    "GROUPBY or PIVOTBY with its fields or values empty: Excel leaves that part out (an empty "
    "row_fields gives the values' total first); the capture shows only the first cell, so the "
    "cell is reported, not computed"
)
_INFO_DIRECTORY = (
    'INFO("directory") is the machine\'s current folder, which nothing in the workbook gives: the '
    "cell is reported, not computed (an override of INFO supplies it)"
)
_REGEX_LIMIT = (
    "a regular-expression search whose estimated worst case passes Excel's match limit "
    "(1,000,000 steps) is not run in re: the cell is reported, not computed. The estimate is not "
    "PCRE2's step count: Excel gives #VALUE! on most of these rows, and answers some (PCRE2's own "
    "optimizations, such as its check for a required character, leave it fewer steps)"
)
_REGEX_LIMIT_CASES = (4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 16, 17, 18, 19, 20, 21, 22, 23, 26,
                      27, 28, 29, 30, 31, 32, 34, 35, 40, 41, 42, 44, 45, 46, 69, 70, 71, 72, 73,
                      75, 76, 79, 80, 82, 83, 84, 85, 86, 87, 88)  # fmt: skip
_CELL_STYLES = (
    "CELL's formatting kinds (width, prefix, protect, format, color, parentheses) read the cell's "
    "style, which a capture laid out as an engine sheet has none of: the cell is reported"
)
_LAMBDA_ERROR_TYPE = (
    "ERROR.TYPE of a LAMBDA left uncalled: Excel gives #N/A, as for a value that is not an error, "
    "where the package gives #VALUE!"
)
_REGRESSION_TIE = (
    "LINEST over a column that is exactly the sum of two others, with the constant: the remaining "
    "norms tie, and rounding in Excel's own QR steps decides which column it drops, where the "
    "package's steps drop another (r2, F and the sums of squares agree); TREND of that fit at new "
    "x values, where the sum does not hold, follows the dropped column"
)
_REGRESSION_LAST_BITS = (
    "LINEST's F and ssresid of a five-column fit with the constant: 5.5E-14 relative from Excel's, "
    "past the tolerance; the last bits of Excel's QR steps are not reproduced"
)
_ILL_CONDITIONED = (
    "LINEST over an ill-conditioned fit (a date serial beside the constant): Excel's coefficients "
    "are within 6.2E-14 of the exact solution (tools/exact_regression.py) and the package's within "
    "3.7E-14; one coefficient "
    "is 9.9E-14 from Excel's, past the tolerance, and is the same on both sides with the date "
    "moved to 1E6 or 1E8 and with the columns permuted"
)
_REGRESSION_TIE_CASES = (
    *(221, 222, 223, 225, 226, 227),  # sum, with the constant
    *(863, 864),  # TREND of the sum fit at new x values
)
_LOGEST_NOISE = (
    "LOGEST of a nearly exact fit (ssresid near 4E-14): its residuals are rounding noise, and "
    "Excel's standard errors, sey, F and ssresid differ from the package's past the tolerance; "
    "neither centering x or y alone, nor no centering, nor the column of ones first brings them "
    "closer"
)
_WEEKNUM_ODD_TYPE = (
    "WEEKNUM with a type its documentation lacks: Excel's result can change between runs and "
    "even within one calculation, #NUM! or a week number; the package gives #NUM!"
)
_DATEDIF_MARCH = (
    "DATEDIF from December 31, 1900 to March 1, 2000 in YD is 61 where every neighbor gives 60"
)
_WEEKNUM_ODD_CASES = (
    474,
    476,
    497,
    499,
    520,
    522,
    543,
    545,
    566,
    568,
    589,
    591,
    612,
    614,
    635,
    637,
    658,
    660,
    681,
    683,
    704,
    706,
    727,
    729,
    750,
    752,
    773,
    775,
    796,
    798,
    819,
    821,
    842,
    844,
    865,
    867,
    888,
    890,
    911,
    913,
    934,
    936,
    957,
    959,
    980,
    982,
    1003,
    1005,
    1026,
    1028,
    1049,
    1051,
    1072,
    1074,
    1095,
    1097,
    1118,
    1120,
    1141,
    1143,
    1164,
    1166,
    1187,
    1189,
    1210,
    1212,
    1233,
    1235,
    1256,
    1258,
    1279,
    1281,
    1302,
    1304,
    1325,
    1327,
    1348,
    1350,
    1371,
    1373,
)
_VARIANCE_NOISE = (
    "DVAR and DSTDEV: past the declared 4 units in the last place, for a sum of squares no tried "
    "form reproduces (seven forms; each misses other rows by more)"
)
_MOMENT_NOISE = (
    "GEOMEAN near 1E150, KURT on three rows and FORECAST on two are past the declared 4 units in "
    "the last place, for sums no tried order reproduces"
)
_CUMULATIVE_NOISE = (
    "CUMIPMT and CUMPRINC past a tolerance of 8: Excel's result carries noise at tiny rates and in "
    "tiny principals, from a form neither a sum of periods nor a difference of balances reproduces"
)
_TBILLEQ_NOISE = "TBILLEQ past a tolerance of 4, on one row over half a year"
_CUMULATIVE_CASES = (
    301,
    302,
    304,
    305,
    316,
    317,
    319,
    320,
    367,
    368,
    370,
    371,
    382,
    383,
    386,
    499,
    500,
    502,
    503,
    514,
    515,
    517,
    518,
    1486,
    1489,
    1490,
    1492,
    1493,
    1504,
    1505,
    1507,
    1508,
    1519,
    1522,
    1523,
    1525,
    1526,
    1534,
    1535,
    1537,
    1538,
    1540,
    1541,
    1552,
    1555,
    1556,
    1558,
    1559,
    1570,
    1571,
    1573,
    1574,
    1684,
    1687,
    1688,
    1690,
    1691,
    1702,
    1703,
    1705,
    1706,
    3004,
    3007,
    3010,
    3011,
    3019,
    3022,
    3023,
    3025,
    4195,
    4198,
    4199,
    4207,
    4210,
    4211,
    4213,
    4786,
    4789,
    4792,
    4793,
    4801,
    4804,
    4805,
    4807,
)
_EMPTY_ODD = "VDB with an empty factor is #DIV/0! in Excel, where it is 0 here"
_DISCRETE_TERMS = (
    "BINOM.DIST, BINOM.DIST.RANGE, NEGBINOM.DIST, POISSON.DIST and POISSON past 8 units in the "
    "last place: Excel's terms are none of the exact count of ways times the powers, lgamma or "
    "Catherine Loader's saddle-point algorithm, most at 1,000 trials and more (capture "
    "distributions_family)"
)
_DISTRIBUTION_LIBRARY = (
    "GAMMA, GAMMALN, ERF, ERFC, WEIBULL.DIST and LOGNORM.DIST past 4 units in the last place, "
    "their other forms too: Excel's exp, pow, erf and gamma are not the platform's (capture "
    "distributions_family)"
)
_BINOM_INV_TIE = (
    "BINOM.INV and CRITBINOM where alpha equals the probability of no success: Excel gives 1 with "
    "1, 2 or 4 trials and 0 with 3 (ties_tiny), where the documented rule gives 0; at a tie past 0 "
    "it follows the rule. No computation of the cumulative probability tried fits every tie"
)
_DISCRETE_CASES = (
    57,
    58,
    59,
    60,
    65,
    66,
    80,
    94,
    127,
    128,
    129,
    130,
    135,
    136,
    150,
    164,
    197,
    198,
    199,
    200,
    205,
    206,
    220,
    234,
    267,
    268,
    269,
    270,
    275,
    276,
    290,
    304,
    337,
    338,
    339,
    340,
    345,
    346,
    477,
    478,
    479,
    480,
    485,
    486,
    539,
    540,
    549,
    550,
    552,
    555,
    556,
    557,
    562,
    567,
    568,
    569,
    574,
    576,
    579,
    580,
    581,
    586,
    588,
    592,
    593,
    647,
    648,
    649,
    650,
    651,
    652,
    653,
    654,
    693,
    694,
    695,
    696,
    698,
    700,
    701,
    705,
    706,
    708,
    709,
    710,
    711,
    713,
    715,
    716,
    720,
    721,
    921,
    922,
    935,
    936,
    991,
    992,
    1005,
    1006,
    1061,
    1062,
    1075,
    1076,
    1131,
    1145,
    1294,
    1306,
    1307,
    1318,
    1319,
    1327,
    1330,
    1331,
    1339,
    1341,
    1346,
    1347,
    1370,
    1371,
    1385,
    1387,
)
_LIBRARY_CASES = (
    2214,
    2216,
    2217,
    2272,
    2273,
    2303,
    2328,
    2329,
    2343,
    2351,
    2353,
    2361,
    2496,
    2502,
    2504,
    2505,
    2526,
    2528,
    2552,
    2561,
    2585,
    2591,
    2599,
    2607,
    2609,
    2615,
    2623,
    2631,
    2688,
    2861,
    2863,
    2913,
    2961,
    2962,
    2963,
    2974,
    3022,
    3023,
    3024,
    3153,
    3154,
    3207,
    3208,
    3271,
    3275,
    3276,
    3278,
    3652,
)
_TINY_PRINCIPAL = "CUMPRINC of the first periods of a very long loan: Excel gives 1E-42, 0 here"
_MULTINOMIAL = (
    "Excel's result carries noise from its logarithm of the gamma function (279.99999999999966)"
)
_SEARCH_TINY_P = (
    "an inverse at a probability of 1E-300: Excel's search stops short of the root or gives "
    "#NUM!, where the result here is the root to the last bit, or 0 where it underflows "
    "(capture continuous_family)"
)
_SEARCH_HUGE_DF = (
    "T.INV, T.INV.2T, CHISQ.INV and CHISQ.INV.RT at 1E10 degrees of freedom: Excel's search "
    "stops about 2E-7 from the root, or gives #NUM! (capture continuous_family)"
)
_SEARCH_1E6 = (
    "T.INV, T.INV.2T and CONFIDENCE.T at 1E6 degrees of freedom: Excel's search stops 1E-12 to "
    "3E-9 from the root, which the result here matches to 1E-15 (capture continuous_family)"
)
_T_HALF = (
    "the t distribution at 1E-10 is exactly 0.5 in Excel, 1 for two tails, where it is 0.5 and "
    "the density times 1E-10 here (capture continuous_family)"
)
_T_CENTER = (
    "T.INV.2T near 1 at one degree of freedom is 6E-12 to 3E-5 from tan(pi (1 - p) / 2) in "
    "Excel, and equal to it here (capture continuous_family)"
)
_CHISQ_ONE_DF = (
    "CHISQ.INV.RT and CHIINV at one degree of freedom: Excel inverts the left tail at 1 - p, as "
    "here, but its p is a unit of 1.1E-16 from 1 - (1 - p) on some rows, which shows where p is "
    "small (capture continuous_family)"
)
_EXTREME_NUM = (
    "Excel gives #NUM! at an extreme shape or value where the result exists: 0, a quantile that "
    "underflows to 0, 1 to the last bit, or 2.5E-154 for F.DIST(1E-307,1,1E5,TRUE) (capture "
    "continuous_family)"
)
_EXTREME_SEARCH = (
    "an inverse at an extreme shape: Excel's search stops short of the root (0.999999 for 1, 0.5 "
    "for 1, 2.7E-4 off), which the result here reaches (capture continuous_family)"
)
_BOTH_HUGE = (
    "BETA.DIST with both shapes 1E300 is #NUM! here, where the continued fraction does not "
    "converge within its terms; Excel gives 0.5 (capture continuous_family)"
)
_CONTINUOUS = {
    _SEARCH_TINY_P: (655, 656, 658, 660, 1558, 1681, 1682, 1684, 2548, 2549, 2551, 2554, 2719,
                     2722, 2723, 3377, 3378, 3503, 3504),
    _SEARCH_HUGE_DF: (1621, 1630, 1639, 1693, 1702, 1711, 3387, 3396, 3405, 3414, 3432, 3441,
                      3450, 3459, 3513, 3522, 3531, 3540, 3549, 3558, 3612, 5003),
    _SEARCH_1E6: (3386, 3395, 3404, 3413, 3431, 3440, 3449, 3512, 3521, 3530, 3539, 3548, 3557,
                  3611, 4454, 4459, 4469, 4474, 4933),
    _T_HALF: (2914, 2916, 2918, 2920, 2922, 2924, 2926, 3103, 3104, 3105, 3106, 3107, 3108, 3109,
              3202, 3203, 3204, 3205, 3206, 3207, 3208),
    _T_CENTER: (3579, 3580, 4925, 4928),
    _CHISQ_ONE_DF: (4886, 4887, 4892, 4893, 4898, 4899, 4901, 4902, 4911, 4915, 4919, 4921),
    _EXTREME_NUM: (4980, 4982, 4984, 4985, 4990, 4992, 4994, 5000),
    _EXTREME_SEARCH: (4978, 4979, 4981, 4997),
    _BOTH_HUGE: (4966,),
}  # fmt: skip
_SHARP_S_FIRST = (
    "the Mac's order of a text beginning with ß or a ligature against one with its letters "
    "spelled out: equal letters, but a difference after them is decided another way than "
    "inside a word"
)
_EQUAL_AND_APART = "the Mac's = takes ẛ as ṡ, and its SORT places it apart, after ș"
_IOTA_BELOW = "the Mac's = takes the iota below, alone, as an iota"
_GREEK_ACCENT_PAIR = "one pair of Greek words the Mac orders against its own order of their letters"
_UNCOMPOSED_MARKS = (
    "an accent Unicode does not compose with its letter (x and an acute) or a second one typed out "
    "of order: its place among the letter's other accents, or the pair Windows takes as equal"
)
_SPELLED_SIGNS = (
    "the Mac's order of a sign it takes as others in a row (three quarters as 3, a slash and 4), "
    "beside the first of them"
)
_RETURN_IN_A_FILE = (
    "a carriage return in the input, which a file's XML gives Excel as a line feed: the row "
    "computed here keeps it"
)
_LONG_SECONDS = "seconds past 99, which NUMBERVALUE reads once it has dropped the comma"
_POINTED_SECONDS = (
    "a fraction of a second after a point where the point is the region's date separator, which "
    "Excel reads after a date; or seconds past 99, which NUMBERVALUE reads once the point is gone"
)
_HALF_CHARACTER = (
    "a character outside the first plane cut in two at the longest text: LEN does not count its "
    "half, and the file writes it as an escape"
)
_NUMBER_TIME = (
    "a time NUMBERVALUE reads once the spaces are gone, 14:30 and 5/3/2026 run together, or once "
    "the point or comma is, seconds past 99"
)
_POINT_THEN_DATE = (
    "a point after the half of the day and a date after it (2 PM. 3/5/2026), of which Excel makes "
    "a number of no rule known where the point is the decimal separator"
)
KNOWN_DEVIATIONS: dict[tuple[str, int], str] = {
    **{("hour_marks", 101 * k + case): _POINT_THEN_DATE for k in range(4) for case in (72, 73)},
    **{("long_texts", case): _HALF_CHARACTER for case in (12, 30, 108, 112, 198, 202)},
    ("spanish_text", 584): _NUMBER_TIME,
    ("spanish_text", 597): _NUMBER_TIME,
    ("mexican_text", 584): _NUMBER_TIME,
    ("mexican_text", 596): _NUMBER_TIME,
    ("final_sigma", 95): _RETURN_IN_A_FILE,
    ("text_forms", 205): _LONG_SECONDS,
    **{("german_text", case): _POINTED_SECONDS for case in (66, 207, 348, 489, 632)},
    **{("collate_texts", case): _UNCOMPOSED_MARKS for case in (1758, 3977, 3978)},
    **{
        ("math_integers", case): _MULTINOMIAL
        for case in (3783, 3785, 3787, 3789, 3791, 3793, 3795, 3797, 3803, 3805, 3807, 3809)
    },
    **{
        ("regex_family", case): _REGEX_REPORTED
        for case in (51, 52, 65, 66, 77, 78, 79, 80, 89, 90, 91, 92, 93, 94)
    },
    **{("regex_limit", case): _REGEX_LIMIT for case in _REGEX_LIMIT_CASES},
    **{("linest_multi", case): _REGRESSION_TIE for case in _REGRESSION_TIE_CASES},
    **{("linest_multi", case): _LOGEST_NOISE for case in (742, 743, 744, 745, 747, 750, 755)},
    **{("linest_multi", case): _REGRESSION_LAST_BITS for case in (139, 146)},
    ("linest_ill", 11): _ILL_CONDITIONED,
    **{("error_text", case): _LAMBDA_ERROR_TYPE for case in (226, 228)},
    **{("linest_shift", case): _ILL_CONDITIONED for case in (11, 32, 56)},
    **{("dates_family", case): _WEEKNUM_ODD_TYPE for case in _WEEKNUM_ODD_CASES},
    ("dates_family", 2004): _DATEDIF_MARCH,
    **{("cum_large", case): _TINY_PRINCIPAL for case in (8, 18)},
    ("empty_args", 463): _MULTINOMIAL,
    **{("info_types", case): _INFO_DIRECTORY for case in (1, 23)},
    **{("empty_args", case): _GROUPBY_EMPTY for case in (1685, 1686, 1690, 1691, 1692)},
    ("empty_args", 124): _CUMULATIVE_NOISE,
    **{("empty_args", case): _EMPTY_ODD for case in (793, 794)},
    **{("finance_family", case): _CUMULATIVE_NOISE for case in _CUMULATIVE_CASES},
    **{("distributions_family", case): _DISCRETE_TERMS for case in _DISCRETE_CASES},
    **{("distributions_family", case): _DISTRIBUTION_LIBRARY for case in _LIBRARY_CASES},
    ("distributions_family", 3364): _BINOM_INV_TIE,
    ("ties_tiny", 1): _BINOM_INV_TIE,
    ("ties_tiny", 2): _BINOM_INV_TIE,
    ("ties_tiny", 3): _BINOM_INV_TIE,
    ("ties_tiny", 4): _BINOM_INV_TIE,
    ("ties_tiny", 13): _BINOM_INV_TIE,
    ("ties_tiny", 14): _BINOM_INV_TIE,
    ("ties_tiny", 21): _BINOM_INV_TIE,
    ("ties_tiny", 22): _BINOM_INV_TIE,
    ("ties_tiny", 23): _BINOM_INV_TIE,
    ("ties_tiny", 24): _BINOM_INV_TIE,
    ("ties_tiny", 27): _BINOM_INV_TIE,
    ("ties_tiny", 28): _BINOM_INV_TIE,
    ("ties_tiny", 29): _BINOM_INV_TIE,
    ("ties_tiny", 30): _BINOM_INV_TIE,
    ("ties_tiny", 32): _BINOM_INV_TIE,
    **{
        ("continuous_family", case): reason
        for reason, cases in _CONTINUOUS.items()
        for case in cases
    },
    ("finance_family", 10952): _TBILLEQ_NOISE,
    **{
        ("finance", case): _VDB_FRACTIONAL
        for case in (
            932,
            933,
            934,
            935,
            936,
            937,
            938,
            939,
            941,
            942,
            943,
            944,
            945,
            946,
            947,
            948,
            949,
            950,
            951,
            952,
            953,
            954,
            955,
            956,
            957,
            958,
            959,
            960,
            961,
            962,
            963,
            964,
            965,
            966,
            967,
            968,
            969,
            970,
            971,
            972,
            973,
            989,
            990,
            1046,
            1047,
            1049,
            1050,
            1052,
            1053,
            1103,
            1104,
            1106,
            1107,
            1109,
            1110,
            1124,
            1148,
            1153,
            1158,
            1162,
            1163,
            1172,
            1173,
            1177,
            1178,
            1182,
            1183,
            1184,
            1202,
            1216,
            1240,
            1241,
            1245,
            1246,
            1247,
        )
    },
    **{("statistics_family", case): _MOMENT_NOISE for case in (65, 66, 118, 141, 414, 582)},
    ("unions", 35): _MOMENT_NOISE,
    ("statistics_family", 4432): _MULTINOMIAL,
    ("statistics_family", 1011): _LIBM_CANCELLATION,
    **{("empty_args", case): _LIBM_CANCELLATION for case in (346, 350)},
    **{
        ("complex_family", case): _COMPLEX_TEXT_BOUNDARY
        for case in (
            411,
            412,
            413,
            414,
            416,
            421,
            424,
            426,
            427,
            429,
            434,
            454,
            455,
            458,
            467,
            476,
            480,
            481,
            516,
            527,
            538,
            539,
            541,
            552,
            553,
            566,
            567,
            582,
            592,
            593,
            596,
            606,
            607,
            611,
            890,
            895,
            897,
            898,
            900,
            902,
            904,
            905,
            907,
            909,
            911,
            919,
            925,
            930,
            960,
            965,
            1058,
            1069,
            1086,
            1095,
            1097,
            1101,
            1103,
            1105,
            1114,
            1127,
            1130,
            1147,
            1154,
            1207,
            1210,
            1211,
            1217,
        )
    },
    **{
        ("database_family", case): _VARIANCE_NOISE
        for case in (
            203,
            209,
        )
    },
    **{("finance", case): _IPMT_TAIL for case in (359, 367, 368, 371, 373, 397)},
    **{("iterative", case): _ITER_NEAR_ZERO for case in _ITER_NEAR_ZERO_CASES},
    **{("iterative", case): _ITER_OUTCOME for case in _ITER_OUTCOME_CASES},
    ("iterative", 184): _XIRR_NEGATIVE,
    **{("union_spills", case): _CELL_STYLES for case in range(118, 124)},
    **{
        ("lookup_kinds", case): _KINDS_SEARCH
        for case in (15, 16, 17, 32, 33, 83, 89, 90, 91, 92, 93, 94, 95, 96, 97, 98, 99, 100, 104)
    },
    **{("lookup_kinds", case): _KINDS_SEARCH for case in (105, 106)},
    **{("iteration", case): _XIRR_ROOTS for case in range(647, 661)},
    **{("xirr_method", case): _XIRR_NEGATIVE for case in (198, 199, 201, 202)},
    **{("xirr_method", case): _XIRR_ROOTS for case in range(269, 273)},
    **{("xirr_method", case): _XIRR_HALVING for case in (275, 276)},
    **{("xirr_method", case): _XIRR_POWER for case in (263, 267)},
    ("iteration", 835): _XIRR_POWER,
    **{("xirr_nan", case): _XIRR_NEGATIVE for case in (13, 15, 16, *range(18, 21), 23, 24)},
    **{("xirr_nan", case): _XIRR_NEGATIVE_POWER for case in (8, 10, 22)},
    ("xirr_sign_rules", 13): _XIRR_NEGATIVE,
    ("rate_method", 77): _RATE_SAFEGUARD,
    **{("rate_method", case): _RATE_LAST_DIGITS for case in (5, 22)},
    ("bonds", 2299): _YIELD_ZERO_COUPON,
    **{("bonds", case): _FEB29_MATURITY for case in (1999, 2004, 2006, 2007)},
    ("bonds", 2295): _PRICE_EXTREME,
    **{("statistics", case): _LINEST_CANCEL for case in (489, 499, 519, 539, 551)},
    **{("finance", case): _VDB_ROUNDING for case in (785, 786, 787)},
    **{("finance", case): _VDB_EDGES for case in (903, 920)},
    **{("misc", case): _RANDOM for case in (183, 188)},
    **{("empty_args", case): _RANDOM for case in (1198, 1201, 1202, 1203)},
    **{
        ("statistics", case): _NORMAL_TAIL
        for case in (609, 610, 612, 613, 615, 616, 660, 661, 675, 676, 770)
    },
}
# A listed deviation that matches Excel fails the test, so a stale entry cannot survive, with three
# exceptions. A random result can match by chance. A row listed because the platform's math
# library (exp, log1p, expm1, pow, erfc, lgamma) differs from Excel's in the last bits may match on
# another platform's library: it must still differ on the reference platform, and elsewhere it
# counts as listed whether or not it matches, so the published counts are the same on every
# platform. And the reverse: a row that matches on the reference platform, but differs on another
# whose library differs in the bits a cancellation exposes, must match there and counts as listed
# everywhere.
_WINDOWS_MATH_LIBRARY = (
    "Excel for Windows' math library rounds the last bit otherwise than Excel for Mac's, which the "
    "package's results follow on the reference platform: IMCOSH's 15th digit, a value within one "
    "unit in the last place of a rounding midpoint (capture windows/complex_family)"
)
# Rows where Excel for Windows' own last bits put its value past the package's (capture
# windows/<suite>), listed under "windows" only, in place of the Mac's reason for them.
WINDOWS_DEVIATIONS: dict[tuple[str, int], str] = {
    ("complex_family", 582): _WINDOWS_MATH_LIBRARY,
    **{
        ("collate_texts", case): _UNCOMPOSED_MARKS
        for case in (3656, 3658, 3659, 3752, 3753, 3754, 3755)
    },
}
MAC_DEVIATIONS: dict[tuple[str, int], str] = {
    **{("collate_signs", case): _SPELLED_SIGNS for case in (1156, 3019, 3060, 6770, 6888)},
    **{("collate_latin", case): _EQUAL_AND_APART for case in range(496, 505)},
    ("collate_pairs", 2618): _SHARP_S_FIRST,
    ("collate_texts", 1406): _GREEK_ACCENT_PAIR,
    **{("collate_texts", case): _GREEK_ACCENT_PAIR for case in range(3990, 3994)},
    ("case_equal", 11): _IOTA_BELOW,
    **{
        ("fold_functions", case): _SHARP_S_FIRST
        for case in (
            *(1200, 1202, 1208, 1213, 1216, 1222, 1227, 1229, 1237, 1249, 1260, 1269, 1271, 1272),
            *(1371, 1372, 1373),
        )
    },
}
"""Rows that differ on the Mac only: Windows' must match."""

EXEMPT = frozenset({_RANDOM, _WEEKNUM_ODD_TYPE})
MATH_LIBRARY = frozenset(
    {_IPMT_TAIL, _ITER_NEAR_ZERO, _ITER_OUTCOME, _XIRR_NEGATIVE_POWER, _YIELD_ZERO_COUPON,
     _PRICE_EXTREME, _NORMAL_TAIL, _DISCRETE_TERMS, _DISTRIBUTION_LIBRARY, _WINDOWS_MATH_LIBRARY}
)  # fmt: skip
OTHER_PLATFORMS = frozenset({_LIBM_CANCELLATION, _COMPLEX_TEXT_BOUNDARY, _XIRR_POWER})


# Where the strict rules above for math-library rows hold. The last bits come with the operating
# system's math library (its major and minor version: lgamma differs between macOS 26.5 and 26.7),
# the machine's architecture, and Python's minor version (its math module; sums of doubles do not
# depend on it, since the package adds them with plain_sum: tests/test_sums.py). Moving it means
# rerunning the suite there and settling every row that changes.
REFERENCE_PLATFORM = "macOS 26.5, arm64, Python 3.11"


def platform_label() -> str:
    """This platform as ``REFERENCE_PLATFORM`` names one (``macOS 26.5, arm64, Python 3.11``)."""
    system = (
        f"macOS {'.'.join(platform.mac_ver()[0].split('.')[:2])}"
        if sys.platform == "darwin"
        else platform.system()
    )
    return f"{system}, {platform.machine()}, Python {sys.version_info[0]}.{sys.version_info[1]}"


def _reference_platform() -> bool:
    return platform_label() == REFERENCE_PLATFORM


SUITES = [
    "number_text",
    "text_number",
    "compare",
    "cancellation",
    "dates",
    "dates_1904",
    "sums",
    "functions",
    "n_lookup",
    "literals",
    "finance",
    "iterative",
    "bonds",
    "workdays",
    "statistics",
    "misc",
    "textfmt",
    "rounding",
    "modern",
    "criteria",
    "math_trig",
    "math_integers",
    "info_family",
    "matrix_family",
    "distributions_family",
    "continuous_family",
    "complex_family",
    "dates_family",
    "text_family",
    "database_family",
    "engineering_family",
    "statistics_family",
    "finance_family",
    "empty_args",
    "cum_large",
    "combin_limit",
    "codepage",
    "clean_controls",
    "collate_chars",
    "collate_words",
    "collate_latin",
    "collate_pairs",
    "collate_texts",
    "collate_signs",
    "case_equal",
    "fold_functions",
    "fold_more",
    "collate_functions",
    "bessel_family",
    "convert_family",
    "convert_pairs",
    "convert_odd",
    "iteration_steps",
    "rate_method",
    "iteration",
    "xirr_method",
    "xirr_nan",
    "xirr_sign_rules",
    "function_names",
    "encodeurl",
    "bare_names",
    "ties_tiny",
    "three_d",
    "unions",
    "three_d_snap",
    "linest_multi",
    "linest_ill",
    "linest_shift",
    "error_text",
    "bonds_more",
    "aggregate_family",
    "regex_family",
    "filterxml_family",
    "formulatext_at",
    "bahttext_family",
    "regex_limit",
    "info_types",
    "union_args",
    "union_spills",
    "argument_forms",
    "lookup_kinds",
    "currency_text",
    "text_forms",
    "final_sigma",
    "german_text",
    "german_text_number",
    "german_currency",
    "long_texts",
    "date_marks",
    "german_marks",
    "spanish_order",
    "mexican_order",
    "spanish_text",
    "mexican_text",
    "argentine_order",
    "english_spain_order",
    "code_criteria",
    "english_spaces",
    "spanish_spaces",
    "mexican_spaces",
    "argentine_spaces",
    "colombian_spaces",
    "hour_marks",
    "german_hour_marks",
    "case_maps",
]
# Suites compared in part: only the rows whose tag is named. Of ``iteration``, the XIRR rows; its
# IRR, RATE and YIELD rows are evidence for their methods, not matched.
PARTIAL: dict[str, frozenset[str]] = {"iteration": frozenset({"xirr", "xirr double root"})}


def compared(name: str, row: Row) -> bool:
    """Whether a row of suite ``name`` is compared with Excel's value (``PARTIAL``)."""
    return name not in PARTIAL or row.tag in PARTIAL[name]


def column_letters(n: int) -> str:
    letters = ""
    while n:
        n, r = divmod(n - 1, 26)
        letters = chr(65 + r) + letters
    return letters


def formula_text(row: Row, k: int) -> str:
    return re.sub(r"\{(\d+)\}", lambda m: f"{column_letters(1 + int(m[1]))}{k}", row.formula)


def same(a: Value, b: Value) -> bool:
    """Equal and of the same kind: the text "#N/A" is not the error, 1.0 is not TRUE."""
    if type(a) is not type(b):
        return False
    if isinstance(a, float) and isinstance(b, float):
        return a == b or (math.isnan(a) and math.isnan(b))
    return a == b


_CALL = re.compile(r"([A-Za-z_][A-Za-z0-9_.]*)\(")


# Where a few units in the last place can change a visible digit or a decision: a row that
# rounds, compares or formats a tolerated result must match exactly.
_EXACTING = frozenset({
    "ROUND", "ROUNDUP", "ROUNDDOWN", "MROUND", "INT", "TRUNC", "CEILING", "FLOOR",
    "CEILING.MATH", "FLOOR.MATH", "_XLFN.CEILING.MATH", "_XLFN.FLOOR.MATH", "EVEN", "ODD",
    "TEXT", "FIXED", "DOLLAR", "VALUE", "MATCH", "VLOOKUP", "HLOOKUP", "LOOKUP", "COUNTIF",
    "COUNTIFS", "SUMIF", "SUMIFS", "IF", "RANK", "EXACT",
})  # fmt: skip
_STRING = re.compile(r'"(?:[^"]|"")*"')
_OPERATOR = re.compile(r"[=<>&]")


def _exacting(formula: str, names: list[str]) -> bool:
    return bool(_EXACTING.intersection(names) or _OPERATOR.search(_STRING.sub("", formula)))


def tolerance(formula: str) -> int:
    """The largest tolerance, in units in the last place, of the functions a formula calls.

    0 when the formula also rounds, compares or formats (a comparison operator, ``&``, or a
    function in ``_EXACTING``): a tolerated result there must match exactly.
    """
    names = [n.upper() for n in _CALL.findall(formula)]
    ulps = max((SPECS[n].ulps for n in names if n in SPECS), default=0)
    return 0 if ulps and _exacting(formula, names) else ulps


def relative(formula: str) -> float:
    """The largest relative tolerance of the functions a formula calls, with the same guard."""
    names = [n.upper() for n in _CALL.findall(formula)]
    rel = max((SPECS[n].rel for n in names if n in SPECS), default=0.0)
    return 0.0 if rel and _exacting(formula, names) else rel


def within_relative(got: Value, expected: Value, rel: float) -> bool:
    return (
        rel > 0
        and type(got) is float
        and type(expected) is float
        and math.isfinite(got)
        and math.isfinite(expected)
        and abs(got - expected) <= rel * abs(expected)
    )


def ulps_apart(a: float, b: float) -> int:
    """How many representable steps separate two finite doubles of the same sign."""
    ia, ib = (struct.unpack("<q", struct.pack("<d", x))[0] for x in (a, b))
    return abs(ia - ib)


def within(got: Value, expected: Value, ulps: int) -> bool:
    return (
        ulps > 0
        and type(got) is float
        and type(expected) is float
        and math.isfinite(got)
        and math.isfinite(expected)
        and (got < 0) == (expected < 0)
        and ulps_apart(got, expected) <= ulps
    )


def _input(value: Value) -> Value:
    if isinstance(value, float) and -DBL_MIN < value < DBL_MIN:
        return 0.0  # Excel reads a subnormal number as 0
    return value


REGIONS = {
    **dict.fromkeys(("german_text", "german_text_number", "german_currency"), "de-DE"),
    **dict.fromkeys(("german_marks", "german_hour_marks"), "de-DE"),
    **dict.fromkeys(("spanish_order", "spanish_text", "spanish_spaces"), "es-ES"),
    **dict.fromkeys(("mexican_order", "mexican_text", "mexican_spaces"), "es-MX"),
    **dict.fromkeys(("argentine_order", "argentine_spaces"), "es-AR"),
    "colombian_spaces": "es-CO",
    "english_spain_order": "en-ES",
}
"""The suites captured in an Excel of another region than en-US."""


HALF_DAYS = {
    ("es-AR", "windows"): ("a.\u202fm.", "p.\u202fm."),
    ("es-AR", "mac"): ("a.\u202fm.", "p.\u202fm."),
    ("es-CO", "windows"): ("a.\u00a0m.", "p.\u00a0m."),
    ("es-CO", "mac"): ("a.m.", "p.m."),
}
"""The halves of the day each platform's Excel has in a region without a preset."""


def settings_of(tag: str, platform: PlatformName) -> RegionalSettings:
    """The settings of a region; one without a preset has its neighbor's, under its own tag."""
    near = {"es-AR": "es-ES", "es-CO": "es-ES", "en-ES": "en-US"}.get(tag)
    if near is None:
        return RegionalSettings(tag)
    settings = dataclasses.replace(RegionalSettings(near).resolve(platform), region=tag)
    half_days = HALF_DAYS.get((tag, platform))
    return settings if half_days is None else dataclasses.replace(settings, am_pm=half_days)


def run(suite: Suite, platform: PlatformName = "mac") -> tuple[Engine, int]:
    engine = Engine(
        Quirks.EXCEL,
        date1904=suite.date1904,
        now=dt.datetime.combine(suite.captured, dt.time(12)),
        platform=platform,
        regional_settings=settings_of(REGIONS.get(getattr(suite, "name", ""), "en-US"), platform),
    )
    s = engine.add_sheet("cases")
    sheets = {"": s}
    for ref in suite.fixed:  # "S1!A1": a cell of another sheet, added after "cases" in order
        name = ref.rpartition("!")[0]
        if name not in sheets:
            sheets[name] = engine.add_sheet(name)
    for ref, value in suite.fixed.items():
        name, _, cell = ref.rpartition("!")
        r, c = cell_axes(cell, 0, 0)
        if isinstance(value, Formula):
            engine.set_formula(sheets[name], r.value, c.value, value.text[1:])
        else:
            engine.sheets[sheets[name]].set(r.value, c.value, _input(value))
    for k, row in enumerate(suite.rows, 1):
        for i, value in enumerate(row.inputs, 1):
            if isinstance(value, Formula):
                engine.set_formula(s, k - 1, i, value.text[1:])
            else:
                engine.sheets[s].set(k - 1, i, _input(value))
        engine.set_formula(s, k - 1, 0, formula_text(row, k))
    engine.recalculate(full=True)
    return engine, s


WINDOWS = Path(__file__).parent / "captures" / "windows"
"""Excel for Windows' captures of the same suites (CAPTURING.md §5), compared under Windows."""


@functools.cache
def load_on(name: str, platform: PlatformName = "mac") -> Suite:
    """A suite with the values Excel computed on the platform: the Mac's, or Windows' capture."""
    suite = load(name)
    if platform == "mac":
        return suite
    lines = (WINDOWS / f"{name}.tsv").read_text(encoding="utf-8").splitlines()
    fields = [line.split("\t") for line in lines if line and not line.startswith("#")]
    assert [f[3] for f in fields] == [r.formula for r in suite.rows], name
    rows = [
        dataclasses.replace(r, expected=_expected(f[5], f[6]))
        for r, f in zip(suite.rows, fields, strict=True)
    ]
    return dataclasses.replace(suite, rows=rows)


def deviation(name: str, row: Row, on_mac: Row, platform: PlatformName) -> str | None:
    """Why a row is listed as a known deviation on the platform, or None.

    Under Windows a row keeps the Mac's reason (the package's deviation, a random draw, an
    undocumented WEEKNUM type), and it must still differ where the Mac's must;
    ``WINDOWS_DEVIATIONS`` replaces it for the rows Windows alone decides, and
    ``MAC_DEVIATIONS`` lists the Mac's own.
    """
    own = WINDOWS_DEVIATIONS if platform == "windows" else MAC_DEVIATIONS
    if (name, row.case) in own:
        return own[(name, row.case)]
    return KNOWN_DEVIATIONS.get((name, row.case))


@functools.cache
def computed(name: str, platform: PlatformName = "mac") -> tuple[tuple[frozenset[str], Value], ...]:
    """Per row of a suite, the functions its formula calls that are not implemented, and its value.

    A suite is computed once a session; ``outcomes``, ``tools/coverage.py`` and the figures in
    ``QUIRKS.md`` all read this one result.
    """
    suite = load(name)
    engine, s = run(suite, platform)
    sheet = engine.sheets[s]
    return tuple(
        (
            frozenset(engine.templates[sheet.templates[(k - 1) * 16384]].unsupported),
            engine.get(s, k - 1, 0),
        )
        for k in range(1, len(suite.rows) + 1)
    )


@functools.cache
def outcomes(
    name: str, platform: PlatformName = "mac"
) -> tuple[dict[str, int], dict[str, int], tuple[str, ...]]:
    """A suite's rows by outcome, why rows were not evaluated, and the rows that differ, against
    the values Excel computed on the platform."""
    suite = load_on(name, platform)
    mac = load(name)
    results = computed(name, platform)
    counts = dict.fromkeys(("match", "ulps", "rel", "listed", "not evaluated"), 0)
    reasons: dict[str, int] = {}
    failures = []
    reference = _reference_platform()
    for k, (row, on_mac, (unsupported, got)) in enumerate(
        zip(suite.rows, mac.rows, results, strict=True), 1
    ):
        if not compared(name, row):
            continue
        if unsupported:
            counts["not evaluated"] += 1
            why = "not implemented: " + ", ".join(sorted(unsupported))
            reasons[why] = reasons.get(why, 0) + 1
            continue
        if same(got, row.expected):
            outcome = "match"
        elif within(got, row.expected, tolerance(row.formula)):
            outcome = "ulps"
        elif within_relative(got, row.expected, relative(row.formula)):
            outcome = "rel"
        else:
            outcome = "differs"
        reason = deviation(name, row, on_mac, platform)
        if reason in OTHER_PLATFORMS:
            if reference and outcome == "differs":
                failures.append(
                    f"{row.id} ={formula_text(row, k)}: listed as matching Excel on this "
                    f"platform, but Excel {row.expected!r}, got {got!r}"
                )
            else:
                counts["listed"] += 1
        elif reason is not None:
            may_match = reason in EXEMPT or (reason in MATH_LIBRARY and not reference)
            if outcome == "differs" or may_match:
                counts["listed"] += 1
            else:
                failures.append(
                    f"{row.id} ={formula_text(row, k)}: listed as a known deviation but matches "
                    f"Excel ({outcome}): remove it from KNOWN_DEVIATIONS and QUIRKS.md"
                )
        elif outcome != "differs":
            counts[outcome] += 1
        else:
            failures.append(
                f"{row.id} ={formula_text(row, k)} {row.inputs!r}: "
                f"Excel {row.expected!r}, got {got!r}"
            )
    return counts, reasons, tuple(failures)


@pytest.mark.excel
@pytest.mark.parametrize("name", SUITES)
def test_suite(name):
    counts, reasons, failures = outcomes(name)
    rows = sum(counts.values()) + len(failures)
    detail = "; ".join(f"{v} {k}" for k, v in reasons.items())
    REPORT[name] = (
        f"{name}: {rows} rows, {counts['match']} match, "
        + (f"{counts['ulps']} within a declared tolerance, " if counts["ulps"] else "")
        + (f"{counts['rel']} within a relative tolerance, " if counts["rel"] else "")
        + f"{len(failures)} differ, "
        f"{counts['listed']} known deviations, {counts['not evaluated']} not evaluated"
        + (f" ({detail})" if detail else "")
    )
    assert not failures, f"{len(failures)} rows differ:\n" + "\n".join(failures[:80])


def _figure(text: str) -> int:
    return int(text.replace(",", ""))


@pytest.mark.parametrize("page", ["README.md"])
def test_stated_evidence_is_the_capture_run(page):
    """The evidence figures the README states, from the capture run.

    The changelog's figures are those of their release, and stay as they were.

    Only counts that hold on every platform are published: a row within its declared tolerance
    on one platform may be identical on another, whose math library differs in the last bits.
    """
    total = dict.fromkeys(("match", "ulps", "rel", "listed", "not evaluated"), 0)
    for name in SUITES:
        counts, _, failures = outcomes(name)
        assert not failures
        for key, n in counts.items():
            total[key] += n
    from tests.test_lambda import formula_outcomes  # the LAMBDA captures: a typed formula a row

    for _suite, _text, outcome in formula_outcomes():
        assert outcome != "differs"
        total[outcome] += 1
    text = " ".join((Path(__file__).parents[1] / page).read_text(encoding="utf-8").split())
    found = re.search(
        r"([\d,]+) formulas computed by Excel.*?([\d,]+) match.*?"
        r"([\d,]+) known deviations.*?"
        r"(?:([\d,]+) not evaluated|Each listed deviation is still computed)",
        text,
    )
    assert found, f"{page}: the evidence sentence is missing"
    stated, matched, listed = map(_figure, found.groups()[:3])
    skipped = _figure(found[4]) if found[4] else 0
    assert matched == total["match"] + total["ulps"] + total["rel"]
    assert listed == total["listed"]
    assert skipped == total["not evaluated"]
    assert stated == matched + listed + skipped == sum(total.values())


def test_quirks_presets():
    assert Quirks() == Quirks.EXCEL
    assert not any(
        getattr(Quirks.STRICT, f)
        for f in (
            "leap_year_1900",
            "fifteen_digit_precision",
            "comparison_rounding",
            "cancellation_snapping",
        )
    )
    assert Quirks.EXCEL.to_xlformat() == xlformat.Quirks.EXCEL


def test_tolerance_needs_reason():
    from xlrecalc._functions import function

    with pytest.raises(ValueError, match="reason"):
        function("_TEST_TOLERANCE", "number", ulps=2)


def test_relative_tolerance():
    assert within_relative(0.1, 0.1 * (1 + 5e-10), 1e-9)
    assert not within_relative(0.1, 0.1 * (1 + 5e-9), 1e-9)
    assert relative("IRR(A1:A5)") == 1e-9
    assert relative("ROUND(IRR(A1:A5),4)") == 0.0
    for name, spec in SPECS.items():
        if spec.rel:
            assert spec.rel <= 1e-9, name
            assert spec.rel_reason, name


def test_tolerances_are_small_and_explained():
    tolerant = {n: s for n, s in SPECS.items() if s.ulps}
    assert tolerant, "the financial functions declare tolerances"
    for name, spec in tolerant.items():
        assert 0 < spec.ulps <= 8, name
        assert spec.ulps_reason, name


def test_within_tolerance():
    assert within(1.0, math.nextafter(1.0, 2.0), 1)
    assert not within(1.0, math.nextafter(1.0, 2.0), 0)
    assert not within(1.0, 1.0 + 4 * 2.0**-52, 2)
    assert not within(-0.0, 0.0, 4)
    assert tolerance("SUM(PMT(0.05,10,1000))") == 4
    assert tolerance("PV(0.05,10,1000)") == 0
    assert tolerance("ROUND(PMT(0.05,10,1000),2)") == 0
    assert tolerance("PMT(0.05,10,1000)>-129") == 0
    assert tolerance('PMT(0.05,10,1000)&""') == 0
    assert tolerance('TEXT(NPV(0.1,1,2),"0.00")') == 0
    assert tolerance('NPV(0.1,1,2)+LEN("a=b")') == 4


def test_status_needs_note():
    from xlrecalc._functions import function

    with pytest.raises(ValueError, match="partial"):
        function("_TEST_STATUS", "number", status="partial")
    with pytest.raises(ValueError, match="partial"):
        function("_TEST_STATUS", "number", status="beta", note="x")


def test_every_listed_deviation_is_a_captured_row():
    rows = {(name, row.case) for name in SUITES for row in load(name).rows}
    assert sorted(set(KNOWN_DEVIATIONS) - rows) == []


def test_exemptions_are_listed_reasons():
    listed = {
        *KNOWN_DEVIATIONS.values(),
        *WINDOWS_DEVIATIONS.values(),
        *MAC_DEVIATIONS.values(),
    }
    assert (EXEMPT | MATH_LIBRARY | OTHER_PLATFORMS).issubset(listed)


def test_every_suite_generates_its_captured_formulas():
    """Each suite's generator still gives the formulas its capture holds, in order."""
    from capture.suites import SUITES as GENERATORS

    for name in SUITES:
        captured = [row.formula for row in load(name).rows]
        generated = [case.formula for case in GENERATORS[name].cases()]
        assert generated == captured, name


def test_slow_cases_are_what_the_slow_probe_generates():
    """Each set in ``slow_cases.tsv`` holds its generator's cases in order: a rerun remakes it."""
    from capture.slow_probe import SETS

    path = Path(__file__).parent / "captures" / "slow_cases.tsv"
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if line and not line.startswith("#")]
    assert [r[0] for r in rows] == sorted((r[0] for r in rows), key=list(SETS).index)
    for which, generate in SETS.items():
        captured = [(r[1], r[2], r[3]) for r in rows if r[0] == which]
        generated = [(c.tag, c.formula, repr(c.inputs)) for c in generate()]
        assert generated == captured, which
