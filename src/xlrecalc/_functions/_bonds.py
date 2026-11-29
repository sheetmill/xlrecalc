"""Day counts and the bond functions built on them.

DAYS360, YEARFRAC (date and time); COUPPCD, COUPNCD, COUPNUM, COUPDAYBS, COUPDAYS,
COUPDAYSNC, PRICE, YIELD, DURATION, MDURATION, ACCRINTM, PRICEMAT, YIELDMAT, AMORLINC,
AMORDEGRC, EUROCONVERT (financial). Captures ``bonds``, ``bonds_more``.

Day-count bases: 0 US 30/360, 1 actual/actual, 2 actual/360, 3 actual/365, 4 European 30/360.
Coupon dates step back from maturity by ``12 / frequency`` months, keeping the maturity's
day of month (the last day of the month when maturity is one).
"""

from __future__ import annotations

import calendar
import math
from typing import Any, cast

from xlrecalc._coerce import Context, scalar, to_number
from xlrecalc._dates import date_serial, serial_parts
from xlrecalc._formula import MISSING
from xlrecalc._functions._registry import function
from xlrecalc._values import BLANK, ErrorValue, Ref

NUM, VALUE = ErrorValue.NUM, ErrorValue.VALUE
D = "date and time"
C = "financial"
_PRICE_SUM = (
    "Excel's summation of the discounted coupons is not reproduced in the last bits (two "
    "orders tried); within 8 units in the last place on every captured row (7 at quarterly "
    "coupons)"
)
_YIELD_ITERATION = (
    "with more than one period left Excel iterates on PRICE, whose last bits differ, to its "
    "own stopping tolerance: within 1E-9 relative"
)
_DURATION_SUM = (
    "the weighted sums of discounted cash flows differ from Excel's in the last bits; within 4 "
    "units in the last place on every captured row"
)

Ymd = tuple[int, int, int]


def _ymd(x: float, ctx: Context) -> Ymd | None:
    if x < 0:
        return None
    return serial_parts(x, date1904=ctx.date1904, leap=ctx.quirks.leap_year_1900)


def _month_days(y: int, m: int, ctx: Context) -> int:
    if y == 1900 and m == 2 and ctx.quirks.leap_year_1900 and not ctx.date1904:
        return 29
    return calendar.monthrange(y, m)[1]


def _last_of_feb(p: Ymd, ctx: Context) -> bool:
    return p[1] == 2 and p[2] == _month_days(p[0], 2, ctx)


def _days360_us(a: Ymd, b: Ymd, ctx: Context) -> int:
    """``DAYS360`` with the US method, as the worksheet function computes it."""
    y1, m1, d1 = a
    y2, m2, d2 = b
    if d1 == 31 or _last_of_feb(a, ctx):
        d1 = 30
    if d2 == 31:
        if d1 < 30:
            d2 = 1
            m2 += 1
        else:
            d2 = 30
    return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)


def _days360_nasd(a: Ymd, b: Ymd, ctx: Context) -> int:
    """The US (NASD) 30/360 count of ``YEARFRAC`` basis 0 and the coupon functions."""
    y1, m1, d1 = a
    y2, m2, d2 = b
    feb1, feb2 = _last_of_feb(a, ctx), _last_of_feb(b, ctx)
    if d1 == 31 and d2 == 31:
        d1 = d2 = 30
    elif d1 == 31:
        d1 = 30
    elif d1 == 30 and d2 == 31:
        d2 = 30
    elif feb1 and feb2:
        d1 = d2 = 30
    elif feb1:
        d1 = 30
    return (y2 - y1) * 360 + (m2 - m1) * 30 + (d2 - d1)


def _days360_eu(a: Ymd, b: Ymd) -> int:
    y1, m1, d1 = a
    y2, m2, d2 = b
    return (y2 - y1) * 360 + (m2 - m1) * 30 + (min(d2, 30) - min(d1, 30))


@function("DAYS360", "number", "number", "logical", min_args=2, category=D)
def DAYS360(ctx: Context, start: float, end: float, european: bool = False) -> Any:
    """Days between two dates in a 360-day year (US method unless ``european``)."""
    a, b = _ymd(start, ctx), _ymd(end, ctx)
    if a is None or b is None:
        return NUM
    return float(_days360_eu(a, b) if european else _days360_us(a, b, ctx))


def _isleap(y: int) -> bool:
    """Year lengths for actual/actual follow the calendar: 1900 has 365 days here."""
    return calendar.isleap(y)


def _serial(y: int, m: int, d: int, ctx: Context) -> int:
    s = date_serial(y, m, d, date1904=ctx.date1904, leap=ctx.quirks.leap_year_1900)
    assert s is not None
    return s


def _actual_actual(s1: int, s2: int, a: Ymd, b: Ymd, ctx: Context) -> float:
    y1, m1, d1 = a
    y2, m2, d2 = b
    if y1 == y2 or (y2 == y1 + 1 and (m1 > m2 or (m1 == m2 and d1 >= d2))):
        if y1 == y2:
            length = 366 if _isleap(y1) else 365
        else:
            feb29 = (_isleap(y1) and (m1, d1) <= (2, 29)) or (_isleap(y2) and (m2, d2) >= (2, 29))
            length = 366 if feb29 else 365
        return (s2 - s1) / length
    total = sum(366 if _isleap(y) else 365 for y in range(y1, y2 + 1))
    return (s2 - s1) / (total / (y2 - y1 + 1))


def _basis(basis: float) -> int | None:
    b = math.trunc(basis)
    return b if 0 <= b <= 4 else None


def yearfrac(start: float, end: float, basis: int, ctx: Context) -> float | ErrorValue:
    s1, s2 = math.trunc(start), math.trunc(end)
    if s1 > s2:
        s1, s2 = s2, s1
    a, b = _ymd(s1, ctx), _ymd(s2, ctx)
    if a is None or b is None:
        return NUM
    if basis == 0:
        return _days360_nasd(a, b, ctx) / 360
    if basis == 1:
        return _actual_actual(s1, s2, a, b, ctx)
    if basis == 2:
        return (s2 - s1) / 360
    if basis == 3:
        return (s2 - s1) / 365
    return _days360_eu(a, b) / 360


@function("YEARFRAC", "number", "number", "number", min_args=2, category=D)
def YEARFRAC(ctx: Context, start: float, end: float, basis: float = 0.0) -> Any:
    """The fraction of a year between two dates under a day-count basis."""
    b = _basis(basis)
    if b is None:
        return NUM
    return yearfrac(start, end, b, ctx)


# Coupons --------------------------------------------------------------------------------------


class _Bond:
    """Coupon dates around settlement for a bond, or the error its arguments give."""

    __slots__ = ("basis", "ctx", "freq", "mature", "n", "ncd", "pcd", "settle")

    def __init__(self, settle: int, mature: int, freq: int, basis: int, ctx: Context) -> None:
        self.settle, self.mature, self.freq, self.basis, self.ctx = (
            settle, mature, freq, basis, ctx,
        )  # fmt: skip
        my, mm, md = _ymd(mature, ctx) or (0, 0, 0)
        eom = md == _month_days(my, mm, ctx)
        step = 12 // freq
        k = 0
        while True:
            k += 1
            date = self._shift(my, mm, md, -k * step, eom)
            if date <= settle:
                break
        self.pcd = date
        self.ncd = self._shift(my, mm, md, -(k - 1) * step, eom)
        self.n = k

    def _shift(self, y: int, m: int, d: int, months: int, eom: bool) -> int:
        total = y * 12 + (m - 1) + months
        y, m0 = divmod(total, 12)
        last = _month_days(y, m0 + 1, self.ctx)
        return _serial(y, m0 + 1, last if eom else min(d, last), self.ctx)

    def _parts(self, serial: int) -> Ymd:
        p = _ymd(serial, self.ctx)
        assert p is not None  # coupon dates lie between valid dates
        return p

    def days(self) -> float:
        """COUPDAYS: the days of the coupon period holding settlement."""
        if self.basis == 1:  # the period from pcd, without the end-of-month rule
            y, m, d = _ymd(self.pcd, self.ctx) or (0, 0, 0)
            return float(self._shift(y, m, d, 12 // self.freq, False) - self.pcd)
        return (365.0 if self.basis == 3 else 360.0) / self.freq

    def daybs(self) -> float:
        """COUPDAYBS: days from the period's start to settlement."""
        return float(self._count(self.pcd, self.settle))

    def daysnc(self) -> float:
        """COUPDAYSNC: days from settlement to the next coupon."""
        if self.basis == 0:
            return self.days() - self.daybs()
        if self.basis == 4:
            return float(_days360_eu(self._parts(self.settle), self._parts(self.ncd)))
        return float(self.ncd - self.settle)

    def _count(self, s1: int, s2: int) -> int:
        a, b = self._parts(s1), self._parts(s2)
        if self.basis == 0:
            return _days360_nasd(a, b, self.ctx)
        if self.basis == 4:
            return _days360_eu(a, b)
        return s2 - s1


def _bond(
    settle: Any, mature: Any, freq: float, basis: float, ctx: Context, days_only: bool = False
) -> Any:
    """The bond's coupon dates, or its error.

    Settlement and maturity are taken as the Analysis ToolPak functions take a number: a logical
    is ``#VALUE!`` (capture ``bonds``). A coupon period that would start before the calendar's
    first year is ``#NUM!`` (capture ``bonds``), except in ``COUPDAYS`` outside basis 1, which needs
    no coupon date (``days_only``: the period's length is returned).
    """
    settle, mature = _analysis(settle, ctx), _analysis(mature, ctx)
    if isinstance(settle, ErrorValue):
        return settle
    if isinstance(mature, ErrorValue):
        return mature
    s, m = math.trunc(settle), math.trunc(mature)
    f, b = math.trunc(freq), _basis(basis)
    if b is None or f not in (1, 2, 4) or s >= m or s < 0:
        return NUM
    start = _ymd(s, ctx)
    if start is None or _ymd(m, ctx) is None:
        return NUM
    first = 1904 if ctx.date1904 else 1900
    if start[0] * 12 + start[1] - 1 - 12 // f < first * 12:
        if days_only and b != 1:
            return (365.0 if b == 3 else 360.0) / f
        return NUM
    return _Bond(s, m, f, b, ctx)


def _coupon(name: str, method: Any) -> None:
    @function(name, "value", "value", "number", "number", min_args=3, category=C)
    def coup(ctx: Context, settle: Any, mature: Any, freq: float, basis: float = 0.0) -> Any:
        bond = _bond(settle, mature, freq, basis, ctx, days_only=method is _Bond.days)
        return bond if isinstance(bond, ErrorValue | float) else method(bond)

    coup.__doc__ = method.__doc__


_coupon("COUPPCD", lambda b: float(b.pcd))
_coupon("COUPNCD", lambda b: float(b.ncd))
_coupon("COUPNUM", lambda b: float(b.n))
_coupon("COUPDAYS", _Bond.days)
_coupon("COUPDAYBS", _Bond.daybs)
_coupon("COUPDAYSNC", _Bond.daysnc)


# Prices, yields, durations ---------------------------------------------------------------------


def _price(b: _Bond, rate: float, yld: float, redemption: float) -> float:
    # Excel takes the days to the next coupon as COUPDAYS - COUPDAYBS here, in every basis
    e, a, n, f = b.days(), b.daybs(), b.n, b.freq
    dsc = e - a
    coupon = 100 * rate / f
    if n == 1:
        return (coupon + redemption) / (1 + dsc / e * yld / f) - coupon * a / e
    base = 1 + yld / f
    x = dsc / e
    total: float = redemption / base ** (n - 1 + x)
    for k in range(1, n + 1):
        total += coupon / base ** (k - 1 + x)
    return total - coupon * a / e


@function(
    "PRICE", "value", "value", "number", "number", "number", "number", "number",
    min_args=6, category=C, ulps=8, ulps_reason=_PRICE_SUM,
)  # fmt: skip
def PRICE(
    ctx: Context,
    settle: float,
    mature: float,
    rate: float,
    yld: float,
    redemption: float,
    freq: float,
    basis: float = 0.0,
) -> Any:
    """Price per 100 of face value of a bond paying periodic interest."""
    b = _bond(settle, mature, freq, basis, ctx)
    if isinstance(b, ErrorValue):
        return b
    if rate < 0 or yld < 0 or redemption <= 0:
        return NUM
    return _price(b, rate, yld, redemption)


@function(
    "YIELD", "value", "value", "number", "number", "number", "number", "number",
    min_args=6, category=C, rel=1e-9, rel_reason=_YIELD_ITERATION,
)  # fmt: skip
def YIELD(
    ctx: Context,
    settle: float,
    mature: float,
    rate: float,
    pr: float,
    redemption: float,
    freq: float,
    basis: float = 0.0,
) -> Any:
    """Yield of a bond paying periodic interest, from its price."""
    b = _bond(settle, mature, freq, basis, ctx)
    if isinstance(b, ErrorValue):
        return b
    if rate < 0 or pr <= 0 or redemption <= 0:
        return NUM
    f = b.freq
    if b.n == 1:
        # Excel's closed form for one period left (capture bonds): A is COUPDAYBS, E the
        # actual period in bases 1 to 3 (360/f in 0 and 4), DSR the basis's own count from
        # settlement to redemption.
        a = b.daybs()
        e = float(b.ncd - b.pcd) if b.basis in (1, 2, 3) else b.days()
        dsr = float(b._count(b.settle, b.mature))
        num = (redemption / 100 + rate / f) - (pr / 100 + a / e * rate / f)
        return num / (pr / 100 + a / e * rate / f) * f * e / dsr
    y = rate if rate > 0 else 0.1
    for _ in range(100):
        p = _price(b, rate, y, redemption) - pr
        h = 1e-7 * max(abs(y), 1e-7)
        dp = (_price(b, rate, y + h, redemption) - pr - p) / h
        if dp == 0:
            return NUM
        ny = y - p / dp
        if abs(ny - y) < 1e-12:
            return ny
        y = ny if ny > -f else (y - f) / 2
    return NUM


def _duration(b: _Bond, coupon: float, yld: float) -> float:
    e, f, n = b.days(), b.freq, b.n
    x = (e - b.daybs()) / e  # the fraction of a period to the next coupon, as in PRICE
    c = coupon * 100 / f
    base = yld / f + 1
    dur: float = 0.0
    price: float = 0.0
    for k in range(1, n + 1):
        t = k - 1 + x
        v: float = c / base**t
        dur += t * v
        price += v
    t = n - 1 + x
    v = 100 / base**t
    dur += t * v
    price += v
    return dur / price / f


def _durations(name: str, modified: bool) -> None:
    @function(
        name, "value", "value", "number", "number", "number", "number",
        min_args=5, category=C, ulps=4, ulps_reason=_DURATION_SUM,
    )  # fmt: skip
    def dur(
        ctx: Context,
        settle: float,
        mature: float,
        coupon: float,
        yld: float,
        freq: float,
        basis: float = 0.0,
    ) -> Any:
        b = _bond(settle, mature, freq, basis, ctx)
        if isinstance(b, ErrorValue):
            return b
        if coupon < 0 or yld < 0:
            return NUM
        d = _duration(b, coupon, yld)
        return d / (1 + yld / b.freq) if modified else d

    dur.__doc__ = (
        "Modified Macaulay duration of a bond." if modified else "Macaulay duration of a bond."
    )


_durations("DURATION", False)
_durations("MDURATION", True)


# Discounted securities (capture finance_family) ------------------------------------------------


def _on_calendar(v: Any, ctx: Context) -> float | ErrorValue:
    """A date as a whole day: an argument's problems come before the next argument's."""
    x = _analysis(v, ctx)
    if isinstance(x, ErrorValue):
        return x
    if serial_parts(x, date1904=ctx.date1904, leap=ctx.quirks.leap_year_1900) is None:
        return NUM
    return float(math.trunc(x))


def _analysis(v: Any, ctx: Context) -> float | ErrorValue:
    """A number as the old Analysis ToolPak functions take one: a logical is ``#VALUE!``."""
    return VALUE if isinstance(v, bool) else to_number(v, ctx)


def _discount(name: str, doc: str, compute: Any) -> None:
    @function(
        name, "value", "value", "value", "value", "value", min_args=4, errors=True, category=C,
        ulps=4, ulps_reason=_DISCOUNT,
    )  # fmt: skip
    def security(ctx: Context, settle: Any, mature: Any, a: Any, b: Any, basis: Any = 0.0) -> Any:
        values = [
            _on_calendar(settle, ctx),
            _on_calendar(mature, ctx),
            _analysis(a, ctx),
            _analysis(b, ctx),
            _analysis(basis, ctx),
        ]
        for v in values:
            if isinstance(v, ErrorValue):
                return v
        start, end, x, y, code = cast(list[float], values)
        kind = _basis(code)
        if kind is None or start >= end or x <= 0 or y <= 0:
            return NUM
        fraction = yearfrac(start, end, kind, ctx)
        return fraction if isinstance(fraction, ErrorValue) else compute(x, y, fraction)

    security.__doc__ = doc


def _positive(x: float) -> float | ErrorValue:
    return x if x > 0 and math.isfinite(x) else NUM


_DISCOUNT = "Excel's day fractions differ in the last bits; within 4 units in the last place"
_discount("DISC", "The discount rate of a security.", lambda p, r, t: (1 - p / r) / t)
_discount("INTRATE", "The interest rate of a security.", lambda i, r, t: (r - i) / i / t)
_discount(
    "RECEIVED", "The amount received at maturity.", lambda i, d, t: _positive(i / (1 - d * t))
)
_discount("PRICEDISC", "The price of a discounted security.", lambda d, r, t: r * (1 - d * t))
_discount("YIELDDISC", "The yield of a discounted security.", lambda p, r, t: (r - p) / p / t)


def _treasury(ctx: Context, settle: Any, mature: Any, x: Any) -> Any:
    values = [_on_calendar(settle, ctx), _on_calendar(mature, ctx), _analysis(x, ctx)]
    for v in values:
        if isinstance(v, ErrorValue):
            return v
    start, end, value = cast(list[float], values)
    days = end - start
    return NUM if value <= 0 or days <= 0 or days > 366 else (value, days)


@function(
    "TBILLPRICE", "value", "value", "value", errors=True, category=C, ulps=4, ulps_reason=_DISCOUNT
)
def TBILLPRICE(ctx: Context, settle: Any, mature: Any, discount: Any) -> Any:
    """The price of a Treasury bill."""
    t = _treasury(ctx, settle, mature, discount)
    if isinstance(t, ErrorValue):
        return t
    return _positive(100 * (1 - t[0] * t[1] / 360))


@function(
    "TBILLYIELD", "value", "value", "value", errors=True, category=C, ulps=4, ulps_reason=_DISCOUNT
)
def TBILLYIELD(ctx: Context, settle: Any, mature: Any, price: Any) -> Any:
    """The yield of a Treasury bill."""
    t = _treasury(ctx, settle, mature, price)
    if isinstance(t, ErrorValue):
        return t
    return (100 - t[0]) / t[0] * 360 / t[1]


@function(
    "TBILLEQ", "value", "value", "value", errors=True, category=C, ulps=4, ulps_reason=_DISCOUNT
)
def TBILLEQ(ctx: Context, settle: Any, mature: Any, discount: Any) -> Any:
    """The bond-equivalent yield of a Treasury bill."""
    t = _treasury(ctx, settle, mature, discount)
    if isinstance(t, ErrorValue):
        return t
    d, days = t
    price = 1 - d * days / 360
    if price <= 0:
        return NUM
    if days <= 182:
        return 365 * d / (360 - d * days)
    span = days / (366 if days == 366 else 365)  # capture finance_family
    return (-span + math.sqrt(span * span - (2 * span - 1) * (1 - 1 / price))) / (span - 0.5)


# Securities paying interest at maturity --------------------------------------------------------


def _values(ctx: Context, dates: tuple[Any, ...], numbers: tuple[Any, ...]) -> Any:
    """Dates as the calendar takes them, then numbers as the Analysis ToolPak does; or an error."""
    out: list[float] = []
    for v in (*(_on_calendar(d, ctx) for d in dates), *(_analysis(n, ctx) for n in numbers)):
        if isinstance(v, ErrorValue):
            return v
        out.append(v)
    return out


@function(
    "ACCRINTM", "value", "value", "value", "raw", "value", min_args=3, errors=True, category=C
)  # fmt: skip
def ACCRINTM(
    ctx: Context, issue: Any, settle: Any, rate: Any, par: Any = 1000.0, basis: Any = 0.0
) -> Any:
    """Interest accrued on a security paying it at maturity: par times rate times the years.

    An empty ``par`` (``ACCRINTM(a,b,0.05,)``) is 1000; Excel refuses a file whose call leaves it
    out altogether (capture ``bonds_more``).
    """
    if par is MISSING or par is BLANK:  # the argument written empty, not a blank cell
        par = 1000.0
    elif isinstance(par, Ref):
        par = scalar(par, ctx)
    values = _values(ctx, (issue, settle), (rate, par, basis))
    if isinstance(values, ErrorValue):
        return values
    start, end, r, p, code = values
    kind = _basis(code)
    if kind is None or start > end or r <= 0 or p <= 0:
        return NUM
    years = yearfrac(start, end, kind, ctx)
    return years if isinstance(years, ErrorValue) else p * r * years


def _maturity(
    ctx: Context, settle: Any, mature: Any, issue: Any, rate: Any, x: Any, basis: Any
) -> Any:
    """``(days issue to maturity, issue to settlement, settlement to maturity, year, rate, x)``.

    Days by the basis (30/360 for 0 and 4, actual otherwise) and a year of 360 days, or of 365
    for bases 1 and 3, as Excel counts them here (capture ``bonds_more``).
    """
    values = _values(ctx, (settle, mature, issue), (rate, x, basis))
    if isinstance(values, ErrorValue):
        return values
    s, m, i, r, x_, code = values
    kind = _basis(code)
    if kind is None or s >= m or i >= s or r < 0 or x_ < 0:
        return NUM
    points = [_ymd(math.trunc(v), ctx) for v in (i, s, m)]
    if any(p is None for p in points):
        return NUM

    def days(a: int, b: int) -> float:
        pa, pb = cast(Ymd, points[a]), cast(Ymd, points[b])
        if kind == 0:
            return float(_days360_nasd(pa, pb, ctx))
        if kind == 4:
            return float(_days360_eu(pa, pb))
        return float(math.trunc((i, s, m)[b]) - math.trunc((i, s, m)[a]))

    year = 365.0 if kind in (1, 3) else 360.0
    return days(0, 2), days(0, 1), days(1, 2), year, r, x_


@function("PRICEMAT", "value", "value", "value", "value", "value", "value", min_args=5,
          errors=True, category=C)  # fmt: skip
def PRICEMAT(ctx: Context, settle: Any, mature: Any, issue: Any, rate: Any, yld: Any,
             basis: Any = 0.0) -> Any:  # fmt: skip
    """Price per 100 of face value of a security paying interest at maturity."""
    got = _maturity(ctx, settle, mature, issue, rate, yld, basis)
    if isinstance(got, ErrorValue):
        return got
    dim, a, dsm, year, r, y = got
    return (100 + dim / year * r * 100) / (1 + dsm / year * y) - a / year * r * 100


@function("YIELDMAT", "value", "value", "value", "value", "value", "value", min_args=5,
          errors=True, category=C)  # fmt: skip
def YIELDMAT(ctx: Context, settle: Any, mature: Any, issue: Any, rate: Any, pr: Any,
             basis: Any = 0.0) -> Any:  # fmt: skip
    """Annual yield of a security paying interest at maturity, from its price."""
    got = _maturity(ctx, settle, mature, issue, rate, pr, basis)
    if isinstance(got, ErrorValue):
        return got
    dim, a, dsm, year, r, p = got
    if p <= 0:
        return NUM
    held = p / 100 + a / year * r
    return ((1 + dim / year * r) - held) / held * (year / dsm)


# French depreciation ---------------------------------------------------------------------------


def _amor(ctx: Context, args: tuple[Any, ...]) -> Any:
    """``(cost, years to the first period's end, salvage, period, rate)``, or the error."""
    cost, bought, first, salvage, period, rate, basis = args
    values = _values(ctx, (bought, first), (cost, salvage, period, rate, basis))
    if isinstance(values, ErrorValue):
        return values
    start, end, c, s, p, r, code = values
    kind = _basis(code)
    if kind is None or kind == 2 or start > end or s > c or c <= 0 or s < 0 or p < 0 or r <= 0:
        return NUM
    years = yearfrac(start, end, kind, ctx)
    if isinstance(years, ErrorValue):
        return years
    if years == 0:  # bought on the first period's end: a whole first period (capture bonds_more)
        years = 1.0
    return (c, years, s, math.trunc(p), r)


def _round(x: float) -> float:
    """Half away from zero, to a whole number."""
    return float(math.floor(abs(x) + 0.5)) * (1.0 if x >= 0 else -1.0)


@function("AMORLINC", "value", "value", "value", "value", "value", "value", "value",
          min_args=6, errors=True, category=C)  # fmt: skip
def AMORLINC(ctx: Context, *args: Any) -> Any:
    """Straight-line depreciation in the French system, the first period pro rata."""
    got = _amor(ctx, (*args, 0.0) if len(args) == 6 else args)
    if isinstance(got, ErrorValue):
        return got
    cost, years, salvage, period, rate = got
    one = cost * rate
    if one == 0:
        return NUM
    first = years * rate * cost
    full = math.trunc((cost - salvage - first) / one)
    if period == 0:
        return first
    if period <= full:
        return one
    if period == full + 1:
        return (cost - salvage) - first - one * full  # Excel's order: the last bits match
    return 0.0


@function("AMORDEGRC", "value", "value", "value", "value", "value", "value", "value",
          min_args=6, errors=True, category=C)  # fmt: skip
def AMORDEGRC(ctx: Context, *args: Any) -> Any:
    """Declining depreciation in the French system: the rate times a coefficient of the life.

    The coefficient is 1.5 for a life (1 / rate) under 5 years, under 3 too, 2 up to 6, 2.5
    above. There are ``ceil(life)`` periods, the first (0) pro rata; each takes the rate times
    what remains, rounded to a whole number, but the last two, which take half each of what
    remains before them; once what remains is below the salvage, a period takes nothing
    (capture ``bonds_more``). A life under a year is ``#NUM!``.
    """
    got = _amor(ctx, (*args, 0.0) if len(args) == 6 else args)
    if isinstance(got, ErrorValue):
        return got
    cost, years, salvage, period, rate = got
    life = 1 / rate
    if life < 1:  # a rate of 2 is #NUM! (capture empty_args); lives of 1 to 2.5 are not captured
        return NUM
    rate *= 1.5 if life < 5 else 2.0 if life <= 6 else 2.5
    periods = math.ceil(life)  # the first (pro rata) is period 0
    amount = _round(years * rate * cost)
    cost -= amount
    rest = cost - salvage
    last_two = None  # the cost at the start of the last two periods
    for n in range(1, period + 1):
        if rest < 0:
            amount = 0.0  # below the salvage: nothing more
        elif n >= periods - 2:
            last_two = cost if last_two is None else last_two
            amount = _round(last_two * 0.5) if n <= periods - 1 else 0.0
        else:
            amount = _round(rate * cost)
        rest -= amount
        cost -= amount
    return amount
