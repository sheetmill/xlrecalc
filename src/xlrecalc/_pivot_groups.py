"""A pivot field's groups: which group a value falls in, the groups' texts and their order.

Excel's grouping by ranges and by periods, the same on Excel for Mac and Excel for Windows but for
what follows the regional settings: the names of months, a day's and an hour's form and the short
date (``xlrecalc.pivot`` module docstring; en-US's below), and by hand (``by_hand``; the rules
there):

- **Bounds.** Given ones are kept. Automatic: the smallest value, with its time; the largest
  number, or for dates the latest of the values with each whole-day date taken as the next
  day's start (the latest plus one day when it is a whole day, else the latest exactly, unless
  a whole day's end on its date is later).
- **Ranges.** Groups start at ``start + k * interval`` while below ``end``; the texts are
  ``<start``, ``a-b`` for each (``b = a + interval - 1`` when every number of the field and
  ``start`` and ``interval`` are whole, the last ``max(b, end)``; otherwise ``b = a + interval``)
  and ``>`` with the last group's top. A value below ``start`` is in ``<``, above ``end`` in
  ``>``, else in group ``min(floor((v - start) / interval), n - 1)``.
- **Periods.** The texts are ``<`` and ``>`` with the bounds' short dates around: months ``Jan`` to
  ``Dec``, quarters ``Qtr1`` to ``Qtr4``, the years from the start's to the end's, the 366 days
  ``1-Jan`` to ``31-Dec``, hours ``12 AM`` to ``11 PM`` (``_hours``), minutes and seconds ``:00`` to
  ``:59``; days in steps: ``a - b`` from the start's day in steps while below ``end``, ``b`` the
  step's last day or the end's day, in the short date. A value goes to its calendar part, whatever
  the year (or its step, counted from the start's day), below ``start`` to ``<`` and above ``end``
  to ``>``.
- **Order.** A build shows the groups in their order. A refresh keeps an item whose text the
  groups still have in its place, drops one they lost and appends new ones in the groups'
  order, expanded. A months field's items are known by their groups' places in the list instead,
  so each keeps its place in the field, hidden or collapsed as it was, whatever its text now
  (capture ``german_kept_groups``, and xlio's ``pivot_autogroup``, where the first text changes).
"""

from __future__ import annotations

import datetime as dt
import math
import re
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from typing import TYPE_CHECKING, Any

import xlformat

from xlrecalc._values import ErrorValue

if TYPE_CHECKING:
    from xlrecalc.pivot import Grouping, GroupResult

MONTHS = ("Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec")
_DAY = dt.timedelta(days=1)
_PERIODS = ("seconds", "minutes", "hours", "days", "months", "quarters", "years")


@dataclass(frozen=True)
class Grouped:
    """A grouped field: each record's group text, the groups' result and the refresh order."""

    column: list[Any]
    result: GroupResult
    order: Callable[[Sequence[Any], Sequence[Any]], list[Any]]
    positional: bool = False
    """A months field: an old item is known by its group's place in the list, not by its text."""
    sortable: bool = False
    """Groups by hand: a sorted field orders them by their values (capture ``pivot_discrete``)."""

    @property
    def items(self) -> tuple[Any, ...]:
        return self.result.items


def groups(
    grouping: Grouping,
    column: Sequence[Any],
    date1904: bool,
    regional: xlformat.RegionalSettings,
    in_place: bool = False,
    platform: Any = None,
) -> Grouped:
    """The groups of ``column``'s values (module docstring).

    ``in_place``: the column's own field holds the groups, not one beside it.

    Raises:
        UnsupportedError: A value that is not a number (ranges) or a date (periods), a step
            that is not positive, or a period's step other than days'.
    """
    from xlrecalc._evaluate import UnsupportedError
    from xlrecalc.pivot import GroupResult

    by = grouping.by
    interval = 1.0 if grouping.interval is None else float(grouping.interval)
    if interval <= 0 or (by in _PERIODS and by != "days" and interval != 1):
        raise UnsupportedError(f"a pivot group's interval of {grouping.interval!r} by {by}")
    values: list[Any]
    if by == "range":
        values = [v for v in column if isinstance(v, int | float) and not isinstance(v, bool)]
    elif by in _PERIODS:
        values = [v for v in column if isinstance(v, dt.datetime)]
    else:
        raise UnsupportedError(f"a pivot grouped by {by!r}")
    rest = {type(v) for v in column if v is None or isinstance(v, str | bool | ErrorValue)}
    if len(values) + len([v for v in column if type(v) in rest]) != len(column) or (
        by != "range" and rest - {type(None)}
    ):
        raise UnsupportedError(f"a pivot's grouped field holding other values than {by} take")
    blanks = rest == {type(None)}
    if rest and not blanks and grouping.start is not None:
        raise UnsupportedError("a pivot grouped from a given start over texts, errors or logicals")
    if not values:
        raise UnsupportedError("a pivot's grouped field without values")
    texts: list[str]
    place: Callable[[Any], int]
    if by == "range":
        start = float(min(values) if grouping.start is None else grouping.start)  # type: ignore[arg-type]
        end = float(max(values) if grouping.end is None else grouping.end)  # type: ignore[arg-type]
        whole = all(float(v).is_integer() for v in values)
        ranges = _Ranges(start, end, interval, whole)
        texts, place = ranges.items(), ranges.index
    else:
        start_d = min(values) if grouping.start is None else grouping.start
        end_d = _max_date(values) if grouping.end is None else grouping.end
        if not isinstance(start_d, dt.datetime) or not isinstance(end_d, dt.datetime):
            raise UnsupportedError("a pivot's date group given a bound that is not a date")
        periods = _Periods(start_d, end_d, by, int(interval), regional, platform)
        texts, place = periods.items(), periods.index
        start, end = start_d, end_d  # type: ignore[assignment]
    if blanks and (by == "range" or in_place):  # named in the first group (pivot_group_kinds)
        texts[0] = "(blank)" if grouping.start is None else f"{texts[0]} or (blank)"
    result = GroupResult(tuple(texts), start, end)

    def order(old: Sequence[Any], new: Sequence[Any]) -> list[Any]:
        kept = [t for t in old if t in new]
        return kept + [t for t in new if t not in kept]

    first = texts[0]  # where any value but a number or a date goes
    return Grouped([first if type(v) in rest else texts[place(v)] for v in column], result, order,
                   by == "months")  # fmt: skip


def by_hand(
    grouping: Grouping,
    column: Sequence[Any],
    old_shared: Sequence[Any],
    new_shared: Sequence[Any],
) -> Grouped:
    """A field grouped by hand: each record's group, the groups after a refresh, their order.

    Each value keeps the group its old shared item had (``grouping.discrete``, by item
    identity); a value the base field did not have is a group of its own, appended to the
    groups in the base's new shared items' order. The groups are never dropped: a group no record
    has now keeps its place and its text, as a value's group keeps the spelling it had (capture
    ``pivot_discrete``, both platforms). A refresh keeps the items' order and appends new ones in
    the groups' order.

    Raises:
        ValueError: ``discrete`` not one group per old shared item, or a group past ``items``.
    """
    from xlrecalc.pivot import GroupResult, identity

    items = list(grouping.items)
    discrete = list(grouping.discrete)
    if len(discrete) != len(old_shared):
        raise ValueError(
            f"a field grouped by hand needs one group for each of the {len(old_shared)} shared"
            f" items of {grouping.base!r}, not {len(discrete)}"
        )
    if any(not 0 <= k < len(items) for k in discrete):
        raise ValueError(f"a group of {grouping.base!r} past its {len(items)} items")
    group_of = {identity(v): k for v, k in zip(old_shared, discrete, strict=True)}
    kept = {identity(v) for v in new_shared}
    gone = [k for v, k in group_of.items() if v not in kept]  # a field of dates alone drops them
    if any(identity(items[k]) not in group_of or group_of[identity(items[k])] != k for k in gone):
        from xlrecalc._evaluate import UnsupportedError

        raise UnsupportedError(
            f"a refresh dropping a grouped value of {grouping.base!r}, which removes the grouping"
        )
    if gone:  # each value's own group goes with it, the others move up
        dropped = set(gone)
        at = [k - len([g for g in gone if g < k]) for k in range(len(items))]
        items = [v for k, v in enumerate(items) if k not in dropped]
        group_of = {v: at[k] for v, k in group_of.items() if v in kept}
    for v in new_shared:
        if identity(v) not in group_of:
            group_of[identity(v)] = len(items)
            items.append(v)
    result = GroupResult(tuple(items), None, None, tuple(group_of[identity(v)] for v in new_shared))

    def order(old: Sequence[Any], new: Sequence[Any]) -> list[Any]:
        seen = {identity(v) for v in old}
        kept = [v for v in old if identity(v) in {identity(t) for t in new}]
        return kept + [v for v in new if identity(v) not in seen]

    return Grouped([items[group_of[identity(v)]] for v in column], result, order, sortable=True)


def _max_date(values: Sequence[dt.datetime]) -> dt.datetime:
    """The automatic end: each whole-day date taken as the next day's start, the latest of all.

    So the latest plus one day when it is a whole day, and a whole day's end even when a later
    time on that day is the latest (capture ``pivot_groups``: 2025-02-14 beside 2025-02-14 09:30
    ends at 2025-02-15).
    """
    return max(v + _DAY if v == dt.datetime(v.year, v.month, v.day) else v for v in values)


def _general(x: float) -> str:
    """A number as the groups' texts show it: a whole one without a point, else 15 digits."""
    return str(int(x)) if float(x).is_integer() else f"{x:.15g}"


class _Ranges:
    def __init__(self, start: float, end: float, step: float, whole: bool) -> None:
        self.start, self.end, self.step = start, end, step
        self.whole = whole and start.is_integer() and step.is_integer()
        n = 0
        while start + n * step < end:
            n += 1
        self.n = max(n, 1)

    def items(self) -> list[str]:
        a = [self.start + k * self.step for k in range(self.n)]
        if self.whole:
            tops = [x + self.step - 1 for x in a]
            tops[-1] = max(tops[-1], self.end)
        else:
            tops = [x + self.step for x in a]
        middle = [f"{_general(x)}-{_general(b)}" for x, b in zip(a, tops, strict=True)]
        top = _general(self.start + self.n * self.step)
        return [f"<{_general(self.start)}", *middle, f">{top}"]

    def index(self, v: float) -> int:
        if v < self.start:
            return 0
        if v > self.end:
            return self.n + 1
        return 1 + min(math.floor((v - self.start) / self.step), self.n - 1)


class _Periods:
    def __init__(
        self,
        start: dt.datetime,
        end: dt.datetime,
        by: str,
        interval: int,
        regional: xlformat.RegionalSettings,
        platform: Any,
    ) -> None:
        self.start, self.end, self.by, self.interval = start, end, by, interval
        self.regional, self.platform = regional, platform
        self.months = regional.short_month_names or MONTHS
        self.steps: list[dt.datetime] = []
        if by == "days" and interval > 1:
            first = dt.datetime(start.year, start.month, start.day)
            k = 0
            while first + k * interval * _DAY < end:
                self.steps.append(first + k * interval * _DAY)
                k += 1
        self.middle = self._middle()

    def _date(self, d: dt.datetime) -> str:
        return _short_date(d, str(self.regional.short_date))

    def _middle(self) -> list[str]:
        by = self.by
        if by == "months":
            return list(self.months)
        if by == "quarters":
            return [f"Qtr{i}" for i in range(1, 5)]
        if by == "years":
            return [str(y) for y in range(self.start.year, self.end.year + 1)]
        if by == "hours":
            return _hours(str(self.regional.time), self.regional.am_pm or ("AM", "PM"))
        if by in ("minutes", "seconds"):
            return [f":{i:02d}" for i in range(60)]
        if self.interval == 1:
            d0 = dt.date(2000, 1, 1)
            days = [d0 + dt.timedelta(days=i) for i in range(366)]
            code = xlformat.builtin_format(
                16, platform=self.platform, regional_settings=self.regional
            )
            if code == "d-mmm":
                return [f"{d.day}-{self.months[d.month - 1]}" for d in days]
            return [
                xlformat.format_value(
                    d, code, platform=self.platform, regional_settings=self.regional
                )
                for d in days
            ]
        last = dt.datetime(self.end.year, self.end.month, self.end.day)
        return [
            f"{self._date(a)} - {self._date(min(a + (self.interval - 1) * _DAY, last))}"
            for a in self.steps
        ]

    def items(self) -> list[str]:
        return [f"<{self._date(self.start)}", *self.middle, f">{self._date(self.end)}"]

    def index(self, v: dt.datetime) -> int:
        if v < self.start:
            return 0
        if v > self.end:
            return len(self.middle) + 1
        by = self.by
        if by == "months":
            return v.month
        if by == "quarters":
            return (v.month - 1) // 3 + 1
        if by == "years":
            return v.year - self.start.year + 1
        if by == "hours":
            return v.hour + 1
        if by == "minutes":
            return v.minute + 1
        if by == "seconds":
            return v.second + 1
        if self.interval == 1:
            return (dt.date(2000, v.month, v.day) - dt.date(2000, 1, 1)).days + 1
        first = dt.datetime(self.start.year, self.start.month, self.start.day)
        return 1 + (v - first) // (self.interval * _DAY)


_QUOTED = re.compile(r'"[^"]*"|\\.')
_HOUR = re.compile(r"h+", re.IGNORECASE)
_HALF = re.compile(r"(\s*)AM/PM(\s*)", re.IGNORECASE)


def _hours(pattern: str, halves: tuple[str, str]) -> list[str]:
    """The 24 hours in the form a time pattern of the regional settings gives its hour.

    One digit or two as the pattern has them, of 24 hours, or of 12 where it has a half of the day,
    which stands on the side and with the space it has there: ``h:mm:ss AM/PM`` gives ``12 AM``,
    ``hh:mm:ss`` ``00``, ``h:mm:ss`` ``0``.
    """
    code = _QUOTED.sub("", pattern)
    hour, half = _HOUR.search(code), _HALF.search(code)
    width = 1 if hour is None else min(len(hour[0]), 2)
    if half is None:
        return [f"{h:0{width}d}" for h in range(24)]
    before = hour is not None and half.start() < hour.start()
    out = []
    for h in range(24):
        text, name = f"{h % 12 or 12:0{width}d}", halves[h // 12]
        out.append(f"{name}{half[2]}{text}" if before else f"{text}{half[1]}{name}")
    return out


_TOKEN = re.compile(r"yyyy|yy|mm|m|dd|d|[^ymd]+", re.IGNORECASE)


def _short_date(d: dt.datetime, pattern: str) -> str:
    """``d`` in a short-date pattern of the regional settings (``m/d/yyyy``, ``m/d/yy``).

    Raises:
        UnsupportedError: A pattern with other parts than day, month and year numbers.
    """
    from xlrecalc._evaluate import UnsupportedError

    out = []
    for token in _TOKEN.findall(pattern):
        t = token.lower()
        if t == "yyyy":
            out.append(f"{d.year:04d}")
        elif t == "yy":
            out.append(f"{d.year % 100:02d}")
        elif t in ("m", "mm"):
            out.append(f"{d.month:0{len(t)}d}")
        elif t in ("d", "dd"):
            out.append(f"{d.day:0{len(t)}d}")
        elif any(c in t for c in "ymd"):
            raise UnsupportedError(f"a pivot group's short date {pattern!r}")
        else:
            out.append(token)
    if "".join(out) == "" or len("".join(_TOKEN.findall(pattern))) != len(pattern):
        raise UnsupportedError(f"a pivot group's short date {pattern!r}")
    return "".join(out)
