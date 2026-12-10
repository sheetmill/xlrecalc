"""A pivot field's label, value and date filters: which items each keeps (``pivot.Filter``).

The rules are Excel's at a refresh (capture ``pivot_filter``, Excel for Windows and Excel for Mac):
``pivot``'s module docstring states them; this module holds the tests, ``pivot.compute`` applies
them to the records.
"""

from __future__ import annotations

import datetime as dt
import re
from collections.abc import Callable, Sequence
from typing import Any

from xlrecalc._arith import plain_sum
from xlrecalc._compare import COLLATIONS, utf16_units, wildcard
from xlrecalc._numtext import number_to_text

LABEL_MATCHES = {
    "label_equals": ("{}", True),
    "label_does_not_equal": ("{}", False),
    "label_begins_with": ("{}*", True),
    "label_does_not_begin_with": ("{}*", False),
    "label_ends_with": ("*{}", True),
    "label_does_not_end_with": ("*{}", False),
    "label_contains": ("*{}*", True),
    "label_does_not_contain": ("*{}*", False),
}
"""Each wildcard label kind: its pattern around the criterion, whether a match keeps the item."""

LABEL_ORDERED = frozenset({
    "label_greater_than", "label_greater_than_or_equal_to", "label_less_than",
    "label_less_than_or_equal_to", "label_between", "label_not_between",
})  # fmt: skip
LABEL = frozenset(LABEL_MATCHES) | LABEL_ORDERED

VALUE_COMPARED = frozenset({
    "value_equals", "value_does_not_equal", "value_greater_than",
    "value_greater_than_or_equal_to", "value_less_than", "value_less_than_or_equal_to",
    "value_between", "value_not_between",
})  # fmt: skip
VALUE_TOP = frozenset({
    "value_top_items", "value_bottom_items", "value_top_percent", "value_bottom_percent",
    "value_top_sum", "value_bottom_sum",
})  # fmt: skip
VALUE = VALUE_COMPARED | VALUE_TOP

_MONTHS = ("january", "february", "march", "april", "may", "june", "july", "august",
           "september", "october", "november", "december")  # fmt: skip
DATE_GIVEN = frozenset({
    "date_equals", "date_does_not_equal", "date_before", "date_before_or_equal_to",
    "date_after", "date_after_or_equal_to", "date_between", "date_not_between",
})  # fmt: skip
DATE_DYNAMIC = frozenset({
    "date_tomorrow", "date_today", "date_yesterday", "date_next_week", "date_this_week",
    "date_last_week", "date_next_month", "date_this_month", "date_last_month",
    "date_next_quarter", "date_this_quarter", "date_last_quarter", "date_next_year",
    "date_this_year", "date_last_year", "date_year_to_date",
    *(f"date_quarter_{q}" for q in range(1, 5)), *(f"date_{m}" for m in _MONTHS),
})  # fmt: skip
DATE = DATE_GIVEN | DATE_DYNAMIC

KINDS = LABEL | VALUE | DATE

_NUMBER = re.compile(r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")
_WINDOWS_KEY = COLLATIONS["windows"]
_SETTLED_ON_MAC = frozenset("*?~")  # the symbols whose place the Mac's comparisons agree on


def caption(value: Any, renamed: str | None) -> str:
    """The text a label filter tests: an item's caption as Excel shows it (``(blank)``)."""
    if renamed is not None:
        return renamed
    if value is None:
        return "(blank)"
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        return number_to_text(value)
    return str(value)


def criterion_number(value: Any) -> float | None:
    """The criterion as a number when it is one or reads as one (the file keeps no type)."""
    if isinstance(value, bool):
        return None
    if isinstance(value, int | float):
        return float(value)
    if isinstance(value, str) and _NUMBER.fullmatch(value.strip()):
        return float(value)
    return None


def criterion_text(value: Any) -> str:
    """A criterion as the text a wildcard label filter matches against."""
    number = criterion_number(value) if not isinstance(value, str) else None
    return number_to_text(number) if number is not None else str(value)


def label_keeps(
    kind: str,
    value: Any,
    shown: str,
    value1: Any,
    value2: Any,
    platform: str,
    refuse: Callable[[str], Exception],
) -> bool:
    """Whether a label filter keeps the item of ``value`` shown as ``shown``.

    Wildcard kinds match the caption without case; ordered kinds compare numbers with a numeric
    criterion, and with a text criterion put numbers and the blank below every text and texts in
    Excel's order of text (Windows' word sort), without case.
    """
    if kind in LABEL_MATCHES:
        pattern, keeps = LABEL_MATCHES[kind]
        found = wildcard(utf16_units(pattern.format(criterion_text(value1)))).fullmatch(
            utf16_units(shown)
        )
        return (found is not None) == keeps
    bounds = [value1] if kind not in ("label_between", "label_not_between") else [value1, value2]
    numbers = [criterion_number(b) for b in bounds]
    if any(n is None for n in numbers) and not all(n is None for n in numbers):
        raise refuse("a label filter between a number and a text")
    is_number = isinstance(value, int | float) and not isinstance(value, bool)
    if numbers[0] is not None:  # a numeric criterion compares numeric items alone
        if not is_number:
            if kind == "label_not_between":
                raise refuse("a numeric label_not_between over an item that is not a number")
            return False
        signs = [(value > n) - (value < n) for n in numbers]
    elif value is None or is_number:  # below every text
        signs = [-1] * len(bounds)
    else:
        if platform == "mac":
            for b in bounds:
                _mac_settled(shown, str(b), refuse)
        key = _WINDOWS_KEY(shown.casefold())
        signs = []
        for b in bounds:
            other = _WINDOWS_KEY(str(b).casefold())
            signs.append((key > other) - (key < other))  # type: ignore[operator]
    s: int = signs[0]
    if kind == "label_greater_than":
        return s > 0
    if kind == "label_greater_than_or_equal_to":
        return s >= 0
    if kind == "label_less_than":
        return s < 0
    if kind == "label_less_than_or_equal_to":
        return s <= 0
    inside = s >= 0 and signs[1] <= 0
    return inside if kind == "label_between" else not inside


def _mac_settled(item: str, criterion: str, refuse: Callable[[str], Exception]) -> None:
    """Refuse a comparison on the Mac that its unknown order of symbols would decide."""
    a, b = item.casefold(), criterion.casefold()
    for text in (a, b):
        if not text.isascii() or "'" in text or "-" in text:
            raise refuse("on the Mac, a label comparison over a symbol whose order is not known")
    for x, y in zip(a, b, strict=False):
        if x != y:  # the first difference decides: two symbols other than ~ beside * or ?
            if (
                not x.isalnum()
                and not y.isalnum()
                and not ("~" in (x, y) and {x, y} <= _SETTLED_ON_MAC)
            ):
                raise refuse("on the Mac, a label comparison between two symbols")
            return


def _week_start(day: dt.date) -> dt.date:
    return day - dt.timedelta(days=(day.weekday() + 1) % 7)  # Sunday


def _months(day: dt.date) -> int:
    return day.year * 12 + day.month - 1


def _quarters(day: dt.date) -> int:
    return day.year * 4 + (day.month - 1) // 3


def date_keeps(
    kind: str, when: dt.datetime, value1: Any, value2: Any, today: dt.date, whole_day: bool
) -> bool:
    """Whether a date filter keeps a record dated ``when``.

    The comparisons with given dates are of moments; with ``whole_day`` the record's time is
    dropped first (the given dates' never are), but for before and on or after, which compare
    the moments either way. The relative kinds are of whole days, weeks Sunday to Saturday,
    calendar quarters and months; ``date_quarter_n`` and the months ignore the year.
    """
    if kind in DATE_GIVEN:
        if whole_day and kind not in ("date_before", "date_after_or_equal_to"):
            when = dt.datetime.combine(when.date(), dt.time())
        if kind == "date_equals":
            return when == value1  # type: ignore[no-any-return]
        if kind == "date_does_not_equal":
            return when != value1  # type: ignore[no-any-return]
        if kind == "date_before":
            return when < value1  # type: ignore[no-any-return]
        if kind == "date_before_or_equal_to":
            return when <= value1  # type: ignore[no-any-return]
        if kind == "date_after":
            return when > value1  # type: ignore[no-any-return]
        if kind == "date_after_or_equal_to":
            return when >= value1  # type: ignore[no-any-return]
        inside = value1 <= when <= value2
        return inside if kind == "date_between" else not inside
    d = when.date()
    day = dt.timedelta(days=1)
    if kind in ("date_tomorrow", "date_today", "date_yesterday"):
        return (
            d == today + {"date_tomorrow": day, "date_today": 0 * day, "date_yesterday": -day}[kind]
        )
    step = {"next": 1, "this": 0, "last": -1}
    parts = kind.split("_")
    if parts[-1] == "week" and parts[1] in step:
        start = _week_start(today) + 7 * step[parts[1]] * day
        return start <= d < start + 7 * day
    if parts[-1] == "month" and parts[1] in step:
        return _months(d) == _months(today) + step[parts[1]]
    if parts[-1] == "quarter" and parts[1] in step:
        return _quarters(d) == _quarters(today) + step[parts[1]]
    if parts[-1] == "year" and parts[1] in step:
        return d.year == today.year + step[parts[1]]
    if kind == "date_year_to_date":
        return dt.date(today.year, 1, 1) <= d <= today
    if kind.startswith("date_quarter_"):
        return (d.month - 1) // 3 + 1 == int(kind[-1])
    return d.month == _MONTHS.index(kind[len("date_") :]) + 1


def value_keeps(kind: str, total: float, value1: float, value2: float | None) -> bool:
    """Whether a value filter keeps an item whose total is ``total``."""
    if kind == "value_equals":
        return total == value1
    if kind == "value_does_not_equal":
        return total != value1
    if kind == "value_greater_than":
        return total > value1
    if kind == "value_greater_than_or_equal_to":
        return total >= value1
    if kind == "value_less_than":
        return total < value1
    if kind == "value_less_than_or_equal_to":
        return total <= value1
    assert value2 is not None
    inside = value1 <= total <= value2
    return inside if kind == "value_between" else not inside


def top_kept(
    totals: Sequence[tuple[int, float]],
    kind: str,
    amount: float,
    refuse: Callable[[str], Exception],
) -> set[int]:
    """The items a Top 10 filter keeps among ``totals`` (item, total), in first-seen order.

    Items: those of the ``amount`` largest (smallest) totals, every item tied with the last one
    kept. Percent and sum: from the largest (smallest), while the running total has not reached
    the target (``amount`` percent of the totals' sum, or ``amount``), at least one.
    """
    top = "_top_" in kind
    ranked = sorted(totals, key=lambda kv: -kv[1] if top else kv[1])
    if not ranked:
        return set()
    if kind.endswith("_items"):
        n = int(amount)
        if n >= len(ranked):
            return {k for k, _ in ranked}
        edge = ranked[n - 1][1]
        return {k for k, v in ranked if (v >= edge if top else v <= edge)}
    if any(v == 0 for _, v in ranked):
        raise refuse("a Top 10 filter by percent or sum over an item whose total is 0")
    if kind.endswith("_percent"):
        whole = plain_sum([v for _, v in ranked])
        if whole <= 0:
            raise refuse("a Top 10 filter by percent over a total of 0 or less")
        target = amount / 100 * whole
    else:
        target = amount
    kept: set[int] = set()
    running: list[float] = []
    for k, v in ranked:
        if (plain_sum(running) if running else 0.0) >= target:
            break
        kept.add(k)
        running.append(v)
    return kept or {ranked[0][0]}
