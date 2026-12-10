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

import xlformat

from xlrecalc._arith import plain_sum
from xlrecalc._compare import (
    COLLATIONS,
    NOTHING,
    criterion_value,
    numbers_equal,
    utf16_units,
    wildcard,
)
from xlrecalc._numtext import number_to_text, text_to_number
from xlrecalc._quirks import Quirks
from xlrecalc._values import ErrorValue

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

_FRACTION = re.compile(r"\s*(\d+)/(\d*[1-9]\d*)\s*")
_LOCALE = re.compile(r"\[\$[^\]-]*-([^\],]+)[^\]]*\]")
_HEX = re.compile(r"[0-9A-Fa-f]+")
_QUOTED = re.compile(r'"[^"]*"|\\.|\[[^\]]*\]')
_NAMED = re.compile(r"mmm|ddd|aaa", re.I)
_WINDOWS_KEY = COLLATIONS["windows"]
_SETTLED_ON_MAC = frozenset("*?~")  # the symbols whose place the Mac's comparisons agree on


def caption(value: Any, renamed: str | None) -> str:
    """An item's text with no number format: its new name, a value's text (``(blank)``)."""
    if renamed is not None:
        return renamed
    if value is None:
        return "(blank)"
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        return number_to_text(value)
    return str(value)


def shown_text(
    value: Any,
    renamed: str | None,
    number_format: str | None,
    serial: float | None,
    platform: Any,
    regional_settings: xlformat.RegionalSettings,
    *,
    date1904: bool,
    quirks: Quirks,
) -> str:
    """The text a label filter tests: the item as the pivot table shows it.

    ``serial`` is a number's value or a date's serial number, ``None`` for any other value, which
    no number format changes. In General a date shows the short date, with its time when it has
    one, and a number all its 15 digits.
    """
    if renamed is not None or serial is None:
        return caption(value, renamed)
    code = number_format or "General"
    if code.casefold() == "general":
        if not isinstance(value, dt.datetime):
            return number_to_text(serial, quirks)
        timed = value.time() != dt.time()
        code = xlformat.builtin_format(
            22 if timed else 14, platform=platform, regional_settings=regional_settings
        )
    return xlformat.format_value(
        serial,
        code,
        platform=platform,
        regional_settings=regional_settings,
        date1904=date1904,
        quirks=quirks.to_xlformat(),
    )


def foreign_names(code: str) -> bool:
    """Whether a format names its months or days in a language other than English.

    ``xlformat`` writes their names in English whatever the format's locale tag (``[$-407]``).
    """
    for tag in _LOCALE.findall(code):
        if not _HEX.fullmatch(tag):
            english = tag.lower().startswith(("en", "x-sys"))
        else:
            lcid = int(tag, 16)
            english = lcid in (0xF800, 0xF400) or lcid & 0x3FF == 9
        if not english and _NAMED.search(_QUOTED.sub("", code)):
            return True
    return False


def operand(value: Any, date1904: bool, today: dt.date, quirks: Quirks) -> Any:
    """What a criterion compares with: a number (a date's serial), a logical, an error or a text.

    A text is read as ``COUNTIF`` reads its criterion (``"30%"``, ``"1,000"``, ``"$5"``,
    ``"1/1/2025"``), but two numbers and a slash, which are a fraction here.
    """
    if not isinstance(value, str):
        return float(value) if isinstance(value, int) and not isinstance(value, bool) else value
    if m := _FRACTION.fullmatch(value):
        return float(m[1]) / float(m[2])
    return criterion_value(value, quirks, date1904, today)


def label_keeps(
    kind: str,
    value: Any,
    shown: Callable[[], str],
    value1: Any,
    value2: Any,
    platform: str,
    refuse: Callable[[str], Exception],
    date1904: bool,
    today: dt.date,
    quirks: Quirks,
    match_shown_text: bool = False,
) -> bool:
    """Whether a label filter keeps the item of ``value``, whose text ``shown`` gives.

    ``value`` is a date's serial number, a renamed item's name. The wildcard kinds match the text
    without case, but equals and does not equal compare values when the criterion reads as a
    number, a logical or an error. The ordered kinds compare values of the criterion's type; with
    a text, every item by its text, in Excel's order of text (Windows' word sort), without case.
    With ``match_shown_text`` equals matches the whole text, without wildcards.
    """
    if match_shown_text and kind == "label_equals":
        literal = re.sub(r"([*?~])", r"~\1", caption(value1, None))
        return wildcard(utf16_units(literal)).fullmatch(utf16_units(shown())) is not None
    target = operand(value1, date1904, today, quirks)
    if kind in ("label_equals", "label_does_not_equal") and not isinstance(target, str):
        equal = _compared(value, target, quirks) == 0
        if kind == "label_does_not_equal":
            return not equal
        if isinstance(target, float) and isinstance(value, str):  # "7.0" is equal to 7
            number = text_to_number(value, quirks, date1904=date1904, today=today)
            equal = number is not None and numbers_equal(number, target, quirks)
        return equal
    if kind in LABEL_MATCHES:
        pattern, keeps = LABEL_MATCHES[kind]
        text = value1 if isinstance(value1, str) else caption(value1, None)
        found = wildcard(utf16_units(pattern.format(text))).fullmatch(utf16_units(shown()))
        return (found is not None) == keeps
    targets = [target]
    if kind in ("label_between", "label_not_between"):
        targets.append(operand(value2, date1904, today, quirks))
    if any(t is NOTHING for t in targets):
        raise refuse("a label comparison with an error newer than Excel 2007's")
    signs: list[int | None] = []  # None: the item is not of the kind the bound compares
    for t in targets:
        if not isinstance(t, str):
            signs.append(_compared(value, t, quirks))
        elif isinstance(targets[0], str) or isinstance(value, str):
            signs.append(_text_sign(shown(), t, platform, refuse))
        else:
            signs.append(None)
    s = signs[0]
    if kind == "label_between":
        return s is not None and s >= 0 and signs[1] is not None and signs[1] <= 0
    if kind == "label_not_between":
        return (s is not None and s < 0) or (signs[1] is not None and signs[1] > 0)
    if s is None:
        return False
    if kind == "label_greater_than":
        return s > 0
    if kind == "label_greater_than_or_equal_to":
        return s >= 0
    return s < 0 if kind == "label_less_than" else s <= 0


def _text_sign(item: str, criterion: str, platform: str, refuse: Callable[[str], Exception]) -> int:
    if platform == "mac":
        return _mac_sign(item, criterion, refuse)
    a, b = _WINDOWS_KEY(item.casefold()), _WINDOWS_KEY(criterion.casefold())
    sign: int = (a > b) - (a < b)  # type: ignore[operator]
    return sign


def _compared(value: Any, target: Any, quirks: Quirks) -> int | None:
    """The sign of ``value`` against a number, a logical or an error; ``None`` for another type."""
    if isinstance(target, ErrorValue):
        return 0 if isinstance(value, ErrorValue) and str(value) == str(target) else None
    if isinstance(target, bool) or isinstance(value, bool):
        if isinstance(target, bool) and isinstance(value, bool):
            return value - target
        return None
    if not isinstance(target, float) or not isinstance(value, int | float):
        return None
    return 0 if numbers_equal(value, target, quirks) else 1 if value > target else -1


def _mac_sign(item: str, criterion: str, refuse: Callable[[str], Exception]) -> int:
    """The sign of two texts as Excel for Mac orders them, where the captures decide it.

    The first difference decides: letters and digits as on Windows, a symbol below both, ``-``
    too, which Windows passes over (captures ``pivot_filter``, ``pivot_number_format``). Two
    symbols other than ``~`` beside ``*`` or ``?`` are refused, as is a character beyond ASCII
    and what stands after a ``-`` or a ``'`` the two share.
    """
    a, b = item.casefold(), criterion.casefold()
    for x, y in zip(a, b, strict=False):
        if not (x.isascii() and y.isascii()) or "'" in (x, y) or x == y == "-":
            raise refuse("on the Mac, a label comparison over a symbol whose order is not known")
        if x == y:
            continue
        if x.isalnum() != y.isalnum():
            return 1 if x.isalnum() else -1
        if not x.isalnum() and not ("~" in (x, y) and {x, y} <= _SETTLED_ON_MAC):
            raise refuse("on the Mac, a label comparison between two symbols")
        left, right = _WINDOWS_KEY(x), _WINDOWS_KEY(y)
        return 1 if left > right else -1  # type: ignore[operator]
    return (len(a) > len(b)) - (len(a) < len(b))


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
