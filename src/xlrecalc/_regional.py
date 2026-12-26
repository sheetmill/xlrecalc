"""What formulas read of the viewer's regional settings, worked out once (ARCHITECTURE.md §4.3).

``Region`` holds what turning text into numbers and numbers into text needs of an
``xlformat.RegionalSettings`` with every field filled in: the separators, the order of a date's
parts, the names of months, the currency's place. ``region`` keeps one for each settings.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from functools import lru_cache
from typing import Final

import xlformat

__all__ = ["EN_US", "Region", "region"]

_PARTS = re.compile(r"[ymdYMD]+")
_BETWEEN = re.compile(r"[ymdYMD]([^ymdYMD]+)[ymdYMD]")


_SPACES = " \u00a0\u202f"
"""What Excel for Mac takes alike inside the half of a day (``p. m.``); Excel for Windows takes only
the one the region's own holds: an ordinary one in Mexico, U+202F in Argentina, U+00A0 in Colombia
(captures ``mexican_spaces``, ``argentine_spaces``, ``colombian_spaces``)."""


@dataclass(frozen=True, slots=True, eq=False)
class Region:
    """The regional settings as the conversions read them.

    ``order`` is the short date's (``"mdy"``, ``"dmy"``, ``"ymd"``), which a date in numbers
    follows; ``month_first`` whether the long date names the month before the day, which alone
    reads ``Jan 5, 2026``. ``dotted`` is a short date written with points: the day's number may
    then carry one before a month's name (``5. März``), and where the point is the decimal
    separator too, a time's seconds take no fraction.
    """

    settings: xlformat.RegionalSettings
    decimal: str
    thousands: str
    list_separator: str
    column_separator: str
    currency: str
    currency_first: bool
    order: str
    month_first: bool
    dotted: bool
    months: tuple[tuple[str, ...], ...]
    meridiems: dict[str, int]
    number: re.Pattern[str]
    time: re.Pattern[str]
    parts: re.Pattern[str]
    iso: re.Pattern[str]
    day_month: re.Pattern[str]
    month_year: re.Pattern[str]

    def month(self, name: str) -> int:
        """The month a name, its first letters (three at least) or its short name stands for."""
        low = name.lower()
        long, *shorts = self.months
        for short in shorts:
            if low in short:
                return short.index(low) + 1
        if len(low) < 3:
            return 0
        return next((k for k, month in enumerate(long, 1) if month.startswith(low)), 0)

    def written(self, text: str) -> str:
        """A number's text, its point the region's decimal separator."""
        return text if self.decimal == "." else text.replace(".", self.decimal, 1)

    def grouped(self, text: str) -> str:
        """A number's text with grouping commas and a point, in the region's separators."""
        if self.decimal == "." and self.thousands == ",":
            return text
        whole, point, fraction = text.partition(".")
        whole = whole.replace(",", self.thousands)
        return whole + self.decimal + fraction if point else whole


@lru_cache(maxsize=64)
def region(settings: xlformat.RegionalSettings, platform: str = "windows") -> Region:
    """The ``Region`` of settings with every field filled in, as a platform's Excel reads texts."""
    short = _unquoted(str(settings.short_date))
    order = "".join(dict.fromkeys(p[0].lower() for p in _PARTS.findall(short)))
    between = _BETWEEN.search(short)
    separator = between[1].strip() if between else ""
    long = _unquoted(str(settings.long_date)).lower()
    named = re.search(r"mmm+", long)
    day = re.search(r"(?<!d)d{1,2}(?!d)", long)
    decimal, thousands = str(settings.decimal_separator), str(settings.thousands_separator)
    shorts = [settings.short_month_names, *_written_elsewhere(settings)]
    months = (
        tuple(name.lower() for name in settings.month_names or ()),
        *(tuple(name.lower().rstrip(".") for name in names or ()) for names in shorts),
    )
    meridiems = {"am": 0, "pm": 12, "a": 0, "p": 12}  # in every region (capture date_marks)
    for k, s in enumerate(settings.am_pm or ()):
        if s:
            words = s.lower().split()
            spaces = _SPACES if platform == "mac" else ""  # beside the setting's own
            meridiems |= dict.fromkeys((s.lower(), *(b.join(words) for b in spaces)), 12 * k)
    d, t = re.escape(decimal), re.escape(thousands)
    mark = separator if len(separator) == 1 and separator not in "/-" else ""
    seps = rf" *[/\-{re.escape(mark)}] *"
    beside = rf"(?: *[/\-{re.escape(mark)}])? *"  # beside a month's name, or no mark at all
    group = rf"[1-9]\d*(?:{t}\d{{3,}})+|" if thousands else ""
    fraction = "" if separator == decimal else rf"(?:{d}\d*)?"
    spoken = "|".join(re.escape(s) for s in sorted(meridiems, key=len, reverse=True))
    dotted = separator == "."
    # One mark may close a half of the day: the decimal separator at the text's end, or the point a
    # short date is written with (captures hour_marks, german_hour_marks, spanish_spaces).
    closed = rf"(?: ?(?:{d}\Z{r'|[.]' if dotted else ''}))?"
    return Region(
        settings=settings,
        decimal=decimal,
        thousands=thousands,
        list_separator=str(settings.list_separator),
        column_separator="\\" if decimal == "," else ",",
        currency=str(settings.currency),
        currency_first=str(settings.currency_pattern).startswith("$"),
        order=order if order in ("mdy", "dmy", "ymd") else "mdy",
        month_first=named is not None and (day is None or named.start() < day.start()),
        dotted=dotted,
        months=months,
        meridiems=meridiems,
        number=re.compile(
            rf"(?P<int>{group}\d+)?(?:{d}(?P<frac>\d*))?(?:[eE](?P<exp>[+-]?\d+))?", re.ASCII
        ),
        time=re.compile(
            r"(?P<h>\d{1,4}):(?P<m>\d{1,4})"
            rf"(?::(?P<s>\d{{1,4}}{fraction}))?(?: (?P<ampm>{spoken}){closed})?"
            rf"|(?P<hour>\d{{1,2}}) (?P<half>{spoken}){closed}",
            re.ASCII | re.IGNORECASE,
        ),
        parts=re.compile(
            rf"(?P<a>\d\d?){seps}(?P<b>\d{{1,4}})(?:{seps}(?P<c>\d{{1,4}}))?", re.ASCII
        ),
        iso=re.compile(rf"(?P<y>\d{{4}}){seps}(?P<m>\d\d?){seps}(?P<d>\d\d?)", re.ASCII),
        day_month=re.compile(
            rf"(?P<d>[0-9]{{1,2}}){beside}(?P<mon>[^\W\d_]+)(?:{beside}(?P<y>[0-9]{{1,4}}))?"
        ),
        month_year=re.compile(rf"(?P<mon>[^\W\d_]+){beside}(?P<y>[0-9]{{1,4}})"),
    )


def _written_elsewhere(settings: xlformat.RegionalSettings) -> list[tuple[str, ...]]:
    """The short names of the months each platform writes in the region.

    Both read either's: ``Mrz``, Excel for Windows' March, and ``Mär``, the Mac's (capture
    ``german_text``). None for a region without a preset, or of other month names.
    """
    out = []
    for platform in ("windows", "mac"):
        try:
            preset = xlformat.RegionalSettings(settings.region).resolve(platform)
        except ValueError:
            return []
        if preset.month_names == settings.month_names and preset.short_month_names:
            out.append(preset.short_month_names)
    return out


def _unquoted(code: str) -> str:
    """A date code without its quoted texts and the marks that escape a character."""
    return re.sub(r'"[^"]*"|\\', "", code)


EN_US: Final = region(xlformat.RegionalSettings.EN_US_WINDOWS)
"""What a call without settings reads: the two platforms' en-US differ in the short date's year
alone, which no conversion reads."""
