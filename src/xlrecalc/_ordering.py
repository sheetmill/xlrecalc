"""Excel's order and equality of values, public (ARCHITECTURE.md §11.2).

``SORT`` orders numbers first (exactly, not to 15 digits), then text in the platform's order of
text (case ignored; captures ``collate_chars``, ``collate_words``, ``modern``, on the Mac and on
Windows), then logicals (FALSE before TRUE), then errors by the usual ``ERROR.TYPE`` of their
text, errors of one text tying whatever their pairs (captures ``dyn_sort``, ``sort_errors``).
Each comparison of two texts in ``_compare.compare`` is a comparison of their keys
(``COLLATIONS``), so the whole order is one key; no comparison function is needed.

Equality has two rules: ``=``'s, and the one the ``duplicateValues`` and ``uniqueValues``
conditional formats use (capture ``cf_duplicates``, Mac and Windows), which differs from ``=``:
a text that reads as a number is that number, a text spelling one of the seven legacy error
codes in their own case is that error, a text holding a wildcard matches as a pattern, and
errors are the same by their text.

A criterion is what ``COUNTIF`` and its family test each cell with (:func:`criterion`).
"""

from __future__ import annotations

import datetime as dt
import re
from collections.abc import Callable
from typing import Any, Literal

import xlformat

from xlrecalc._compare import COLLATIONS, compare, numbers_equal, utf16_units, wildcard
from xlrecalc._compare import criterion as _criterion
from xlrecalc._numtext import text_to_number
from xlrecalc._platform import resolve
from xlrecalc._values import BLANK, LEGACY, USUAL, ErrorValue, from_xlformat

__all__ = ["equal", "sort_key"]

_WILD = re.compile(r"[*?~]")


def sort_key(value: Any, *, platform: str | xlformat.Platform | None = None) -> tuple[Any, ...]:
    """A key that orders values as Excel's ``SORT`` does, ascending.

    Numbers come first, by value (exactly: ``SORT`` does not round to 15 digits as ``=`` does),
    then text in the platform's order of text, without case (``"apple"`` and ``"Apple"`` have
    one key; on Windows ``"æ"`` and ``"ae"`` too), then FALSE and TRUE, then errors by the usual
    ``ERROR.TYPE`` of their text (``#NULL!`` first, ``#N/A`` after ``#NUM!``). A blank
    (``None``) sorts after everything. ``SORT`` keeps blanks last in a descending sort as well,
    so for a descending order sort the blanks apart, or use ``(value is None, ...)`` as the
    leading part of the key.

    Values with equal keys are the ones ``SORT`` leaves in their order: sort with Python's
    ``sorted``, which is stable, to keep it.

    Args:
        value: A cell's value: a number (``float`` or ``int``), ``str``, ``bool``,
            :class:`ErrorValue` (or xlformat's ``ExcelError``) or ``None`` (a blank).
        platform: ``"windows"`` (the default) or ``"mac"``, or an ``xlformat.Platform``: whose
            order of text to use.

    Returns:
        A tuple that compares as the values sort.

    Raises:
        ValueError: ``platform`` is not one of those.
        TypeError: ``value`` is not one of those types.
    """
    name, _ = resolve(platform, None)
    v = _value(value)
    if v is BLANK:
        return (4,)
    if isinstance(v, bool):
        return (2, v)
    if isinstance(v, float):
        return (0, v)
    if isinstance(v, str):
        return (1, COLLATIONS[name](v.casefold()))
    return (3, USUAL.get(v.text, 99))


def equal(
    a: Any,
    b: Any,
    *,
    rule: Literal["=", "duplicates"] = "=",
    platform: str | xlformat.Platform | None = None,
    date1904: bool = False,
    now: dt.datetime | dt.date | None = None,
) -> bool:
    """Whether Excel takes two cells' values as equal, by ``=`` or by the duplicate rule.

    ``rule="="`` (the default) is the ``=`` operator: numbers equal to 15 significant digits,
    text without case and in the platform's folding (``"ß"`` is ``"ss"``; on Windows ``"æ"`` is
    ``"ae"``), a blank equal to 0, ``""`` and FALSE, no number equal to text or a logical. An
    error compares to nothing: ``=`` gives the error, so this is False.

    ``rule="duplicates"`` is what the ``duplicateValues`` and ``uniqueValues`` conditional
    formats use, asked of the cell holding ``a``: whether it counts the cell holding ``b`` as
    one of its kind (capture ``cf_duplicates``, Mac and Windows). Before comparing, a text that
    ``VALUE`` reads as a number is that number (``"1"``, ``" 1"``, ``"1.0"``, ``"$3"``,
    ``"300%"``, ``"1/3/1900"`` are 1, 1, 1, 3, 3, 3) and a text spelling a legacy error code in
    its own case is that error (``"#N/A"``, not ``"#n/a"`` or ``"#CALC!"``). Then numbers and
    text compare as by ``=``, logicals only with logicals (TRUE is not ``"TRUE"`` or 1), errors
    by their text (``#CALC!`` of two ``ERROR.TYPE`` numbers are the same), and a text of ``a``
    holding ``*``, ``?`` or ``~`` matches ``b`` as a ``COUNTIF`` pattern does (``"a*"`` counts
    ``"ab"``; ``"ab"`` does not count ``"a*"``; ``"a~*"`` counts ``"a*"`` and not itself).
    ``""`` counts a blank; a blank counts nothing. A text's operator is not one (``"<2"`` is the
    text). So the rule is not symmetric: Excel marks a cell as a duplicate when it counts more
    than one cell of the range, itself included, and as unique when it counts at most one; a
    blank cell is neither.

    Args:
        a: A cell's value: a number, ``str``, ``bool``, :class:`ErrorValue` (or xlformat's
            ``ExcelError``) or ``None`` (a blank).
        b: Another, the same.
        rule: ``"="`` or ``"duplicates"``.
        platform: As :func:`sort_key` takes it.
        date1904: The 1904 date system, for dates a text spells (``"duplicates"``).
        now: The clock, as :func:`evaluate` takes it: the year of a date text without one.

    Raises:
        ValueError: ``rule`` or ``platform`` is not one of those.
        TypeError: ``a`` or ``b`` is not one of those types.
    """
    name, _ = resolve(platform, None)
    x, y = _value(a), _value(b)
    if rule == "=":
        if isinstance(x, ErrorValue) or isinstance(y, ErrorValue):
            return False
        return compare(x, y, "=", platform=name) is True
    if rule != "duplicates":
        raise ValueError(f"rule must be '=' or 'duplicates', not {rule!r}")
    today = now.date() if isinstance(now, dt.datetime) else now
    x, y = _as_duplicate(x, date1904, today), _as_duplicate(y, date1904, today)
    if x is BLANK:
        return False
    if isinstance(x, ErrorValue):
        return isinstance(y, ErrorValue) and x.text == y.text
    if isinstance(x, bool) or isinstance(y, bool):
        return isinstance(x, bool) and isinstance(y, bool) and x == y
    if isinstance(x, float):
        return isinstance(y, float) and numbers_equal(x, y)
    if y is BLANK:
        return bool(x == "")
    if not isinstance(y, str):
        return False
    if _WILD.search(x):
        return wildcard(utf16_units(x)).fullmatch(utf16_units(y)) is not None
    return compare(x, y, "=", platform=name) is True


def criterion(
    criteria: Any,
    *,
    platform: str | xlformat.Platform | None = None,
    date1904: bool = False,
    now: dt.datetime | dt.date | None = None,
) -> Callable[[Any], bool]:
    """The test ``COUNTIF`` applies to each cell for ``criteria``, made once.

    ``criteria`` is what ``COUNTIF``'s second argument takes: a text with an operator (``"<>5"``,
    ``">=3"``, ``"=apple"``), a pattern (``"a*"``, ``"?b"``, ``"x~*"`` for ``x*``: ``*``, ``?``
    and ``~`` match text cells only, without case), or a plain value, a number, text, logical or
    error, as a cell holding it would give it. The returned function tells whether a cell's value
    matches, as ``COUNTIF`` counts it: a number criterion also matches a text cell ``VALUE`` reads
    as that number (``" 3"``, ``"3.0"``, ``"$3"``), and ``"<>3"`` every cell but the number; an
    ordered operator compares numbers with numbers and text with text in the platform's order;
    ``""`` matches blanks and empty text, ``"="`` blanks only, ``"<>"`` every cell but blanks
    (captures ``criteria`` and ``collate_functions``, on the Mac and on Windows).

    Args:
        criteria: The criterion, as above.
        platform: As :func:`sort_key` takes it: the order and folding of text.
        date1904: The 1904 date system, for dates the criterion or a cell's text spells.
        now: The clock, as :func:`evaluate` takes it: the year of a date text without one.

    Returns:
        A function of one cell's value (a number, ``str``, ``bool``, :class:`ErrorValue` or
        xlformat's ``ExcelError``, ``None`` for a blank) giving whether it matches; it raises
        ``TypeError`` for anything else.

    Raises:
        ValueError: ``platform`` is not one.
        TypeError: ``criteria`` is not one of those types.
    """
    name, _ = resolve(platform, None)
    today = now.date() if isinstance(now, dt.datetime) else now
    test = _criterion(_value(criteria), platform=name, date1904=date1904, today=today)

    def matches(value: Any) -> bool:
        return bool(test(_value(value)))

    return matches


def _value(v: Any) -> Any:
    """A public cell value as the package holds it; ``TypeError`` for anything else."""
    if v is None or v is BLANK:
        return BLANK
    if isinstance(v, xlformat.ExcelError):  # xlformat's error by its pair
        return from_xlformat(v)
    if isinstance(v, bool | str | ErrorValue):
        return v
    if isinstance(v, int | float):
        return float(v)
    raise TypeError(f"not a cell's value: {v!r}")


def _as_duplicate(v: Any, date1904: bool, today: dt.date | None) -> Any:
    """``v`` as the duplicate rule sees it: a number's text the number, an error's the error."""
    if not isinstance(v, str):
        return v
    if v in LEGACY:
        return ErrorValue(v)
    number = text_to_number(v, date1904=date1904, today=today)
    return v if number is None else number
