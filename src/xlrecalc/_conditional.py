"""A conditional format's formula, as Excel evaluates it over the range it applies to.

Excel's rules, from capture ``cf_rules`` (Excel 16.115 for Mac, ARCHITECTURE.md §11.2):

- a rule's relative references are measured from the top-left corner of the box around every
  area of its range (``sqref``), whatever the areas' order: for ``D2:D3 B4:C5`` that is B2;
- the formula is evaluated as a formula is today (a dynamic array), not as a legacy one, and a
  range or array result counts by its top-left element;
- the format applies where ``IF`` would take its true branch on that element: TRUE, a nonzero
  number, the text ``"TRUE"``; an error, FALSE, 0, other text and a blank do not;
- a rule holding an array constant or a structured reference makes Excel offer to repair the
  file: such a formula is refused.

The other rule types and a scale's stops, from captures ``cf_rule_types`` and ``cf_cfvo`` (Mac and
Windows; :meth:`ConditionalFormula.from_rule`, :meth:`ConditionalFormula.cfvo`).
"""

from __future__ import annotations

import datetime as dt
import re
import warnings
from collections.abc import Callable, Iterable, Mapping, Sequence
from contextlib import ExitStack
from typing import Any

import xlformat

from xlrecalc._coerce import to_bool
from xlrecalc._compare import Op, compare
from xlrecalc._custom import Functions
from xlrecalc._evaluate import Formula, Resolver
from xlrecalc._grammar._tokens import Kind, TokenizeError, column_number, tokenize
from xlrecalc._grammar._translate import translate
from xlrecalc._quirks import Quirks
from xlrecalc._values import BLANK, ErrorValue
from xlrecalc._workbook import FormulaError

__all__ = ["ConditionalFormula"]

_AREA = re.compile(r"\$?([A-Z]{1,3})?\$?(\d+)?(?::\$?([A-Z]{1,3})?\$?(\d+)?)?")
_MAX_ROW, _MAX_COL = 1_048_576, 16_384
_OPERATORS: dict[str, Op] = {
    "equal": "=",
    "notEqual": "<>",
    "greaterThan": ">",
    "greaterThanOrEqual": ">=",
    "lessThan": "<",
    "lessThanOrEqual": "<=",
}
_RANGES = ("between", "notBetween")
_SPELLED = {
    "equal": "equal", "not_equal": "notEqual", "greater_than": "greaterThan",
    "greater_than_or_equal": "greaterThanOrEqual", "less_than": "lessThan",
    "less_than_or_equal": "lessThanOrEqual", "between": "between", "not_between": "notBetween",
}  # fmt: skip
""":meth:`ConditionalFormula.cell_is`'s operators, each with the file's spelling of it."""
_DEPRECATED = {file: name for name, file in _SPELLED.items() if file != name}
_FORMULA_TYPES = (
    "containsText", "notContainsText", "beginsWith", "endsWith",
    "containsBlanks", "notContainsBlanks", "containsErrors", "notContainsErrors",
)  # fmt: skip
"""The rule types whose stored formula decides (capture ``cf_rule_types``)."""
_PERIODS = {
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
"""Each ``timePeriod`` as a formula of the cell (``{c}``): what Excel shows, whatever formula the
rule stores (capture ``cf_rule_types``: weeks from Sunday, a time of day its date, only numbers
dates)."""
_STATISTICS = (
    "top10", "aboveAverage", "duplicateValues", "uniqueValues", "colorScale", "dataBar", "iconSet",
)  # fmt: skip


def _areas(sqref: str) -> list[tuple[int, int, int, int]]:
    """Each area of a ``sqref`` as 1-based (row1, col1, row2, col2); a whole column or row whole."""
    areas = []
    for text in sqref.upper().split():
        m = _AREA.fullmatch(text)
        c1, r1, c2, r2 = m.groups() if m else (None, None, None, None)
        if ":" not in text:
            c2, r2 = c1, r1
            whole = bool(c1 and r1)  # one cell
        else:  # a range, a whole column (C:C) or a whole row (2:2)
            whole = bool((c1 and c2) or (r1 and r2)) and bool(c1) == bool(c2)
            whole = whole and bool(r1) == bool(r2)
        if not whole:
            raise ValueError(f"not a range a conditional format applies to: {sqref!r}")
        row1, row2 = (int(r1), int(r2)) if r1 and r2 else (1, _MAX_ROW)
        col1, col2 = (column_number(c1), column_number(c2)) if c1 and c2 else (1, _MAX_COL)
        areas.append((min(row1, row2), min(col1, col2), max(row1, row2), max(col1, col2)))
    if not areas:
        raise ValueError("a conditional format applies to at least one cell")
    return areas


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rem = divmod(col - 1, 26)
        out = chr(65 + rem) + out
    return out


def _cell(ref: str) -> tuple[int, int]:
    m = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?(\d+)", ref)
    if m is None:
        raise ValueError(f"not a cell: {ref!r}")
    return int(m[2]), column_number(m[1].upper())


def _refused(text: str) -> str | None:
    """Why Excel refuses a file whose rule holds this formula, if it does (capture ``cf_rules``)."""
    try:
        tokens = tokenize(text[1:] if text.startswith("=") else text)
    except TokenizeError:
        return None  # Formula.parse reports it
    for token in tokens:
        if token.kind is Kind.ARRAY_OPEN:
            return "an array constant"
        if token.kind is Kind.STRUCTURED:
            return "a structured reference"
    return None


def _first(value: Any) -> Any:
    """The top-left element of a range or array result; a blank as ``BLANK``."""
    while isinstance(value, tuple):
        value = value[0] if value else BLANK
    return BLANK if value is None else value


class ConditionalFormula:
    """A conditional format's rule over a range: where Excel shows its format.

    Made with :meth:`parse` (an ``expression`` rule's formula), :meth:`cell_is` (a ``cellIs``
    rule's operator and bounds) or :meth:`from_rule` (any rule a formula or a date decides), from
    the rule as a file stores it, then asked cell by cell with :meth:`applies`. Relative
    references are measured from :attr:`anchor`, the top-left corner of the box around every
    area of :attr:`sqref` (capture ``cf_rules``).

    One rule is used from one thread at a time.
    """

    def __init__(
        self,
        sqref: str,
        formulas: tuple[Formula, ...],
        operator: str | None,
        error_applies: bool = False,
    ) -> None:
        self.sqref = sqref
        """The range the rule applies to, as given."""
        self._areas = _areas(sqref)
        row = min(a[0] for a in self._areas)
        col = min(a[1] for a in self._areas)
        self.anchor = f"{_letters(col)}{row}"
        """The cell the rule's relative references are measured from."""
        self._formulas = formulas
        self._error_applies = error_applies
        self._stop = False
        self.operator = operator
        """A ``cellIs`` rule's operator as the file spells it (``notEqual``), or ``None``."""
        self._own = (
            Formula.parse(self.anchor, sheet=formulas[0].sheet, origin=self.anchor)
            if operator
            else None
        )

    @classmethod
    def parse(
        cls,
        formula: str,
        *,
        sqref: str,
        sheet: str | None = None,
        quirks: Quirks | None = None,
        platform: str | xlformat.Platform | None = None,
        regional_settings: xlformat.RegionalSettings | None = None,
        functions: Functions | None = None,
    ) -> ConditionalFormula:
        """An expression rule: the format applies where the formula is true.

        Args:
            formula: The rule's formula in file form, as a file stores it (``A2>2``), or as
                typed, starting with ``=``.
            sqref: The range the rule applies to, as the file stores it: areas separated by
                spaces (``D2:D3 B4:C5``), a whole column (``C:C``) or row (``2:2``) allowed.
            sheet: The name of the sheet the rule is on, if references name it.
            quirks: Departures from Excel's behavior, as in :func:`load`.
            platform: As :meth:`Formula.parse` takes it.
            regional_settings: As :meth:`Formula.parse` takes it.
            functions: As :meth:`Formula.parse` takes it.

        Raises:
            FormulaError: The formula is not well formed, or holds what Excel refuses in a rule
                (an array constant, a structured reference: Excel offers to repair such a file).
            ValueError: ``sqref`` is not a range.
        """
        rule = _rule_formula(formula, sqref, sheet, quirks, platform, regional_settings, functions)
        return cls(sqref, (rule,), None)

    @classmethod
    def cell_is(
        cls,
        operator: str,
        formulas: Sequence[str],
        *,
        sqref: str,
        sheet: str | None = None,
        quirks: Quirks | None = None,
        platform: str | xlformat.Platform | None = None,
        regional_settings: xlformat.RegionalSettings | None = None,
        functions: Functions | None = None,
    ) -> ConditionalFormula:
        """A ``cellIs`` rule: the format applies where the cell's value compares as stated.

        The comparison is Excel's operators' (numbers before text before logicals, text without
        case; capture ``cf_rules``: every operator, over numbers and over text, numbers as text,
        TRUE and a blank against number and text bounds). ``"between"`` and ``"not_between"``
        take their two bounds in either order (4 and 2 is 2 and 4).

        Args:
            operator: ``"equal"``, ``"not_equal"``, ``"greater_than"``,
                ``"greater_than_or_equal"``, ``"less_than"``, ``"less_than_or_equal"`` (one
                bound), ``"between"``, ``"not_between"`` (two). The file's spellings
                (``notEqual``, ``greaterThan``...) are deprecated here and will be removed in
                1.0; :meth:`from_rule` takes them, as the file stores them.
            formulas: The bounds' formulas, as :meth:`parse` takes one.
            sqref: The range, as :meth:`parse` takes it.
            sheet: As :meth:`parse` takes it.
            quirks: As :meth:`parse` takes it.
            platform: As :meth:`parse` takes it.
            regional_settings: As :meth:`parse` takes it.
            functions: As :meth:`parse` takes it.

        Raises:
            ValueError: An operator not listed, or the wrong number of bounds for it.
            FormulaError: As :meth:`parse`.
        """
        if operator in _DEPRECATED:
            warnings.warn(
                f"ConditionalFormula.cell_is({operator!r}) is deprecated and will be removed in "
                f"1.0: use {_DEPRECATED[operator]!r} (from_rule takes the file's spelling)",
                DeprecationWarning,
                stacklevel=2,
            )
        elif operator in _SPELLED:
            operator = _SPELLED[operator]
        else:
            raise ValueError(f"not a cellIs operator: {operator!r}")
        return cls._cell_is(
            operator, formulas, sqref=sqref, sheet=sheet, quirks=quirks, platform=platform,
            regional_settings=regional_settings,
            functions=functions,
        )  # fmt: skip

    @classmethod
    def _cell_is(
        cls,
        operator: str,
        formulas: Sequence[str],
        *,
        sqref: str,
        sheet: str | None,
        quirks: Quirks | None,
        platform: str | xlformat.Platform | None,
        regional_settings: xlformat.RegionalSettings | None,
        functions: Functions | None = None,
    ) -> ConditionalFormula:
        """A ``cellIs`` rule from the operator as the file spells it."""
        count = 2 if operator in _RANGES else 1 if operator in _OPERATORS else 0
        if not count:
            raise ValueError(f"not a cellIs operator: {operator!r}")
        if len(formulas) != count:
            raise ValueError(f"{operator} takes {count} formula(s), not {len(formulas)}")
        parsed = tuple(
            _rule_formula(f, sqref, sheet, quirks, platform, regional_settings, functions)
            for f in formulas
        )
        return cls(sqref, parsed, operator)

    @classmethod
    def from_rule(
        cls,
        rule_type: str,
        formulas: Sequence[str] = (),
        *,
        sqref: str,
        text: str | None = None,
        operator: str | None = None,
        time_period: str | None = None,
        sheet: str | None = None,
        quirks: Quirks | None = None,
        platform: str | xlformat.Platform | None = None,
        regional_settings: xlformat.RegionalSettings | None = None,
        functions: Functions | None = None,
    ) -> ConditionalFormula:
        """Any rule whose formula or date decides it, from its type and attributes as stored.

        What Excel shows for each type (capture ``cf_rule_types``, Mac and Windows: each type
        over numbers, text, a logical, a number as text, spaces, empty text, a blank and errors,
        once with the formula Excel writes and once with it edited):

        - ``expression`` and ``cellIs``: as :meth:`parse` and :meth:`cell_is`;
        - ``containsText``, ``notContainsText``, ``beginsWith``, ``endsWith``,
          ``containsBlanks``, ``containsErrors``, ``notContainsErrors``: the stored formula, as
          :meth:`parse` evaluates it, whatever ``text`` holds (a formula ``TRUE`` marks every
          cell, one searching for other text follows that text);
        - ``notContainsBlanks``: the stored formula too, except that a result that is an error
          applies the format (the formula Excel writes, ``LEN(TRIM(A1))>0``, gives an error on
          an error cell, and Excel marks it);
        - ``timePeriod``: the period alone, by the clock :meth:`applies` is given; the stored
          formula is ignored (``TRUE`` and ``FALSE`` mark the same cells). A cell is in the
          period when it holds a number whose day (its integer part) is: ``today``,
          ``yesterday``, ``tomorrow``; ``last7Days``, today and the six days before;
          ``thisWeek``, ``lastWeek``, ``nextWeek``, weeks from Sunday to Saturday;
          ``thisMonth``, ``lastMonth``, ``nextMonth``. Text, logicals, blanks and errors never
          are.

        The statistics (``top10``, ``aboveAverage``, ``duplicateValues``, ``uniqueValues``)
        and the scales, bars and icon sets depend on the whole range: :func:`sort_key` and
        :func:`equal` give Excel's order and equality for them, and :meth:`cfvo` a stop's
        formula.

        Args:
            rule_type: The rule's ``type`` as the file stores it.
            formulas: Its formulas, as :meth:`parse` takes one: one for ``expression`` and the
                text, blank and error types, the bounds for ``cellIs``, none needed for
                ``timePeriod``.
            sqref: The range, as :meth:`parse` takes it.
            text: The text attribute of a text type, as stored (Excel does not read it).
            operator: ``cellIs``'s operator as the file stores it (``equal``, ``notEqual``,
                ``greaterThan``, ``greaterThanOrEqual``, ``lessThan``, ``lessThanOrEqual``,
                ``between``, ``notBetween``), and the text types' own, as stored, not read.
            time_period: ``timePeriod``'s period, one of those above.
            sheet: As :meth:`parse` takes it.
            quirks: As :meth:`parse` takes it.
            platform: As :meth:`parse` takes it.
            regional_settings: As :meth:`parse` takes it.
            functions: As :meth:`parse` takes it.

        Raises:
            ValueError: A type not listed, a statistic, a period not listed, or the wrong number
                of formulas for the type.
            FormulaError: As :meth:`parse`.
        """
        del text  # stored beside the formula; Excel follows the formula
        if rule_type == "cellIs":
            return cls._cell_is(
                operator or "", formulas, sqref=sqref, sheet=sheet, quirks=quirks,
                platform=platform, regional_settings=regional_settings, functions=functions,
            )  # fmt: skip
        if rule_type == "timePeriod":
            if time_period not in _PERIODS:
                raise ValueError(f"not a timePeriod: {time_period!r}")
            areas = _areas(sqref)
            anchor = f"{_letters(min(a[1] for a in areas))}{min(a[0] for a in areas)}"
            formula = _PERIODS[time_period].replace("{c}", anchor)
            rule = _rule_formula(
                formula, sqref, sheet, quirks, platform, regional_settings, functions
            )
            return cls(sqref, (rule,), None)
        if rule_type in _STATISTICS:
            raise ValueError(
                f"{rule_type} depends on the whole range, not a formula: see sort_key and equal"
            )
        if rule_type != "expression" and rule_type not in _FORMULA_TYPES:
            raise ValueError(f"not a conditional format's rule type: {rule_type!r}")
        if len(formulas) != 1:
            raise ValueError(f"{rule_type} takes one formula, not {len(formulas)}")
        rule = _rule_formula(
            formulas[0], sqref, sheet, quirks, platform, regional_settings, functions
        )
        return cls(sqref, (rule,), None, error_applies=rule_type == "notContainsBlanks")

    @classmethod
    def cfvo(
        cls,
        text: str,
        *,
        sqref: str,
        sheet: str | None = None,
        quirks: Quirks | None = None,
        platform: str | xlformat.Platform | None = None,
        regional_settings: xlformat.RegionalSettings | None = None,
        functions: Functions | None = None,
    ) -> ConditionalFormula:
        """A color scale's, data bar's or icon set's stop given by a formula: one value a rule.

        A ``cfvo`` of type ``formula``, and one of type ``num``, ``percent`` or ``percentile``
        whose value is a formula, as the file stores it (``$A$1``, ``AVERAGE($B$2:$K$2)``).
        Excel evaluates it once for the whole rule, at A1, with relative references measured
        from :attr:`anchor` and wrapping at the sheet's edges: ``B5`` in a rule over ``B5:K5``
        reads A1, ``C5`` reads B1, and ``B5`` in a rule over ``D5:K5`` reads ``XFC1`` (capture
        ``cf_cfvo``, Mac and Windows). Ask it with :meth:`value`.

        Args:
            text: The ``cfvo``'s ``val``, as the file stores it, or as typed, starting with
                ``=``.
            sqref: The rule's range, as :meth:`parse` takes it.
            sheet: As :meth:`parse` takes it.
            quirks: As :meth:`parse` takes it.
            platform: As :meth:`parse` takes it.
            regional_settings: As :meth:`parse` takes it.
            functions: As :meth:`parse` takes it.

        Raises:
            FormulaError: As :meth:`parse`.
            ValueError: ``sqref`` is not a range.
        """
        reason = _refused(text)
        if reason is not None:
            raise FormulaError(
                f"a conditional format's formula holding {reason}: Excel offers to repair such "
                f"a file (capture cf_rules): {text!r}"
            )
        areas = _areas(sqref)
        row, col = min(a[0] for a in areas), min(a[1] for a in areas)
        body = text[1:] if text.startswith("=") else text
        moved = translate(body, row - 1, col - 1, 0, 0, wrap=True)
        formula = Formula.parse(
            moved,
            sheet=sheet,
            origin="A1",
            quirks=quirks,
            platform=platform,
            regional_settings=regional_settings,
            functions=functions,
        )
        made = cls(sqref, (formula,), None)
        made._stop = True
        return made

    def value(
        self,
        values: Mapping[str, Any] | None = None,
        *,
        resolver: Resolver | None = None,
        names: Mapping[str, Any] | None = None,
        date1904: bool = False,
        now: dt.datetime | None = None,
    ) -> float | None:
        """A stop's value (made with :meth:`cfvo`): the number its formula gives, or ``None``.

        Cell values and names as :meth:`applies` takes them. A range's result counts by its
        top-left element, and a blank as 0. A text or an error result is ``None``: Excel draws
        no scale (capture ``cf_cfvo``: ``"300"``, ``NA()``); a logical is ``None`` too, which
        no capture shows. What a ``percent`` or ``percentile`` stop does with the value is the
        stop type's own: the capture shows ``percent`` taking it as given, and ``percentile``
        taking a reference's value (``$A$5`` holding 50) but drawing a formula with an operator
        (``25+25``, ``$A$1/10``) as its lowest value, on both platforms.

        Raises:
            TypeError: The rule was not made with :meth:`cfvo`.
            UnsupportedError: The formula uses a function or form this package does not compute.
        """
        if not self._stop:
            raise TypeError("value() is a stop's (ConditionalFormula.cfvo); ask a rule applies()")
        got = _first(
            self._formulas[0].evaluate(
                values, resolver=resolver, at="A1", names=names, date1904=date1904, now=now
            )
        )
        if got is BLANK:
            return 0.0
        if isinstance(got, float) and not isinstance(got, bool):
            return got
        return None

    def applies(
        self,
        at: str,
        values: Mapping[str, Any] | None = None,
        *,
        resolver: Resolver | None = None,
        names: Mapping[str, Any] | None = None,
        date1904: bool = False,
        now: dt.datetime | None = None,
    ) -> bool:
        """Whether Excel shows the rule's format in a cell of its range.

        The formula is evaluated at the cell, as :meth:`Formula.evaluate` evaluates it: cell
        values from ``values``, then from ``resolver``; ``names`` as there. The format applies
        where ``IF`` would take its true branch on the result's top-left element: TRUE, a
        nonzero number or the text ``"TRUE"``. An error, FALSE, 0, other text or a blank shows
        no format, so this is False.

        Args:
            at: The cell (``"D3"``), one of the range's.
            values: As :func:`evaluate` takes them.
            resolver: As :func:`evaluate` takes it.
            names: As :func:`evaluate` takes them: a number keeps all its digits.
            date1904: The 1904 date system.
            now: The clock, as :func:`evaluate` takes it.

        Raises:
            ValueError: ``at`` is not a cell of the range.
            TypeError: It is a stop (made with :meth:`cfvo`): ask its :meth:`value`.
            UnsupportedError: The formula uses a function or form this package does not compute.
        """
        self._position(at)

        def result(formula: Formula) -> Any:
            got = formula.evaluate(
                values, resolver=resolver, at=at, names=names, date1904=date1904, now=now
            )
            return _first(got)

        return self._decide(result)

    def applies_many(
        self,
        cells: Iterable[str],
        values: Mapping[str, Any] | None = None,
        *,
        resolver: Resolver | None = None,
        names: Mapping[str, Any] | None = None,
        date1904: bool = False,
        now: dt.datetime | None = None,
    ) -> list[bool]:
        """:meth:`applies` for each of ``cells``, in order: one ``bool`` a cell.

        The same answers as asking :meth:`applies` cell by cell, at the cost of one: the given
        values are loaded once, each range the formula reads is asked of ``resolver`` once for
        the whole call, and the clock is read once, so every cell sees one moment, as one
        calculation in Excel does (capture ``clock_marks``). The values and the resolver's
        answers must not change during the call.

        Args:
            cells: The cells (``"D3"``), each one of the range's.
            values: As :meth:`applies` takes them.
            resolver: As :meth:`applies` takes it.
            names: As :meth:`applies` takes them.
            date1904: The 1904 date system.
            now: The clock, as :meth:`applies` takes it; ``None`` reads the system's once.

        Raises:
            ValueError: A cell is not one of the range's.
            TypeError: It is a stop (made with :meth:`cfvo`).
            UnsupportedError: The formula uses a function or form this package does not compute.
        """
        if self._stop:
            raise TypeError(
                "applies_many() is a rule's; ask a stop (ConditionalFormula.cfvo) value()"
            )
        positions = [self._position(at) for at in cells]
        moment = dt.datetime.now() if now is None else now
        formulas = [*self._formulas, *((self._own,) if self._own is not None else ())]
        with ExitStack() as stack:
            runners = {
                id(f): stack.enter_context(f._prepared(values, resolver, names, date1904, moment))
                for f in formulas
            }
            out = []
            for row, col in positions:

                def result(formula: Formula, row: int = row, col: int = col) -> Any:
                    return _first(runners[id(formula)](row - 1, col - 1))

                out.append(self._decide(result))
            return out

    def _position(self, at: str) -> tuple[int, int]:
        """``at`` as (row, column) from 1, checked against the range."""
        if self._stop:
            raise TypeError("applies() is a rule's; ask a stop (ConditionalFormula.cfvo) value()")
        row, col = _cell(at)
        if not any(r1 <= row <= r2 and c1 <= col <= c2 for r1, c1, r2, c2 in self._areas):
            raise ValueError(f"{at} is not in the range {self.sqref}")
        return row, col

    def _decide(self, result: Callable[[Formula], Any]) -> bool:
        """Whether the format applies, given each formula's top-left result at the cell."""
        if self._own is None:
            got = result(self._formulas[0])
            if isinstance(got, ErrorValue):
                return self._error_applies
            return to_bool(got, None) is True  # type: ignore[arg-type]
        platform = self._formulas[0]._engine.platform  # the rule's, as its formulas were parsed
        own = result(self._own)
        bounds = [result(f) for f in self._formulas]
        if isinstance(own, ErrorValue) or any(isinstance(b, ErrorValue) for b in bounds):
            return False
        if self.operator in _RANGES:
            low, high = bounds
            if compare(low, high, ">", platform=platform) is True:
                low, high = high, low
            inside = (
                compare(own, low, ">=", platform=platform) is True
                and compare(own, high, "<=", platform=platform) is True
            )
            return inside if self.operator == "between" else not inside
        return compare(own, bounds[0], _OPERATORS[self.operator or ""], platform=platform) is True


def _rule_formula(
    text: str,
    sqref: str,
    sheet: str | None,
    quirks: Quirks | None,
    platform: str | xlformat.Platform | None,
    regional_settings: xlformat.RegionalSettings | None,
    functions: Functions | None,
) -> Formula:
    reason = _refused(text)
    if reason is not None:
        raise FormulaError(
            f"a conditional format's formula holding {reason}: Excel offers to repair such a "
            f"file (capture cf_rules): {text!r}"
        )
    areas = _areas(sqref)
    anchor = f"{_letters(min(a[1] for a in areas))}{min(a[0] for a in areas)}"
    return Formula.parse(
        text,
        sheet=sheet,
        origin=anchor,
        quirks=quirks,
        platform=platform,
        regional_settings=regional_settings,
        functions=functions,
    )
