"""A pivot table's items, lines and values when Excel refreshes it: the core subset's computation.

The subset: one source range in the workbook, row, column and page fields, sum, count, average,
max and min, compact, outline or tabular form, subtotals at the top, at the bottom or off, grand
totals on or off, items hidden, sorted by value or in their manual order, fields grouped by
ranges or periods (:class:`Grouping`; not by hand). ``compute`` takes the source as columns of
typed values and the pivot's current items, and returns what a refresh gives: each axis field's
items, the cache's shared items, the row and column lines and every value. Numbers and orders
only: the parts and the cells are the caller's (xlio writes them).

The rules, from Excel's own refreshes and builds (Excel for Mac and Excel for Windows alike),
capture ``pivot_values`` and xlio's pivot captures (``tests/captures/xlio_pivot_lines.json``):

- **Item identity.** Values are one item when they are of one type and, for text, equal letter by
  letter after each letter's simple upper case (``a``/``A``, ``i``/``I`` and the dotless i, the
  three sigmas, ``ǅ``/``Ǆ``/``ǆ``; but ``ß`` and ``ẞ``, ``İ`` and ``i``, the ohm and Kelvin signs
  and the ``ﬁ`` ligature apart, as ``"1"`` and 1, ``"TRUE"`` and TRUE, ``æ`` and ``ae``). Blanks are
  one item; empty text (``=""``) is another, a text item (capture ``pivot_blank``, built on
  Windows, refreshed on both platforms).
- **Item order.** A refresh never sorts: the items kept keep their places, an item no record has
  now stays as missing, one that returns keeps its place, and new ones are appended in the
  order the records first show them. The shared items are the records' distinct values in
  first-seen order, then the ones no record has now, in their old order. An item is shown in its
  first-seen spelling. A build (``order="build"``) sorts each axis field's items, as an ascending
  sort does: numbers by value; text by ``sort_key``'s order of text for the platform, case
  ignored, empty text first; FALSE, TRUE; errors by ``ERROR.TYPE``; dates; the blank last; items
  equal there in first-seen order. Its shared items are in first-seen order.
- **Lines.** In each axis, the fields' items in item order, missing and hidden ones left out; a
  combination no record has is no line. A ``subtotal`` line holds a parent's totals: in the rows
  at the top of its group in compact and outline form, below it when its subtotals are at the
  bottom or the form is tabular; in the columns after its group. A row parent whose totals are
  not at the top has a line of its own all the same, of kind ``item`` with empty cells (none in
  tabular form); with its subtotals off a column parent has no line. A grand total last, unless
  turned off (row grand totals on a row axis, column grand totals on a column axis with fields).
  Column lines leave the values field out: ``values`` holds each data field's.
- **Filters.** A hidden item's records, and those of a page field's items but the one chosen,
  are left out of every line and total. A refresh keeps an item hidden, and hides a field's new
  items when it has a hidden one (Excel's manual filter, which does not take new items).
- **Sum.** A cell adds its records' numbers (a date as its serial) in record order as ``SUM``
  adds a range, with Excel's cancellation snapping; text, logicals and blanks are left out;
  records holding only text give 0, only blanks (or none) an empty cell. A total adds the values
  below it, in display order, rows before columns: a row total its row's cells, a grand total
  the row totals. Any error among the records makes a value the first error in record order.
- **Count.** The records holding anything (an error included); none, an empty cell. A total
  counts its records; with a sum data field in the pivot, a total over records holding an
  error is the first error in record order. With column fields that last rule rests on one
  case (``PivotResult.unverified``).

- **Average, max, min.** A value of its records' numbers, a total too (not of the values below
  it); the first error in record order makes it that error; no number: average ``#DIV/0!``, max
  and min 0 (not captured).
- **Groups.** A grouped field's items are its groups' texts (``GroupResult.items``), each record
  in the group its value falls in (``xlrecalc._pivot_groups``: bounds, texts, membership and
  order, from the grouping captures and capture ``pivot_groups``, both platforms); the short
  date in ``<``, ``>`` and day steps' texts is the regional settings'. A source column a grouping
  reads (its base field, or a column grouped by itself) has as shared items the source's values
  anew, first seen first, as the cache holds them; a base field's own items (given in ``items``,
  or on an axis) keep their places while a record still has them, the others dropped, new ones
  after them (xlio's capture ``pivot_group``).
- **Sorted fields.** Ascending orders the items as a build does, descending the reverse, missing
  items in their place.

A calculated field, a hand-made group or another function raises ``UnsupportedError`` or is
outside what ``compute`` is told; it is the caller's to check those in the definition.
"""

from __future__ import annotations

import datetime as dt
import math
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, Literal

from xlrecalc import _pivot_groups as _grouping
from xlrecalc._ordering import sort_key
from xlrecalc._values import ErrorValue

if TYPE_CHECKING:
    import xlformat

__all__ = ["Field", "GroupResult", "Grouping", "Item", "Line", "PivotResult", "compute"]

Value = float | str | bool | ErrorValue | dt.datetime | None
"""A source cell's value as ``compute`` takes it: ``None`` for a blank, ``datetime`` for a date."""


@dataclass(frozen=True, slots=True)
class Item:
    """An axis field's item: its value, whether missing, its shared item, hidden, collapsed.

    ``missing``: no record has it now; ``shared``: its shared item's index (a grouped field's:
    into ``GroupResult.items``).

    ``value`` is the shared item it stands for, resolved (a grouped field's: its group's text).
    A hidden item's records are left out of every line and total; a refresh keeps it hidden.
    ``show_details`` false (``sd="0"``) collapses an item of an outer field: one line of kind
    ``subtotal`` holding its group's totals, no lines of its children. A refresh keeps it; new
    items come expanded, but in a months field each position keeps its old item's state.
    """

    value: Value
    missing: bool = False
    shared: int = 0
    hidden: bool = False
    show_details: bool = True


@dataclass(frozen=True, slots=True)
class Grouping:
    """How a field groups the values of a source column (``fieldGroup``, ``rangePr``).

    Attributes:
        base: The source column grouped. A field named so is that column grouped; a field of
            another name is a period Excel adds beside it (``Quarters``, ``Years``).
        by: ``"range"`` for numbers in steps; ``"seconds"``, ``"minutes"``, ``"hours"``,
            ``"days"``, ``"months"``, ``"quarters"`` or ``"years"`` for dates.
        start: The first group's start (``startNum``, ``startDate``); ``None``: the smallest
            value (``autoStart``).
        end: The last group's end (``endNum``, ``endDate``); ``None``: the largest value, a
            date's as the cache's ``maxDate`` (``autoEnd``).
        interval: The step of a range, or of days (``groupInterval``); ``None``: 1.
    """

    base: str
    by: Literal["range", "seconds", "minutes", "hours", "days", "months", "quarters", "years"]
    start: float | dt.datetime | None = None
    end: float | dt.datetime | None = None
    interval: float | None = None


@dataclass(frozen=True, slots=True)
class Field:
    """An axis field's settings.

    Attributes:
        subtotals: Its automatic subtotals are shown (``defaultSubtotal``).
        subtotal_top: A row field's subtotals are at the top of its groups (``subtotalTop``), in
            compact or outline form.
        form: ``"compact"``, ``"outline"`` or ``"tabular"`` (Excel's layout names): in tabular
            form a row parent has no line of its own, and its subtotals are below its group.
        sort: ``"manual"`` keeps the items' order; ``"ascending"`` and ``"descending"`` sort
            them by value (``sortType``), as a build orders them, or the reverse.
        grouping: How the field groups a source column, or ``None``.
    """

    subtotals: bool = True
    subtotal_top: bool = True
    form: Literal["compact", "outline", "tabular"] = "compact"
    sort: Literal["manual", "ascending", "descending"] = "manual"
    grouping: Grouping | None = None


_DEFAULT = Field()


@dataclass(frozen=True, slots=True)
class GroupResult:
    """A grouped field's groups (``groupItems``) and bounds, as a refresh or a build gives them.

    Attributes:
        items: Every group's text in the groups' order, ``<`` and ``>`` first and last.
        start: The first group's start, given or computed (``startNum``, ``startDate``).
        end: The last group's end, given or computed (``endNum``, ``endDate``).
    """

    items: tuple[str, ...]
    start: float | dt.datetime
    end: float | dt.datetime


@dataclass(frozen=True, slots=True)
class Line:
    """A row or column of the pivot: positions in each field's items, outermost first.

    ``kind`` is ``"item"`` for a line of every field, ``"subtotal"`` for a parent's (fewer
    members), ``"grand"`` for the grand total (none).
    """

    members: tuple[int, ...]
    kind: Literal["item", "subtotal", "grand"]


@dataclass(frozen=True, slots=True)
class PivotResult:
    """What a refresh gives.

    Attributes:
        items: Each axis field's items, in item order, and each grouped base field's own.
        shared_items: Each axis field's shared items, in the cache's order (a grouped field's:
            its groups' texts, or for a source column, its values), and each grouped base
            field's.
        row_lines: The rows, top to bottom.
        column_lines: The columns, left to right; one grand line without column fields.
        values: ``(row line, column line, data field)`` to its value, ``None`` for an empty cell.
        unverified: The keys of ``values`` whose rule rests on a single case.
        groups: Each grouped field's groups and bounds.
    """

    items: Mapping[str, tuple[Item, ...]]
    shared_items: Mapping[str, tuple[Value, ...]]
    row_lines: tuple[Line, ...]
    column_lines: tuple[Line, ...]
    values: Mapping[tuple[int, int, int], Value]
    unverified: frozenset[tuple[int, int, int]] = field(default_factory=frozenset)
    groups: Mapping[str, GroupResult] = field(default_factory=dict)


def identity(value: Value) -> tuple[Any, ...]:
    """The key equal for values that are one item (module docstring)."""
    if value is None:
        return ("blank",)
    if isinstance(value, bool):
        return ("bool", value)
    if isinstance(value, ErrorValue):
        return ("error", str(value))
    if isinstance(value, dt.datetime):
        return ("date", value)
    if isinstance(value, str):
        return ("text", "".join(_upper(c) for c in value))
    return ("number", float(value))


def _upper(c: str) -> str:
    u = c.upper()
    return u if len(u) == 1 else c  # simple case mapping only: ß stays ß, ﬁ stays ﬁ


def compute(
    source: Mapping[str, Sequence[Value]],
    *,
    rows: Sequence[str],
    columns: Sequence[str] = (),
    values: Sequence[tuple[str, str]],
    items: Mapping[str, Sequence[Item]] | None = None,
    shared_items: Mapping[str, Sequence[Value]] | None = None,
    date1904: bool = False,
    order: Literal["refresh", "build"] = "refresh",
    platform: str | xlformat.Platform | None = None,
    fields: Mapping[str, Field] | None = None,
    pages: Mapping[str, int | None] | None = None,
    row_grand_totals: bool = True,
    column_grand_totals: bool = True,
    regional_settings: xlformat.RegionalSettings | None = None,
) -> PivotResult:
    """A refresh or a build of a core-subset pivot table (module docstring).

    Args:
        source: The source range's columns by field name (its header), each the same length:
            the records, top to bottom.
        rows: The row fields, outermost first.
        columns: The column fields, outermost first.
        values: The data fields: ``(field, function)``, the function ``"sum"``, ``"count"``,
            ``"average"``, ``"max"`` or ``"min"``, in their order.
        items: Each axis field's items as the pivot holds them now (``Item.shared`` indexing
            ``shared_items``); a field without them has none yet, and on a refresh its items
            come in first-seen order. A grouped base field's own items may be given too.
        shared_items: Each axis field's shared items as the cache holds them now.
        date1904: The workbook's date system, for a date summed as its serial.
        order: ``"refresh"``, Excel's refresh of the pivot; ``"build"``, a new pivot as Excel
            builds it, its items sorted (module docstring), which takes neither ``items`` nor
            ``shared_items``.
        platform: The platform whose order of text a build or a sorted field sorts by
            (``sort_key``); ``None`` for the default.
        fields: Each axis field's settings (:class:`Field`); a field left out has the defaults.
        pages: The page fields, each to the position of the item it shows in its ``items``,
            or ``None`` for all of them. A page field has items and shared items as an axis
            field does.
        row_grand_totals: The rows end with a grand total (``rowGrandTotals``).
        column_grand_totals: The columns end with a grand total (``colGrandTotals``), where
            there are column fields.
        regional_settings: The settings whose short date a date group's text shows (``<``,
            ``>``, day steps); ``None`` for the platform's en-US preset.

    Raises:
        UnsupportedError: A function other than those above.
        ValueError: A field the source lacks, columns of different lengths, an unknown
            ``order``, or a build given ``items`` or ``shared_items``.
    """
    from xlrecalc._evaluate import UnsupportedError
    from xlrecalc._platform import resolve

    platform_name, regional = resolve(platform, regional_settings)
    settings = dict(fields or {})
    page_fields = dict(pages or {})
    groupings = {name: f.grouping for name, f in settings.items() if f.grouping is not None}
    bases = {g.base for g in groupings.values()} - set(groupings)
    axes = (*rows, *columns, *page_fields)
    n = None
    for name in (*axes, *(f for f, _ in values)):
        read = source.get(groupings[name].base if name in groupings else name)
        if read is None:
            raise ValueError(f"no source column named {name!r}")
        if n is None:
            n = len(read)
        elif len(read) != n:
            raise ValueError("the source's columns differ in length")
    if order not in ("refresh", "build"):
        raise ValueError(f"order is 'refresh' or 'build', not {order!r}")
    if order == "build" and (items or shared_items):
        raise ValueError("a build takes neither items nor shared_items")
    for _, function in values:
        if function not in _FUNCTIONS:
            raise UnsupportedError(f"a pivot's data field summarized by {function}")
    records = n or 0
    new_items: dict[str, tuple[Item, ...]] = {}
    new_shared: dict[str, tuple[Value, ...]] = {}
    groups: dict[str, GroupResult] = {}
    positions: dict[str, list[int]] = {}  # per field, each record's item position
    for name in axes:
        old = list((items or {}).get(name, ()))
        old_shared = list((shared_items or {}).get(name, ()))
        field = settings.get(name, _DEFAULT)
        keys_of: Sequence[Value] = source.get(name, ())
        grouped = None
        if field.grouping is not None:
            grouped = _grouping.groups(
                field.grouping, source[field.grouping.base], date1904, regional
            )
            groups[name] = grouped.result
            keys_of = grouped.column
        sort = field.sort if field.sort != "manual" else "ascending" if order == "build" else None
        new_items[name], new_shared[name], positions[name] = _field(
            keys_of, old, old_shared, platform_name, sort, grouped, name in bases
        )
    for name in groupings:  # a source column grouped by itself: the source's values anew
        if name in source:
            _, new_shared[name], _ = _field(source[name], [], [], platform_name, None, None, True)
    for name in bases:  # a grouped source column no axis shows: its own items all the same
        if name in new_items or name not in source:
            continue
        made, new_shared[name], _ = _field(
            source[name], list((items or {}).get(name, ())), [], platform_name, None, None, True
        )
        if (items or {}).get(name):
            new_items[name] = made
    keep = [
        i
        for i in range(records)
        if all(not new_items[name][positions[name][i]].hidden for name in axes)
        and all(k is None or positions[name][i] == k for name, k in page_fields.items())
    ]
    row_axis = _axis(
        rows, settings, positions, new_items, keep, rows=True, grand=row_grand_totals or not rows
    )
    col_axis = _axis(
        columns,
        settings,
        positions,
        new_items,
        keep,
        rows=False,
        grand=column_grand_totals or not columns,
    )
    has_sum = any(f == "sum" for _, f in values)
    out: dict[tuple[int, int, int], Value] = {}
    unverified: set[tuple[int, int, int]] = set()
    for d, (name, function) in enumerate(values):
        column = source[name]
        cache: dict[tuple[int, int], Value] = {}

        def value(
            r: int,
            c: int,
            d: int = d,
            column: Sequence[Value] = column,
            function: str = function,
            cache: dict[tuple[int, int], Value] = cache,
        ) -> Value:
            got = cache.get((r, c), _UNSET)
            if got is not _UNSET:
                return got  # type: ignore[return-value]
            if row_axis.empty[r] or col_axis.empty[c]:
                result: Value = None
            else:
                subset = [i for i in row_axis.records[r] if i in col_axis.sets[c]]
                if not subset:
                    result = None
                elif (row_axis.leaf(r) and col_axis.leaf(c)) or function not in ("sum", "count"):
                    result = _cell(column, subset, function, date1904)
                else:
                    error = _first_error(column, subset)
                    if error is not None and (function == "sum" or has_sum):
                        result = error
                        if function == "count" and columns:
                            unverified.add((r, c, d))
                    elif function == "count":
                        result = _count(column, subset)
                    elif not row_axis.leaf(r):
                        result = _add([value(k, c) for k in row_axis.children[r]], function)
                    else:
                        result = _add([value(r, k) for k in col_axis.children[c]], function)
            cache[(r, c)] = result
            return result

        for r in range(len(row_axis.lines)):
            for c in range(len(col_axis.lines)):
                out[(r, c, d)] = value(r, c)
    return PivotResult(
        new_items,
        new_shared,
        tuple(row_axis.lines),
        tuple(col_axis.lines),
        out,
        frozenset(unverified),
        groups,
    )


_UNSET = object()
_FUNCTIONS = frozenset({"sum", "count", "average", "max", "min"})
_RANK = {"number": 0, "text": 1, "bool": 2, "error": 3, "date": 4, "blank": 5}


def _build_key(value: Value, platform: Any) -> tuple[Any, ...]:
    """Where a build or an ascending sort puts an item (module docstring)."""
    kind = identity(value)[0]
    if kind == "blank":
        return (_RANK[kind],)
    if kind == "date":
        return (_RANK[kind], value)
    return (_RANK[kind], sort_key(value, platform=platform)[1:])


def _field(
    column: Sequence[Value],
    old: list[Item],
    old_shared: list[Value],
    platform: Any,
    sort: str | None,
    grouped: Any = None,
    base: bool = False,
) -> tuple[tuple[Item, ...], tuple[Value, ...], list[int]]:
    """A field's new items, its shared items ("Item order") and each record's item position.

    With ``sort`` (``"ascending"``, a build's order, or ``"descending"``) the items are sorted;
    a grouped field's come in its groups' order (:mod:`xlrecalc._pivot_groups`). A ``base``
    field, the source column another field groups, has the source's values anew as its shared
    items and drops an item no record has now, where any other field keeps it as missing.
    """
    first: dict[tuple[Any, ...], Value] = {}
    for v in column:
        first.setdefault(identity(v), v)
    if grouped is not None:
        shared = list(grouped.items)
        index = {identity(v): k for k, v in enumerate(shared)}
        ordered = grouped.order([item.value for item in old], shared)
        filtered = any(item.hidden for item in old)
        olds = {identity(item.value) for item in old}
        made = [
            Item(
                v,
                False,
                index[identity(v)],
                _was_hidden(old, v) or (filtered and identity(v) not in olds),
                old[k].show_details
                if grouped.positional and k < len(old)
                else _shows_details(old, v),
            )
            for k, v in enumerate(ordered)
        ]
        at = {identity(item.value): k for k, item in enumerate(made)}
        return tuple(made), tuple(shared), [at[identity(v)] for v in column]
    shared = list(first.values())
    seen = set(first)
    for v in () if base else old_shared:
        key = identity(v)
        if key not in seen:
            seen.add(key)
            shared.append(v)
    index = {identity(v): k for k, v in enumerate(shared)}
    keys: list[tuple[Any, ...]] = []
    out = []
    for item in old:
        key = identity(item.value)
        if key in keys:
            continue
        present = key in first
        if base and not present:
            continue
        keys.append(key)
        out.append(
            Item(
                first[key] if present else shared[index[key]] if key in index else item.value,
                not present,
                index.get(key, 0),
                item.hidden,
                item.show_details,
            )
        )
    filtered = any(item.hidden for item in old)  # new items join a filter's hidden ones
    for key, v in first.items():
        if key not in keys:
            keys.append(key)
            out.append(Item(v, False, index[key], filtered))
    if sort is not None:
        ranked = sorted(range(len(out)), key=lambda k: _build_key(out[k].value, platform))
        if sort == "descending":
            ranked.reverse()
        out = [out[k] for k in ranked]
        keys = [keys[k] for k in ranked]
    where = {key: k for k, key in enumerate(keys)}
    return tuple(out), tuple(shared), [where[identity(v)] for v in column]


def _shows_details(old: list[Item], value: Value) -> bool:
    key = identity(value)
    return all(item.show_details for item in old if identity(item.value) == key)


def _was_hidden(old: list[Item], value: Value) -> bool:
    key = identity(value)
    return any(item.hidden for item in old if identity(item.value) == key)


@dataclass
class _Axis:
    lines: list[Line]
    records: list[list[int]]  # per line, its records in record order
    sets: list[frozenset[int]]
    children: list[list[int]]  # per line, the lines its total adds, in display order
    empty: list[bool]  # per line, a parent's line without totals: its cells empty
    fields: int
    collapsed: frozenset[int] = frozenset()  # lines of collapsed items: values from records

    def leaf(self, k: int) -> bool:
        line = self.lines[k]
        if k in self.collapsed:
            return True
        return self.fields == 0 or (line.kind == "item" and len(line.members) == self.fields)


def _axis(
    fields: Sequence[str],
    settings: Mapping[str, Field],
    positions: Mapping[str, list[int]],
    items: Mapping[str, tuple[Item, ...]],
    keep: list[int],
    *,
    rows: bool,
    grand: bool,
) -> _Axis:
    """An axis's lines (module docstring).

    A parent's totals are above its children in the rows (compact or outline form, subtotals at
    the top), below them otherwise; none where its subtotals are off, where a row parent keeps a
    line of its own without totals (not in tabular form) and a column parent none.
    """
    if not fields:
        return _Axis([Line((), "grand")], [keep], [frozenset(keep)], [[]], [False], 0, frozenset())
    lines: list[Line] = []
    recs: list[list[int]] = []
    children: list[list[int]] = []
    empty: list[bool] = []
    whole: set[int] = set()

    def add(line: Line, subset: list[int], kids: list[int], blank: bool = False) -> int:
        lines.append(line)
        recs.append(subset)
        children.append(kids)
        empty.append(blank)
        return len(lines) - 1

    def build(level: int, prefix: tuple[int, ...], subset: list[int]) -> list[int]:
        """The lines under ``prefix`` at ``level``, in display order.

        Returns the indexes of those whose values a total above them adds.
        """
        name = fields[level]
        field = settings.get(name, _DEFAULT)
        by_item: dict[int, list[int]] = {}
        for i in subset:
            by_item.setdefault(positions[name][i], []).append(i)
        mine: list[int] = []
        for k, item in enumerate(items[name]):
            if item.missing or item.hidden or k not in by_item:
                continue
            members = (*prefix, k)
            if level + 1 == len(fields):
                mine.append(add(Line(members, "item"), by_item[k], []))
                continue
            if not item.show_details:  # collapsed: one line holding its group's totals
                folded = add(Line(members, "subtotal"), by_item[k], [])
                whole.add(folded)
                mine.append(folded)
                continue
            totals = field.subtotals
            top = rows and totals and field.subtotal_top and field.form != "tabular"
            own = rows and field.form != "tabular"  # the parent's own line
            at = None
            if own:
                at = add(Line(members, "subtotal" if top else "item"), by_item[k], [], not top)
            kids = build(level + 1, members, by_item[k])
            if top:
                assert at is not None
                children[at] = kids
                mine.append(at)
            elif totals:
                mine.append(add(Line(members, "subtotal"), by_item[k], kids))
            else:
                mine.extend(kids)
        return mine

    top = build(0, (), keep)
    if grand:
        add(Line((), "grand"), keep, top)
    return _Axis(
        lines, recs, [frozenset(r) for r in recs], children, empty, len(fields), frozenset(whole)
    )


def _number(v: Value, date1904: bool) -> float | None:
    if isinstance(v, bool) or v is None or isinstance(v, str | ErrorValue):
        return None
    if isinstance(v, dt.datetime):  # Excel's serial: before March 1900, one less (1900 a leap year)
        if date1904:
            base = dt.datetime(1904, 1, 1)
        elif v < dt.datetime(1900, 3, 1):
            base = dt.datetime(1899, 12, 31)
        else:
            base = dt.datetime(1899, 12, 30)
        return (v - base) / dt.timedelta(days=1)
    return float(v)


def _first_error(column: Sequence[Value], subset: list[int]) -> ErrorValue | None:
    for i in subset:
        if isinstance(column[i], ErrorValue):
            return column[i]  # type: ignore[return-value]
    return None


def _cell(column: Sequence[Value], subset: list[int], function: str, date1904: bool) -> Value:
    """A value of its records: their sum, count, average, max or min."""
    error = _first_error(column, subset)
    if function == "count":
        return _count(column, subset)
    if error is not None:
        return error
    if all(column[i] is None for i in subset):
        return None
    numbers = [x for i in subset if (x := _number(column[i], date1904)) is not None]
    if function == "sum":
        return _snapped_sum(numbers)
    if function == "average":
        return _snapped_sum(numbers) / len(numbers) if numbers else ErrorValue.DIV0
    if not numbers:
        return 0.0
    return max(numbers) if function == "max" else min(numbers)


def _count(column: Sequence[Value], subset: list[int]) -> Value:
    """The records holding anything, or an empty cell."""
    n = len([i for i in subset if column[i] is not None])
    return float(n) if n else None


def _add(parts: list[Value], function: str) -> Value:
    """A sum's total: its children's values added in display order, empty ones left out."""
    numbers = [p for p in parts if isinstance(p, float)]
    return _snapped_sum(numbers) if numbers else None


def _snapped_sum(values: Any) -> float:
    """Left to right, as ``SUM`` adds a range, with cancellation snapping.

    A result within 8 units of the last place of the sum before it is 0.
    """
    s = 0.0
    for v in values:
        r = s + v
        s = 0.0 if s and r and abs(r) < 8 * math.ulp(s) else r
    return s
