"""A pivot table's items, lines and values when Excel refreshes it: the core subset's computation.

The core subset: one source range in the workbook, row and column fields, sum and count, compact
layout, no grouping, no filters, items in their manual order. ``compute`` takes the source as
columns of typed values and the pivot's current items, and returns what a refresh gives: each
axis field's items, the cache's shared items, the row and column lines and every value. Numbers
and orders only: the parts and the cells are the caller's (xlio writes them).

The rules, from Excel's own refreshes and builds (Excel for Mac and Excel for Windows alike) and
capture ``pivot_values``:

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
- **Lines.** In each axis, the fields' items in item order, missing ones left out; a parent's
  line before its children's lines in the rows (compact layout) and after them in the columns;
  a combination no record has is no line; a grand total last.
- **Sum.** A cell adds its records' numbers (a date as its serial) in record order as ``SUM``
  adds a range, with Excel's cancellation snapping; text, logicals and blanks are left out;
  records holding only text give 0, only blanks (or none) an empty cell. A total adds the values
  below it, in display order, rows before columns: a row total its row's cells, a grand total
  the row totals. Any error among the records makes a value the first error in record order.
- **Count.** The records holding anything (an error included); none, an empty cell. A total
  counts its records; with a sum data field in the pivot, a total over records holding an
  error is the first error in record order. With column fields that last rule rests on one
  case (``PivotResult.unverified``).

A grouped field, a sorted field (``sortType``), a calculated field or a function other than sum
and count is outside the subset, and so raises ``UnsupportedError``; it is the caller's to check
those in the definition.
"""

from __future__ import annotations

import datetime as dt
import math
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, field
from typing import TYPE_CHECKING, Any, Literal

from xlrecalc._ordering import sort_key
from xlrecalc._values import ErrorValue

if TYPE_CHECKING:
    import xlformat

__all__ = ["Item", "Line", "PivotResult", "compute"]

Value = float | str | bool | ErrorValue | dt.datetime | None
"""A source cell's value as ``compute`` takes it: ``None`` for a blank, ``datetime`` for a date."""


@dataclass(frozen=True, slots=True)
class Item:
    """An axis field's item: its value, whether no record has it now, its shared item's index.

    ``value`` is the shared item it stands for, resolved.
    """

    value: Value
    missing: bool = False
    shared: int = 0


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
        items: Each axis field's items, in item order.
        shared_items: Each axis field's shared items, in the cache's order.
        row_lines: The rows, top to bottom.
        column_lines: The columns, left to right; one grand line without column fields.
        values: ``(row line, column line, data field)`` to its value, ``None`` for an empty cell.
        unverified: The keys of ``values`` whose rule rests on a single case.
    """

    items: Mapping[str, tuple[Item, ...]]
    shared_items: Mapping[str, tuple[Value, ...]]
    row_lines: tuple[Line, ...]
    column_lines: tuple[Line, ...]
    values: Mapping[tuple[int, int, int], Value]
    unverified: frozenset[tuple[int, int, int]] = field(default_factory=frozenset)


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
) -> PivotResult:
    """A refresh or a build of a core-subset pivot table (module docstring).

    Args:
        source: The source range's columns by field name (its header), each the same length:
            the records, top to bottom.
        rows: The row fields, outermost first.
        columns: The column fields, outermost first.
        values: The data fields: ``(field, "sum" or "count")``, in their order.
        items: Each axis field's items as the pivot holds them now (``Item.shared`` indexing
            ``shared_items``); a field without them has none yet, and on a refresh its items
            come in first-seen order.
        shared_items: Each axis field's shared items as the cache holds them now.
        date1904: The workbook's date system, for a date summed as its serial.
        order: ``"refresh"``, Excel's refresh of the pivot; ``"build"``, a new pivot as Excel
            builds it, its items sorted (module docstring), which takes neither ``items`` nor
            ``shared_items``.
        platform: The platform whose order of text a build sorts by (``sort_key``); ``None``
            for the default.

    Raises:
        UnsupportedError: A function other than sum and count.
        ValueError: A field the source lacks, columns of different lengths, an unknown
            ``order``, or a build given ``items`` or ``shared_items``.
    """
    from xlrecalc._evaluate import UnsupportedError

    n = None
    for name in (*rows, *columns, *(f for f, _ in values)):
        if name not in source:
            raise ValueError(f"no source column named {name!r}")
        if n is None:
            n = len(source[name])
        elif len(source[name]) != n:
            raise ValueError("the source's columns differ in length")
    if order not in ("refresh", "build"):
        raise ValueError(f"order is 'refresh' or 'build', not {order!r}")
    if order == "build" and (items or shared_items):
        raise ValueError("a build takes neither items nor shared_items")
    for _, function in values:
        if function not in ("sum", "count"):
            raise UnsupportedError(f"a pivot's data field summarized by {function}")
    records = n or 0
    new_items: dict[str, tuple[Item, ...]] = {}
    new_shared: dict[str, tuple[Value, ...]] = {}
    positions: dict[str, list[int]] = {}  # per field, each record's item position
    for name in (*rows, *columns):
        old = list((items or {}).get(name, ()))
        old_shared = list((shared_items or {}).get(name, ()))
        new_items[name], new_shared[name], positions[name] = _field(
            source[name], old, old_shared, platform if order == "build" else _REFRESH
        )
    has_sum = any(f == "sum" for _, f in values)
    row_axis = _axis(rows, positions, new_items, records, first=True)
    col_axis = _axis(columns, positions, new_items, records, first=False)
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
            subset = [i for i in row_axis.records[r] if i in col_axis.sets[c]]
            if not subset:
                result: Value = None
            elif row_axis.leaf(r) and col_axis.leaf(c):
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
    )


_UNSET = object()


_REFRESH = object()
_RANK = {"number": 0, "text": 1, "bool": 2, "error": 3, "date": 4, "blank": 5}


def _build_key(value: Value, platform: Any) -> tuple[Any, ...]:
    """Where a build puts an item (module docstring)."""
    kind = identity(value)[0]
    if kind == "blank":
        return (_RANK[kind],)
    if kind == "date":
        return (_RANK[kind], value)
    return (_RANK[kind], sort_key(value, platform=platform)[1:])


def _field(
    column: Sequence[Value], old: list[Item], old_shared: list[Value], platform: Any = _REFRESH
) -> tuple[tuple[Item, ...], tuple[Value, ...], list[int]]:
    """A field's new items, its shared items ("Item order") and each record's item position.

    With ``platform`` (a build), the items are sorted by ``_build_key``.
    """
    first: dict[tuple[Any, ...], Value] = {}
    for v in column:
        first.setdefault(identity(v), v)
    shared: list[Value] = list(first.values())
    seen = set(first)
    for v in old_shared:
        key = identity(v)
        if key not in seen:
            seen.add(key)
            shared.append(v)
    index = {identity(v): k for k, v in enumerate(shared)}
    keys: list[tuple[Any, ...]] = []
    out: list[Item] = []
    for item in old:
        key = identity(item.value)
        if key in keys:
            continue
        keys.append(key)
        present = key in first
        out.append(
            Item(
                first[key] if present else shared[index[key]] if key in index else item.value,
                not present,
                index.get(key, 0),
            )
        )
    for key, v in first.items():
        if key not in keys:
            keys.append(key)
            out.append(Item(v, False, index[key]))
    if platform is not _REFRESH:
        ranked = sorted(range(len(out)), key=lambda k: _build_key(out[k].value, platform))
        out = [out[k] for k in ranked]
        keys = [keys[k] for k in ranked]
    where = {key: k for k, key in enumerate(keys)}
    return tuple(out), tuple(shared), [where[identity(v)] for v in column]


@dataclass
class _Axis:
    lines: list[Line]
    records: list[list[int]]  # per line, its records in record order
    sets: list[frozenset[int]]
    children: list[list[int]]  # per line, the lines its total adds, in display order
    fields: int

    def leaf(self, k: int) -> bool:
        return self.fields == 0 or self.lines[k].kind == "item"


def _axis(
    fields: Sequence[str],
    positions: Mapping[str, list[int]],
    items: Mapping[str, tuple[Item, ...]],
    records: int,
    *,
    first: bool,
) -> _Axis:
    """An axis's lines: parents before their children in the rows (``first``), after in columns."""
    everything = list(range(records))
    if not fields:
        return _Axis([Line((), "grand")], [everything], [frozenset(everything)], [[]], 0)
    lines: list[Line] = []
    recs: list[list[int]] = []
    children: list[list[int]] = []

    def add(line: Line, subset: list[int], kids: list[int]) -> int:
        lines.append(line)
        recs.append(subset)
        children.append(kids)
        return len(lines) - 1

    def build(level: int, prefix: tuple[int, ...], subset: list[int]) -> list[int]:
        """The lines under ``prefix`` at ``level``, in display order; their indexes."""
        name = fields[level]
        by_item: dict[int, list[int]] = {}
        for i in subset:
            by_item.setdefault(positions[name][i], []).append(i)
        mine: list[int] = []
        for k, item in enumerate(items[name]):
            if item.missing or k not in by_item:
                continue
            members = (*prefix, k)
            if level + 1 == len(fields):
                mine.append(add(Line(members, "item"), by_item[k], []))
            elif first:  # rows: the parent's line first
                at = add(Line(members, "subtotal"), by_item[k], [])
                children[at] = build(level + 1, members, by_item[k])
                mine.append(at)
            else:  # columns: the parent's total after its children
                kids = build(level + 1, members, by_item[k])
                mine.append(add(Line(members, "subtotal"), by_item[k], kids))
        return mine

    top = build(0, (), everything)
    lines.append(Line((), "grand"))
    recs.append(everything)
    children.append(top)
    return _Axis(lines, recs, [frozenset(r) for r in recs], children, len(fields))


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
    """A cell of one row item and one column item: its records' sum or count."""
    error = _first_error(column, subset)
    if function == "count":
        return _count(column, subset)
    if error is not None:
        return error
    if all(column[i] is None for i in subset):
        return None
    return _snapped_sum(x for i in subset if (x := _number(column[i], date1904)) is not None)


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
