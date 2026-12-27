"""``GETPIVOTDATA``: a value of a pivot table's body, from its definition and its cells.

The pivot table is the one whose range holds the reference's top-left cell; its definition (xlio's
``Sheet.pivot_tables``) gives each row and column of its body as a path of items, and the value is
the cell where the requested row and column meet, as the file holds it. The pivot is not computed. A
data field is named as the table names it (``"Sum of Amount"``) or by its source field
(``"Amount"``); fields by their names, case ignored; an item by its value: a text, on Windows one of
the same capitals and on the Mac one the same character for character as ``MATCH`` has it (capture
``pivot_same_items``), a number equal to the number or a text that reads as it (``"2"`` for 2); a
group of dates by its text or by a number, a month's place in the year for one (capture
``pivot_numbers``). A row or column field not given takes the total over it. A pair naming no field
of the table, an item it lacks, or a data field it lacks, is ``#REF!`` (capture ``pivot_read``,
xlio's, both platforms). What the capture does not decide (a page field showing one item or named in
the call, data fields down the rows or beside other fields, a source field two data fields
summarize, hidden items, a field given below one not given, a blank cell) is reported.
"""

from __future__ import annotations

import datetime as dt
import math
import re
from typing import Any

from xlrecalc._coerce import Context, scalar
from xlrecalc._compare import characters, same_text, upper
from xlrecalc._functions._registry import function
from xlrecalc._numtext import text_to_number
from xlrecalc._values import BLANK, ErrorValue, Ref

REF = ErrorValue.REF
_LABEL = "GETPIVOTDATA of a pivot table the capture does not decide"
_CELL = re.compile(r"\$?([A-Z]{1,3})\$?(\d+)(?::.*)?")


def _top_left(ref: str) -> tuple[int, int] | None:
    m = _CELL.fullmatch(ref.upper())
    if m is None:
        return None
    col = 0
    for ch in m[1]:
        col = col * 26 + ord(ch) - 64
    return int(m[2]) - 1, col - 1


def _box(ref: str) -> tuple[int, int, int, int] | None:
    first, _, last = ref.partition(":")
    a, b = _top_left(first), _top_left(last or first)
    return None if a is None or b is None else (a[0], a[1], b[0], b[1])


def _same_item(item: Any, wanted: Any, ctx: Context) -> bool:
    """Whether a field's item is the one asked for.

    A number is equal to the number or a text that reads as it, a text on Windows to one of the
    same capitals, as ``UPPER`` gives them, on the Mac to one of the same characters, as ``MATCH``
    takes them (capture ``pivot_same_items``).
    """
    if isinstance(item, str):
        if not isinstance(wanted, str):
            return False
        if ctx.platform == "windows":
            return upper(item) == upper(wanted)
        return characters(item, "mac") == characters(wanted, "mac")
    if isinstance(item, bool) or isinstance(wanted, bool):
        return item is wanted
    if isinstance(item, dt.datetime):  # a date by its serial, or as the file writes it
        if isinstance(wanted, float):
            return bool(wanted == _serial(item, ctx))
        return isinstance(wanted, str) and wanted == item.isoformat(sep=" ").removesuffix(
            " 00:00:00"
        )
    if isinstance(item, float):
        if isinstance(wanted, str):
            n = text_to_number(
                wanted, ctx.quirks, date1904=ctx.date1904, today=ctx.today, region=ctx.region
            )
            return n is not None and n == item
        return isinstance(wanted, float) and wanted == item
    return False


def _serial(date: dt.datetime, ctx: Context) -> float:
    """A date's serial number in the workbook's date system."""
    base = dt.datetime(1904, 1, 1) if ctx.date1904 else dt.datetime(1899, 12, 30)
    if not ctx.date1904 and date < dt.datetime(1900, 3, 1):
        base += dt.timedelta(days=1)
    return (date - base) / dt.timedelta(days=1)


def _group_of(group: Any, wanted: float | str, ctx: Context) -> Any:
    """The label of the group of dates a number stands for; what was given where it is none.

    As Excel writes it when a cell of the table is pointed at (capture ``pivot_numbers``): a
    month's, a quarter's or a day's place, 29 February counted in every year, its fraction dropped;
    an hour, a minute or a second, from 0; a year as it is; a date in the group for groups of
    several days; ``"<"`` and ``">"`` the groups before the first date and after the last.
    """
    held = None if group is None else group.range
    if held is None or held.group_by == "range":
        return wanted
    if isinstance(wanted, str):
        return group.items[0 if wanted == "<" else -1]
    labels, number = group.items[1:-1], wanted
    place = math.trunc(number)
    if held.group_by == "years":
        return str(place) if place == number else number
    if held.group_by == "days" and held.interval > 1:
        start = _serial(held.start, ctx)
        place = math.floor((number - start) / held.interval)
    elif held.group_by not in ("hours", "minutes", "seconds"):
        place -= 1
    return labels[place] if 0 <= place < len(labels) else number


def _paths(lines: Any) -> list[tuple[str, tuple[int, ...]]]:
    """Each line of an axis: its type and its full path of item indexes."""
    out: list[tuple[str, tuple[int, ...]]] = []
    path: tuple[int, ...] = ()
    for line in lines:
        path = path[: line.repeat] + tuple(line.members)
        out.append((line.type, () if line.type == "grand" else path))
    return out


def _find(pivot: Any, data: str, pairs: list[tuple[Any, Any]], ctx: Context) -> Any:
    """The body cell (row, col) the request names, ``#REF!``, or ``None`` where undecided."""
    if pivot.data_on_rows or any(f.item is not None for f in pivot.page_fields):
        return None  # data fields down the rows, a page field showing one item: not captured

    def same(a: str, b: str) -> bool:
        return same_text(a, b, ctx.platform)

    names = [f.name for f in pivot.cache.fields]
    named = [k for k, d in enumerate(pivot.data_fields) if same(d.name, data)]
    if not named:
        named = [k for k, d in enumerate(pivot.data_fields) if same(names[d.field], data)]
    if not named:
        return REF
    if len(named) > 1:  # a source field two data fields summarize: not captured
        return None
    chosen = named[0]
    if len(pivot.data_fields) > 1 and -2 not in pivot.column_fields:
        return None
    wanted: dict[int, int] = {}
    for field, item in pairs:
        if not isinstance(field, str):
            return REF
        index = next((k for k, name in enumerate(names) if same(name, field)), -1)
        if index < 0:
            return REF
        if index in {f.field for f in pivot.page_fields}:
            return None  # a page field named: not captured
        if index not in pivot.row_fields and index not in pivot.column_fields:
            return REF
        items = pivot.fields[index].items
        if any(i.hidden or not i.show_details for i in items):
            return None
        if isinstance(item, float) or item in ("<", ">"):
            item = _group_of(pivot.cache.fields[index].group, item, ctx)
        found = [
            k for k, i in enumerate(items) if i.type == "data" and _same_item(i.value, item, ctx)
        ]
        if not found:
            return REF
        wanted[index] = found[0]
    where = []
    for fields, lines, totals in (
        (pivot.row_fields, pivot.row_items, pivot.row_grand_totals),
        (pivot.column_fields, pivot.column_items, pivot.column_grand_totals),
    ):
        if not fields:  # no field on this axis: its one line
            where.append(0)
            continue
        if fields == (-2,):  # the data fields across: the chosen one's line
            hits = [n for n, line in enumerate(lines) if line.data_field == chosen]
            if len(hits) != 1:
                return None
            where.append(hits[0])
            continue
        if -2 in fields:  # the data fields beside other fields: not captured
            return None
        given = [k for k, f in enumerate(fields) if f in wanted]
        if given != list(range(len(given))):  # a field given below one not given
            return None
        path = tuple(wanted[fields[k]] for k in given)
        if not path and not totals:
            return REF
        hits = [n for n, (kind, p) in enumerate(_paths(lines)) if p == path
                and (kind == "grand") == (not path)]  # fmt: skip
        if not hits:  # a group with no record has no line (capture pivot_numbers)
            alone = len(path) == 1 and pivot.cache.fields[fields[0]].group is not None
            return REF if alone else None
        where.append(hits[-1])  # a subtotal line after its items, where there is one
    box = _box(pivot.location.ref)
    if box is None:
        return None
    loc = pivot.location
    return box[0] + loc.first_data_row + where[0], box[1] + loc.first_data_column + where[1]


@function(
    "GETPIVOTDATA",
    "raw",
    "raw",
    "value",
    min_args=2,
    variadic=True,
    cycle=2,
    category="lookup and reference",
    status="partial",
    note="read from the pivot table's cells, not computed; what the capture does not decide (a "
    "page field showing one item or named, data fields down the rows or beside other fields, a "
    "source field two data fields summarize, hidden items, a field given below one not given, a "
    "blank cell) is reported; a group of dates is found by its text or by a number; evidence: "
    "xlio's capture pivot_read, ten calls, pivot_same_items and pivot_numbers (CAPTURING.md §1)",
)
def GETPIVOTDATA(ctx: Context, data: Any, table: Any, *pairs: Any) -> Any:
    """A value of a pivot table's body, read from its cells."""
    if not isinstance(table, Ref):
        return table if isinstance(table, ErrorValue) else REF
    if len(pairs) % 2:
        return REF
    if isinstance(data, Ref) and not pairs:  # the old form's pivot table, where it is none
        return REF
    data, *given = (scalar(v, ctx) for v in (data, *pairs))
    for v in (data, *given):
        if isinstance(v, ErrorValue):
            return v
    engine: Any = ctx
    hosts = []
    for sheet, pivot in engine.pivot_tables():
        box = _box(pivot.location.ref)
        if (
            sheet == table.sheet
            and box is not None
            and box[0] <= table.r1 <= box[2]
            and box[1] <= table.c1 <= box[3]
        ):
            hosts.append(pivot)
    if not hosts:
        return REF
    if not isinstance(data, str):
        return REF
    found = _find(hosts[0], data, list(zip(given[0::2], given[1::2], strict=True)), ctx)
    if found is None:
        return engine.unsupported(_LABEL)
    if isinstance(found, ErrorValue):
        return found
    value = engine.dynamic_ref(table.sheet, *found, *found).value(0, 0)
    if value is BLANK or value is None:
        return engine.unsupported(_LABEL)
    return value
