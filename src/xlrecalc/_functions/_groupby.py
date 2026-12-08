"""GROUPBY and PIVOTBY (captures ``dyn_groupby`` and ``dyn_pivotby``, Mac and Windows alike).

Rows are grouped by their keys, compared as ``UNIQUE`` compares them (text without regard to case,
the first spelling met shown); a blank key is a group of its own, shown as 0 and sorted last in
either direction. Groups are ordered field by field, ascending unless the sort order says
otherwise; sorting by a value column keeps equal values in key order. Each group's values reach
the function as a column of values; a function of two parameters (``PERCENTOF``, or a ``LAMBDA``
of two) also receives the values its result is relative to: in ``GROUPBY`` the whole column; in
``PIVOTBY`` the column's (``relative_to`` 0), the row's (1), all (2), the same row's under the
parent column (3) or the same column's under the parent row (4). A total applies the function to
every value it covers, never to the groups' results. A result that is an array, even of one
element, is ``#VALUE!``; a combination no row has is the empty text.

Headers (``field_headers``): omitted, the first row is a header when every value column has text
there and a number below; 0 none, 1 present and not shown, 2 none and generated (``Row Field 1``,
``Value 1``), 3 present and shown. Several functions (``HSTACK(SUM,COUNT)``) add a row naming them.
Totals: depth 1 a ``Total`` row (column), 0 none, a negative depth puts totals first, depth 2 adds
subtotals after each first-level group (before, when negative) and names the total ``Grand
Total``; a depth past the fields is ``#VALUE!``, as are an empty filter, a sort index of 0 or past
the columns, and fields and values of different lengths. With several value columns ``PIVOTBY``
leaves its total columns empty.

What the captures do not show is reported, not guessed (``NotImplementedFormError``): field
relationship 1 with subtotals, a value sort with several fields, generated headers for several
fields, a ``LAMBDA`` among several functions, several functions over several value columns, a
filter with headers, an empty fields or values argument (capture ``empty_args`` shows only the
first cell: an empty ``row_fields`` leaves the key column out), and the like.
"""

from __future__ import annotations

from collections.abc import Callable
from typing import Any

from xlrecalc._arrays import NotImplementedFormError
from xlrecalc._coerce import scalar, to_bool, to_number
from xlrecalc._formula import MISSING
from xlrecalc._functions._dynamic import _dense, _grid, _rows, _same_key, _sorted
from xlrecalc._functions._lambda import _NOT_ONE, _one, _shown
from xlrecalc._functions._registry import function
from xlrecalc._values import ErrorValue, Lambda, Ref

C = "lookup and reference"
VALUE = ErrorValue.VALUE
Grid = tuple[tuple[Any, ...], ...]


def _report(name: str, what: str) -> NotImplementedFormError:
    return NotImplementedFormError(f"{name} {what}")


def _table(a: Any, ctx: Any) -> Grid | ErrorValue:
    """An argument as rows of values."""
    if isinstance(a, ErrorValue):
        return a
    if type(a) is Lambda:
        return VALUE
    return _grid(_dense(_rows(a, ctx), ctx))


def _whole(v: Any, ctx: Any, name: str) -> int | ErrorValue | None:
    """An optional whole-number argument: ``None`` when omitted."""
    if v is MISSING:
        return None
    if isinstance(v, Ref):
        v = scalar(v, ctx)
    if isinstance(v, tuple):
        raise _report(name, "given an array where one number belongs")
    n = to_number(v, ctx)
    if isinstance(n, ErrorValue):
        return n
    if n != int(n):
        raise _report(name, "given a fraction where a whole number belongs")
    return int(n)


def _indexes(v: Any, ctx: Any, name: str) -> list[int] | ErrorValue | None:
    """A sort order: one whole number or a row or column of them; ``None`` when omitted."""
    if v is MISSING:
        return None
    if isinstance(v, Ref) and v.is_cell():
        v = scalar(v, ctx)
    out: list[int] = []
    for row in _grid(_dense(_rows(v, ctx), ctx)) if isinstance(v, Ref | tuple) else ((v,),):
        for x in row:
            n = to_number(x, ctx)
            if isinstance(n, ErrorValue):
                return n
            if n != int(n):
                raise _report(name, "sorted by a fraction")
            out.append(int(n))
    return out


def _functions(fn: Any, name: str) -> list[Lambda] | ErrorValue:
    """The function value, or the row of them ``HSTACK`` makes."""
    if type(fn) is Lambda:
        return [fn]
    if isinstance(fn, ErrorValue):
        return fn
    if type(fn) is tuple and len(fn) == 1 and all(type(f) is Lambda for f in fn[0]):
        if any(f.name is None for f in fn[0]):
            raise _report(name, "given a LAMBDA among several functions")
        return list(fn[0])
    return VALUE


def _relative(f: Lambda) -> bool:
    """Whether a function takes the values its result is relative to as a second argument."""
    return f.name == "PERCENTOF" if f.name is not None else f.required >= 2


def _apply(ctx: Any, f: Lambda, x: Grid, y: Grid | None) -> Any:
    args = (x, y) if y is not None and _relative(f) else (x,)
    v = ctx.ops.helper_call(f, args)
    if type(v) is tuple:  # an array, even of one element: LAMBDA(x,x) of a one-row group
        return VALUE
    v = _one(v)
    return VALUE if v is _NOT_ONE else _shown(v)


def _headers(mode: int | None, values: Grid, name: str) -> tuple[bool, bool, bool] | ErrorValue:
    """(has a header row, shows it, generates one) for ``field_headers``."""
    if mode is None:
        first = values[0]
        second = values[1] if len(values) > 1 else ()
        detected = all(isinstance(v, str) for v in first) and all(
            isinstance(v, float) for v in second
        )
        return detected, False, False
    if mode not in (0, 1, 2, 3):
        raise _report(name, f"with field_headers {mode}")
    return mode in (1, 3), mode == 3, mode == 2


def _kept(
    filter_array: Any, n: int, has_header: bool, ctx: Any, name: str
) -> list[int] | ErrorValue:
    """The data rows the filter keeps (all of them without one)."""
    start = 1 if has_header else 0
    if filter_array is MISSING:
        return list(range(start, n))
    if has_header:
        raise _report(name, "with a filter and a header row")
    grid = _table(filter_array, ctx)
    if isinstance(grid, ErrorValue):
        return grid
    if len(grid) != n or any(len(row) != 1 for row in grid):
        return VALUE
    kept = []
    for i, (v,) in enumerate(grid):
        b = to_bool(v, ctx)
        if isinstance(b, ErrorValue):
            raise _report(name, "with an error or text in its filter")
        if b:
            kept.append(i)
    return kept


class _Axis:
    """One side's grouping: the keys of each row, ordered groups and their totals.

    ``entries`` is the side in display order: ``(rows, labels, level)``, where ``level`` is the
    number of fields a subtotal keeps (the fields' count for a group, 0 for the total).
    """

    def __init__(
        self,
        fields: Grid,
        rows: list[int],
        directions: list[int],
        depth: int,
        ctx: Any,
        value_order: Callable[[list[list[int]]], list[Any]] | None = None,
        value_direction: int = 1,
    ) -> None:
        self.k = k = len(fields[0])
        platform = getattr(ctx, "platform", "windows")
        groups: dict[tuple[Any, ...], list[int]] = {}
        for i in rows:
            key = tuple(_same_key(fields[i][j], platform) for j in range(k))
            groups.setdefault(key, []).append(i)
        leaves = list(groups.values())
        keys = [([fields[g[0]][j] for g in leaves], directions[j]) for j in range(k)]
        leaves = _sorted(leaves, keys, ctx)
        if value_order is not None:
            leaves = _sorted(leaves, [(value_order(leaves), value_direction)], ctx)
        self.fields, self.platform = fields, platform
        self.entries: list[tuple[list[int], list[Any], int]] = []
        self._emit(leaves, 0, abs(depth), depth < 0)
        if depth:
            label = "Total" if abs(depth) == 1 else "Grand Total"
            total = (rows, [label] + [""] * (k - 1), 0)
            if depth < 0:
                self.entries.insert(0, total)
            else:
                self.entries.append(total)

    def _labels(self, rows: list[int], level: int) -> list[Any]:
        first = self.fields[rows[0]]
        return [_shown(first[j]) for j in range(level)] + [""] * (self.k - level)

    def _emit(self, leaves: list[list[int]], level: int, depth: int, first: bool) -> None:
        if level == self.k:
            for g in leaves:
                self.entries.append((g, self._labels(g, self.k), self.k))
            return
        runs: list[list[list[int]]] = []
        previous = None
        for g in leaves:
            key = _same_key(self.fields[g[0]][level], self.platform)
            if not runs or key != previous:
                runs.append([])
            runs[-1].append(g)
            previous = key
        for run in runs:
            if level + 1 == self.k:
                self._emit(run, level + 1, depth, first)
                continue
            shown = depth >= level + 2
            rows = [i for g in run for i in g]
            subtotal = (rows, self._labels(rows, level + 1), level + 1)
            if shown and first:
                self.entries.append(subtotal)
            self._emit(run, level + 1, depth, first)
            if shown and not first:
                self.entries.append(subtotal)

    def parent(self, entry: tuple[list[int], list[Any], int], everything: list[int]) -> list[int]:
        """The rows of an entry's parent: the same keys less the last it keeps."""
        rows, _, level = entry
        if level <= 1:
            return everything
        first = self.fields[rows[0]]
        want = [_same_key(first[j], self.platform) for j in range(level - 1)]
        return [
            i
            for i in everything
            if all(_same_key(self.fields[i][j], self.platform) == want[j] for j in range(level - 1))
        ]


def _directions(
    order: list[int] | None, k: int, width: int, name: str
) -> tuple[list[int], int | None, int] | ErrorValue:
    """Per field 1 or -1, and the value column sorted by (from 0) with its direction."""
    directions = [1] * k
    by_value: int | None = None
    value_direction = 1
    if order is None:
        return directions, None, 1
    seen: set[int] = set()
    for n in order:
        if n == 0 or abs(n) > k + width:
            return VALUE
        i = abs(n) - 1
        if i in seen:
            raise _report(name, "sorted twice by one column")
        if seen and i < max(seen):
            raise _report(name, "sorted by fields out of their order")
        seen.add(i)
        if i < k:
            directions[i] = 1 if n > 0 else -1
        else:
            if len(order) > 1 or k > 1:
                raise _report(name, "sorted by a value column with several fields or orders")
            by_value, value_direction = i - k, (1 if n > 0 else -1)
    return directions, by_value, value_direction


def _depth(v: int | None, k: int) -> int | ErrorValue:
    depth = 1 if v is None else v
    return VALUE if abs(depth) > k else depth


@function(
    "_XLFN.GROUPBY",
    "raw", "raw", "function", "raw", "raw", "raw", "raw", "raw",
    min_args=3,
    category=C,
    makes_array=True,
)  # fmt: skip
def GROUPBY(
    ctx: Any,
    row_fields: Any,
    values: Any,
    fn: Any,
    field_headers: Any = MISSING,
    total_depth: Any = MISSING,
    sort_order: Any = MISSING,
    filter_array: Any = MISSING,
    field_relationship: Any = MISSING,
) -> Any:
    """Values aggregated by the groups of ``row_fields``, with totals (module docstring)."""
    name = "GROUPBY"
    if row_fields is MISSING or values is MISSING:
        raise _report(name, "with its fields or values empty")
    fields, vals = _table(row_fields, ctx), _table(values, ctx)
    if isinstance(fields, ErrorValue):
        return fields
    if isinstance(vals, ErrorValue):
        return vals
    fns = _functions(fn, name)
    if isinstance(fns, ErrorValue):
        return fns
    if len(fields) != len(vals):
        return VALUE
    args = [_whole(a, ctx, name) for a in (field_headers, total_depth, field_relationship)]
    for a in args:
        if isinstance(a, ErrorValue):
            return a
    mode, depth_arg, relationship = args
    order = _indexes(sort_order, ctx, name)
    if isinstance(order, ErrorValue):
        return order
    heads = _headers(mode, vals, name)  # type: ignore[arg-type]
    if isinstance(heads, ErrorValue):
        return heads
    has, show, generate = heads
    k, m = len(fields[0]), len(vals[0])
    if len(fns) > 1 and m > 1:
        raise _report(name, "with several functions over several value columns")
    columns = [(j, fns[0]) for j in range(m)] if len(fns) == 1 else [(0, f) for f in fns]
    depth = _depth(depth_arg, k)  # type: ignore[arg-type]
    if isinstance(depth, ErrorValue):
        return depth
    if relationship not in (None, 0, 1):
        return VALUE
    if relationship == 1 and abs(depth) > 1:
        raise _report(name, "with field relationship 1 and subtotals")
    if k > 1 and any(_relative(f) for _, f in columns):
        raise _report(name, "with a relative function over several fields")
    rows = _kept(filter_array, len(fields), has, ctx, name)
    if isinstance(rows, ErrorValue):
        return rows
    if not rows:
        return VALUE
    sorting = _directions(order, k, len(columns), name)
    if isinstance(sorting, ErrorValue):
        return sorting
    directions, by_value, value_direction = sorting
    everything = tuple((vals[i][0],) for i in rows)

    def cell(subset: list[int], j: int, f: Lambda) -> Any:
        x = tuple((vals[i][j],) for i in subset)
        y = tuple((vals[i][j],) for i in rows) if j else everything
        return _apply(ctx, f, x, y)

    value_order = None
    if by_value is not None:
        j, f = columns[by_value]

        def value_order(leaves: list[list[int]]) -> list[Any]:
            return [cell(g, j, f) for g in leaves]

    axis = _Axis(fields, rows, directions, depth, ctx, value_order, value_direction)
    out: list[tuple[Any, ...]] = []
    if len(fns) > 1:
        out.append(tuple([""] * k + [f.name for _, f in columns]))
    if show:
        out.append(tuple(_shown(v) for v in fields[0]) + tuple(vals[0][j] for j, _ in columns))
    elif generate:
        if k > 1 or len(columns) > 1:
            raise _report(name, "generating headers for several fields or values")
        out.append(("Row Field 1", "Value 1"))
    for subset, labels, _ in axis.entries:
        out.append(tuple(labels) + tuple(cell(subset, j, f) for j, f in columns))
    return tuple(out)


@function(
    "_XLFN.PIVOTBY",
    "raw", "raw", "raw", "function", "raw", "raw", "raw", "raw", "raw", "raw", "raw",
    min_args=4,
    category=C,
    makes_array=True,
)  # fmt: skip
def PIVOTBY(
    ctx: Any,
    row_fields: Any,
    col_fields: Any,
    values: Any,
    fn: Any,
    field_headers: Any = MISSING,
    row_total_depth: Any = MISSING,
    row_sort_order: Any = MISSING,
    col_total_depth: Any = MISSING,
    col_sort_order: Any = MISSING,
    filter_array: Any = MISSING,
    relative_to: Any = MISSING,
) -> Any:
    """Values aggregated by row groups and column groups, with totals (module docstring)."""
    name = "PIVOTBY"
    if MISSING in (row_fields, col_fields, values):
        raise _report(name, "with its fields or values empty")
    rfields, cfields, vals = (_table(a, ctx) for a in (row_fields, col_fields, values))
    if isinstance(rfields, ErrorValue):
        return rfields
    if isinstance(cfields, ErrorValue):
        return cfields
    if isinstance(vals, ErrorValue):
        return vals
    fns = _functions(fn, name)
    if isinstance(fns, ErrorValue):
        return fns
    if not len(rfields) == len(cfields) == len(vals):
        return VALUE
    args = [_whole(a, ctx, name) for a in (field_headers, row_total_depth, col_total_depth)]
    args.append(_whole(relative_to, ctx, name))
    for a in args:
        if isinstance(a, ErrorValue):
            return a
    mode, rdepth_arg, cdepth_arg, relative = args
    orders = [_indexes(a, ctx, name) for a in (row_sort_order, col_sort_order)]
    for o in orders:
        if isinstance(o, ErrorValue):
            return o
    heads = _headers(mode, vals, name)  # type: ignore[arg-type]
    if isinstance(heads, ErrorValue):
        return heads
    has, show, generate = heads
    if generate:
        raise _report(name, "generating headers")
    kr, kc, m = len(rfields[0]), len(cfields[0]), len(vals[0])
    if len(fns) > 1 and m > 1:
        raise _report(name, "with several functions over several value columns")
    measures = [(j, fns[0]) for j in range(m)] if len(fns) == 1 else [(0, f) for f in fns]
    if show and (kc > 1 or len(measures) > 1):
        raise _report(name, "showing headers over several column fields or values")
    rdepth, cdepth = _depth(rdepth_arg, kr), _depth(cdepth_arg, kc)  # type: ignore[arg-type]
    if isinstance(rdepth, ErrorValue):
        return rdepth
    if isinstance(cdepth, ErrorValue):
        return cdepth
    relative = 0 if relative is None else relative
    if relative not in (0, 1, 2, 3, 4):
        return VALUE
    rows = _kept(filter_array, len(vals), has, ctx, name)
    if isinstance(rows, ErrorValue):
        return rows
    if not rows:
        return VALUE
    sorts = []
    for o, k in zip(orders, (kr, kc), strict=True):
        s = _directions(o, k, 1, name)  # type: ignore[arg-type]
        if isinstance(s, ErrorValue):
            return s
        sorts.append(s)
    if any(s[1] is not None for s in sorts) and len(measures) > 1:
        raise _report(name, "sorted by values with several value columns")
    j0, f0 = measures[0]
    in_set = set(rows)

    def cell(subset: list[int], y_rows: list[int], j: int, f: Lambda) -> Any:
        if not subset:
            return ""
        x = tuple((vals[i][j],) for i in subset)
        y = tuple((vals[i][j],) for i in y_rows)
        return _apply(ctx, f, x, y)

    def by_rows(leaves: list[list[int]]) -> list[Any]:
        return [cell(g, rows, j0, f0) for g in leaves]

    (rdir, rby, rvd), (cdir, cby, cvd) = sorts
    raxis = _Axis(rfields, rows, rdir, rdepth, ctx, by_rows if rby is not None else None, rvd)
    caxis = _Axis(cfields, rows, cdir, cdepth, ctx, by_rows if cby is not None else None, cvd)
    out: list[tuple[Any, ...]] = []
    blank = ("",) * kr
    width = len(measures)
    if show:
        out.append(blank + (_shown(cfields[0][0]),) + ("",) * (len(caxis.entries) * width - 1))
    out.extend(
        blank + tuple(e[1][level] for e in caxis.entries for _ in measures) for level in range(kc)
    )
    if len(fns) > 1:
        out.append(blank + tuple(f.name for _ in caxis.entries for _, f in measures))
    if show:
        heading = tuple(_shown(v) for v in rfields[0])
        out.append(heading + tuple(vals[0][j] for _ in caxis.entries for j, _ in measures))
    for rentry in raxis.entries:
        line = list(rentry[1])
        for centry in caxis.entries:
            cset = set(centry[0])
            for j, f in measures:
                if m > 1 and centry[2] == 0:  # several value columns: no total columns
                    line.append("")
                    continue
                subset = [i for i in rentry[0] if i in cset]
                if relative == 0:
                    y = [i for i in rows if i in cset]
                elif relative == 1:
                    y = rentry[0]
                elif relative == 2:
                    y = rows
                elif relative == 3:
                    parent = set(caxis.parent(centry, rows))
                    y = [i for i in rentry[0] if i in parent]
                else:
                    parent = set(raxis.parent(rentry, rows))
                    y = [i for i in parent if i in cset]
                line.append(cell(subset, [i for i in y if i in in_set], j, f))
        out.append(tuple(line))
    return tuple(out)
