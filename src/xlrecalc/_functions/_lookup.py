"""Lookup and reference functions: VLOOKUP, HLOOKUP, MATCH, INDEX, CHOOSE, ROW(S), COLUMN(S).

Exact lookups compare as ``lookup_equal`` does (kinds first, text without case, numbers
exactly) and accept wildcards in text (``*``, ``?``, ``~``). Approximate lookups search a sorted
range by bisection over the values of the lookup value's kind, as Excel's does.
"""

from __future__ import annotations

import math
import re
from typing import Any

from xlrecalc._arrays import NotImplementedFormError, Padded, check_area
from xlrecalc._coerce import Context, scalar, to_number, to_text
from xlrecalc._compare import compare, lookup_equal, same_text, wildcard
from xlrecalc._formula import MISSING
from xlrecalc._functions._registry import function
from xlrecalc._store import MAX_COL, MAX_ROW
from xlrecalc._values import BLANK, ErrorValue, Ref

NA, VALUE, REF = ErrorValue.NA, ErrorValue.VALUE, ErrorValue.REF
L = "lookup and reference"
_WILD = re.compile(r"[*?~]")


class _PaddedLine:
    """A padded array's single column as (position, value): its rows, then the fill.

    Searches read it without making the million entries: an exact one tests the fill once, at
    its first position; a bisection indexes into the fill's run (``_Run``).
    """

    def __init__(self, padded: Padded) -> None:
        self.head = [(i, row[0]) for i, row in enumerate(padded.head)]
        self.rows, self.fill = padded.rows, padded.fill


class _Run:
    """The candidates of a bisection: a list, then ``count`` entries of one value from ``start``."""

    def __init__(self, first: list[tuple[int, Any]], start: int, count: int, value: Any) -> None:
        self.first, self.start, self.count, self.value = first, start, count, value

    def __len__(self) -> int:
        return len(self.first) + self.count

    def __getitem__(self, k: int) -> tuple[int, Any]:
        n = len(self.first)
        return self.first[k] if k < n else (self.start + k - n, self.value)


def _exact(lookup: Any, cells: Any, platform: str) -> int | None:
    """The first position holding the value. A blank never matches, so only cells are visited."""
    if type(cells) is _PaddedLine:  # the fill's first position is the only one that can be first
        found = _exact(lookup, cells.head, platform)
        if found is None and cells.rows > len(cells.head):
            found = _exact(lookup, [(len(cells.head), cells.fill)], platform)
        return found
    if isinstance(lookup, str) and _WILD.search(lookup):
        matches = wildcard(lookup, platform)
        for i, v in cells:
            if isinstance(v, str) and matches(v):
                return int(i)
        return None
    for i, v in cells:
        if lookup_equal(lookup, v, platform):
            return int(i)
    return None


def _kind(v: Any) -> int:
    if isinstance(v, bool):
        return 2
    if isinstance(v, str):
        return 1
    if isinstance(v, float):
        return 0
    return -1


def _approximate(lookup: Any, cells: Any, descending: bool, ctx: Context) -> int | None:
    """Last position whose value is <= lookup (>= when descending), by bisection.

    It bisects the cells of the lookup value's type: a blank is never one. A cell equal to the
    lookup value ends it, and the result is the last of the run of equal cells it starts,
    the first when descending (capture ``argument_forms``: in unsorted data, and among equal
    values sorted descending, this finds other cells than a search for the last ``<=``).
    """
    kind = _kind(lookup)
    candidates: Any
    if type(cells) is _PaddedLine:
        first = [cell for cell in cells.head if _kind(cell[1]) == kind]
        count = cells.rows - len(cells.head) if _kind(cells.fill) == kind else 0
        candidates = _Run(first, len(cells.head), count, cells.fill)
    else:
        candidates = [cell for cell in cells if _kind(cell[1]) == kind]
    lo, hi, found = 0, len(candidates) - 1, None
    while lo <= hi:
        mid = (lo + hi) // 2
        i, v = candidates[mid]
        if compare(v, lookup, "=", ctx.quirks, ctx.text_order) is True:  # Excel stops here
            return int(candidates[_run_end(candidates, mid, -1 if descending else 1, v, ctx)][0])
        order = compare(v, lookup, ">=" if descending else "<=", ctx.quirks, ctx.text_order)
        if order is True:
            found = i
            lo = mid + 1
        else:
            hi = mid - 1
    return found


def _run_end(candidates: Any, k: int, step: int, lookup: Any, ctx: Context) -> int:
    """The last candidate equal to ``lookup`` going from ``k`` by ``step``, a fill crossed whole.

    Equal as the comparison orders them, on the platform (``ss`` and ``ß`` on Windows: capture
    ``collate_functions``).
    """
    n = len(candidates)
    while 0 <= k + step < n:
        if type(candidates) is _Run and min(k, k + step) >= len(candidates.first):
            k = n - 1 if step > 0 else len(candidates.first)  # every entry of a fill is equal
            continue
        if compare(candidates[k + step][1], lookup, "=", ctx.quirks, ctx.text_order) is not True:
            break
        k += step
    return k


class _Grid:
    """An array as a range: ``rows``, ``columns``, ``value(row, col)`` (ARCHITECTURE.md §7.7)."""

    def __init__(self, array: tuple[tuple[Any, ...], ...]) -> None:
        self.array = array
        self.rows = len(array)
        self.columns = len(array[0]) if array else 0

    def value(self, row: int, col: int) -> Any:
        return self.array[row][col]


class _PaddedGrid:
    """A padded array as a range: ``rows``, ``columns``, ``value(row, col)``."""

    def __init__(self, padded: Padded) -> None:
        self.padded = padded
        self.rows, self.columns = padded.rows, padded.cols

    def value(self, row: int, col: int) -> Any:
        head = self.padded.head
        return head[row][col] if row < len(head) else self.padded.fill


def _line(ref: Ref | _Grid | _PaddedGrid, horizontal: bool) -> Any:
    """A range's first row or column as (position, value), blanks left out (§7.7)."""
    if isinstance(ref, _PaddedGrid) and not horizontal:
        return _PaddedLine(ref.padded)
    if isinstance(ref, Ref):
        last_row, last_col = (ref.r1, ref.c2) if horizontal else (ref.r2, ref.c1)
        line = Ref(ref.source, ref.sheet, ref.r1, ref.c1, last_row, last_col)
        return [(c if horizontal else r, v) for r, c, v in line.cells()]
    if horizontal:
        return [(c, ref.value(0, c)) for c in range(ref.columns)]
    return [(r, ref.value(r, 0)) for r in range(ref.rows)]


def _walked(ref: Ref | _Grid, horizontal: bool) -> Any:
    """``_line`` read as far as a search goes.

    An exact search stops at its match and depends only on the cells before it, so a formula
    below the match is not circular (capture ``index_range``).
    """
    if not isinstance(ref, Ref):
        return _line(ref, horizontal)
    last_row, last_col = (ref.r1, ref.c2) if horizontal else (ref.r2, ref.c1)
    line = Ref(ref.source, ref.sheet, ref.r1, ref.c1, last_row, last_col)
    return ((c if horizontal else r, v) for r, c, v in line.walk())


def _exact_walked(lookup: Any, ref: Ref | _Grid, horizontal: bool, platform: str) -> int | None:
    """``_exact`` over ``_walked``: the first position holding the value.

    A source that compares its cells itself (``first_equal``: the store, read without
    evaluating) gives the first match in the order ``walk`` reaches the cells; any other is
    walked cell by cell.
    """
    if isinstance(ref, Ref) and not (isinstance(lookup, str) and _WILD.search(lookup)):
        first_equal = getattr(ref.source, "first_equal", None)
        if first_equal is not None:
            last_row, last_col = (ref.r1, ref.c2) if horizontal else (ref.r2, ref.c1)
            found = first_equal(ref.sheet, ref.r1, ref.c1, last_row, last_col, lookup, platform)
            if found is None:
                return None
            if found is not False:
                r, c = found
                return int(c - ref.c1 if horizontal else r - ref.r1)
    return _exact(lookup, _walked(ref, horizontal), platform)


def _lookup_value(lookup: Any, ctx: Context) -> Any:
    v = scalar(lookup, ctx)
    return 0.0 if v is BLANK else v


@function("MATCH", "value", "raw", "number", min_args=2, errors=True, category=L, padded=True)
def MATCH(ctx: Context, lookup: Any, ref: Any, kind: Any = 1.0) -> float | ErrorValue:
    """Position of a value in a row or column: type 0 exact, 1 sorted ascending, -1 descending."""
    v = _lookup_value(lookup, ctx)
    if isinstance(v, ErrorValue):
        return v
    if isinstance(ref, ErrorValue):
        return ref
    if isinstance(kind, ErrorValue):
        return kind
    if type(ref) is Padded and ref.cols != 1:  # one column searched as it stands, else dense
        ref = ref.dense(getattr(ctx, "max_array_cells", None))
    cells: Any
    if type(ref) is Padded:
        cells = _PaddedLine(ref)
    elif isinstance(ref, tuple):
        cells = list(enumerate(x for row in ref for x in row))
    elif isinstance(ref, Ref) and (ref.rows == 1 or ref.columns == 1):
        if kind == 0:
            i = _exact_walked(v, ref, ref.rows == 1, ctx.platform)
            return NA if i is None else float(i + 1)
        cells = _line(ref, ref.rows == 1)
    elif isinstance(ref, Ref):
        return NA
    else:  # one value: Excel converts it to a number, then finds nothing (capture whole_columns)
        n = to_number(ref, ctx)
        return n if isinstance(n, ErrorValue) else NA
    k = 0 if kind == 0 else (1 if kind > 0 else -1)
    i = _exact(v, cells, ctx.platform) if k == 0 else _approximate(v, cells, k < 0, ctx)
    return NA if i is None else float(i + 1)


def _table_lookup(
    ctx: Context, lookup: Any, table: Any, index: Any, approximate: Any, horizontal: bool
) -> Any:
    v = _lookup_value(lookup, ctx)
    if isinstance(v, ErrorValue):
        return v
    if isinstance(table, ErrorValue):
        return table
    if isinstance(index, ErrorValue):
        return index
    if isinstance(table, tuple):
        table = _Grid(table)
    elif not isinstance(table, Ref):
        return NA  # a value, not a range (capture arrays)
    n = math.trunc(index)
    width = table.rows if horizontal else table.columns
    approx = True if approximate is MISSING or approximate is None else approximate
    if approx is not True and approx is not False:
        approx = scalar(approx, ctx)
        if isinstance(approx, ErrorValue):
            return approx
        approx = bool(approx) if not isinstance(approx, str) else approx.upper() == "TRUE"
    i = (
        _approximate(v, _line(table, horizontal), False, ctx)
        if approx
        else _exact_walked(v, table, horizontal, ctx.platform)
    )
    if i is None:  # the search comes first: a key not found is #N/A whatever the number
        return NA  # (capture argument_forms)
    if n < 1:
        return VALUE
    if n > width:
        return REF
    result = table.value(n - 1, i) if horizontal else table.value(i, n - 1)
    return result  # blank when it finds a blank cell: ISBLANK sees it (capture criteria)


@function("VLOOKUP", "key", "raw", "number", "raw", min_args=3, errors=True, category=L)
def VLOOKUP(ctx: Context, lookup: Any, table: Any, col: float, approximate: Any = None) -> Any:
    """Find in the first column, return from column ``col``; sorted unless the last is FALSE.

    An omitted fourth argument (``VLOOKUP(x,t,2,)``) is FALSE; an absent one is TRUE.
    """
    if approximate is MISSING:
        approximate = False
    return _table_lookup(ctx, lookup, table, col, approximate, horizontal=False)


@function("HLOOKUP", "key", "raw", "number", "raw", min_args=3, errors=True, category=L)
def HLOOKUP(ctx: Context, lookup: Any, table: Any, row: float, approximate: Any = None) -> Any:
    """Find in the first row, return from row ``row``."""
    if approximate is MISSING:
        approximate = False
    return _table_lookup(ctx, lookup, table, row, approximate, horizontal=True)


def _whole(ref: Any, r: int, c: int, given: bool) -> Any:
    """``INDEX`` with a 0 (or omitted) index: a whole row, column or range, or ``None``.

    Over a single row or column a lone index counts along it; with the column index given, 0 or
    not, the indexes are a row and a column as for any range (capture ``dyn_index``).
    """
    if isinstance(ref, Ref):
        rows, cols = ref.rows, ref.columns
    elif isinstance(ref, tuple):
        rows, cols = len(ref), len(ref[0])
    else:
        return None
    if r == 0 and c == 0:
        return ref
    single = rows == 1 or cols == 1
    if (single and not given) or (r != 0 and c != 0) or r < 0 or c < 0:
        return None
    if (r == 0 and c > cols) or (c == 0 and r > rows):
        return REF
    if isinstance(ref, Ref):
        if r == 0:
            return Ref(ref.source, ref.sheet, ref.r1, ref.c1 + c - 1, ref.r2, ref.c1 + c - 1)
        return Ref(ref.source, ref.sheet, ref.r1 + r - 1, ref.c1, ref.r1 + r - 1, ref.c2)
    if r == 0:
        return tuple((line[c - 1],) for line in ref)
    return (ref[r - 1],)


@function(
    "INDEX", "array", "number", "number", "number",
    min_args=2, reference=True, category=L, padded=True,
)  # fmt: skip
def INDEX(ctx: Context, ref: Any, row: float, col: float | None = None, area: float = 1.0) -> Any:
    """The value at ``row``, ``col`` (1-based) of a range; one index for a single row or column.

    A 0 index gives a whole column (``INDEX(A1:B5,0,1)``) or row, as a reference into a
    range (which a legacy formula's cell then intersects) or an array from an array; as does a
    row index alone into a range of several columns. ``INDEX`` as a reference
    (``A1:INDEX(...)``) comes with dynamic references. ``area`` picks one of several areas; with
    one, an area below 1 is ``#VALUE!`` and above it ``#REF!`` (capture ``functions``).
    """
    if isinstance(ref, ErrorValue):  # INDEX(TRANSPOSE(A1:C2),...) in a legacy formula
        return ref
    if math.trunc(area) != 1:
        return ErrorValue.VALUE if area < 1 else ErrorValue.REF
    r, c = math.trunc(row), math.trunc(col) if col is not None else 0
    if type(ref) is Padded:  # one element read as it stands; a whole row or column made dense
        single = ref.rows == 1 or ref.cols == 1
        element = (single and col is None) or (r != 0 and c != 0) or r < 0 or c < 0
        if (r == 0 and c == 0) or not element:  # as _whole decides
            ref = ref.dense(getattr(ctx, "max_array_cells", None))
    whole = _whole(ref, r, c, col is not None)
    if whole is not None:
        return whole
    if isinstance(ref, tuple):
        rows, cols = len(ref), len(ref[0])

        def get(i: int, j: int) -> Any:
            return ref[i][j]

    elif isinstance(ref, Ref):
        rows, cols = ref.rows, ref.columns
        get = ref.value  # type: ignore[assignment]
    elif type(ref) is Padded:
        rows, cols = ref.rows, ref.cols
        get = _PaddedGrid(ref).value  # type: ignore[assignment]
    else:
        v = scalar(ref, ctx)
        return v if (r, c) in ((1, 0), (1, 1), (0, 1)) else REF
    if rows == 1 and c == 0:
        r, c = 1, r
    elif c == 0:
        c = 1
    if r < 1 or c < 1:
        return VALUE
    if r > rows or c > cols:
        return REF
    if isinstance(ref, Ref):  # a reference, so A1:INDEX(...) and CELL(...,INDEX(...)) work
        return Ref(
            ref.source, ref.sheet, ref.r1 + r - 1, ref.c1 + c - 1, ref.r1 + r - 1, ref.c1 + c - 1
        )
    v = get(r - 1, c - 1)
    return 0.0 if v is BLANK else v


@function("CHOOSE", "number", "branch", min_args=2, variadic=True, category=L)
def CHOOSE(ctx: Context, index: float, *values: Any) -> Any:
    """The ``index``-th value."""
    i = math.trunc(index)
    if not 1 <= i <= len(values):
        return VALUE
    v = values[i - 1]
    return 0.0 if v is MISSING else v


@function("ROWS", "array", category=L, padded=True)
def ROWS(ctx: Context, ref: Any) -> float | ErrorValue:
    """Rows of a reference or array."""
    if isinstance(ref, Ref):
        return float(ref.rows)
    if isinstance(ref, tuple):
        return float(len(ref))
    if type(ref) is Padded:
        return float(ref.rows)
    return 1.0 if not isinstance(scalar(ref, ctx), ErrorValue) else scalar(ref, ctx)  # type: ignore[return-value]


@function("COLUMNS", "array", category=L, padded=True)
def COLUMNS(ctx: Context, ref: Any) -> float | ErrorValue:
    """Columns of a reference or array."""
    if isinstance(ref, Ref):
        return float(ref.columns)
    if isinstance(ref, tuple):
        return float(len(ref[0]))
    if type(ref) is Padded:
        return float(ref.cols)
    return 1.0 if not isinstance(scalar(ref, ctx), ErrorValue) else scalar(ref, ctx)  # type: ignore[return-value]


def _not_one_area(ref: Any) -> ErrorValue:
    """``ROW`` of what is not a reference.

    An error stays, a value (a name for one, capture ``names``) is ``#VALUE!``, and anything else
    (a union) is ``#REF!``.
    """
    if isinstance(ref, float | str | bool):
        return VALUE
    return ref if isinstance(ref, ErrorValue) and ref is not VALUE else REF


def _rows_array(ctx: Context, ref: Any = MISSING) -> Any:
    """``ROW`` in an array context: one column, a row number for each row of a range (§7.7)."""
    if not isinstance(ref, Ref) or ref.rows == 1:
        return ROW(ctx, ref)
    check_area(ref.rows, 1, getattr(ctx, "max_array_cells", None))
    return tuple((float(r + 1),) for r in range(ref.r1, ref.r2 + 1))


def _columns_array(ctx: Context, ref: Any = MISSING) -> Any:
    """``COLUMN`` in an array context: one row, a column number for each column of a range."""
    if not isinstance(ref, Ref) or ref.columns == 1:
        return COLUMN(ctx, ref)
    check_area(1, ref.columns, getattr(ctx, "max_array_cells", None))
    return (tuple(float(c + 1) for c in range(ref.c1, ref.c2 + 1)),)


@function("ROW", "raw", min_args=0, category=L, in_array=_rows_array)
def ROW(ctx: Context, ref: Any = MISSING) -> float | ErrorValue:
    """Row number of a reference's first cell, or of the formula's cell."""
    if ref is MISSING:
        return float(ctx.row + 1)
    return float(ref.r1 + 1) if isinstance(ref, Ref) else _not_one_area(ref)


@function("COLUMN", "raw", min_args=0, category=L, in_array=_columns_array)
def COLUMN(ctx: Context, ref: Any = MISSING) -> float | ErrorValue:
    """Column number of a reference's first cell, or of the formula's cell."""
    if ref is MISSING:
        return float(ctx.col + 1)
    return float(ref.c1 + 1) if isinstance(ref, Ref) else _not_one_area(ref)


@function("_XLFN.ANCHORARRAY", "raw", category=L)
def ANCHORARRAY(ctx: Any, ref: Any) -> Any:
    """``A1#``: the range the dynamic array at A1 spills into (§7.7)."""
    return ctx.spill_range(ref)


@function("_XLFN.SINGLE", "raw", category=L)
def SINGLE(ctx: Any, value: Any) -> Any:
    """``@x``: the implicit intersection of a reference, the first element of an array."""
    return ctx.ops.single(value)


def _n(v: Any) -> Any:
    if isinstance(v, bool):
        return float(v)
    if isinstance(v, float | ErrorValue):
        return v
    return 0.0  # text, blank


@function("N", "raw", category=L)
def N(ctx: Context, value: Any) -> Any:
    """A value as a number: logicals 1 or 0, text and blanks 0, errors kept.

    A range gives its top-left cell, not an implicit intersection; an array is taken element by
    element (capture ``n_lookup``).
    """
    if isinstance(value, Ref):
        return _n(value.value(0, 0))
    if isinstance(value, tuple):
        return tuple(tuple(_n(x) for x in row) for row in value)
    return _n(value)


def _grid(a: Any) -> Ref | _Grid | _PaddedGrid:
    if isinstance(a, Ref):
        return a
    if type(a) is Padded:
        return _PaddedGrid(a)
    if isinstance(a, tuple):
        return _Grid(a)
    return _Grid(((a,),))


@function("LOOKUP", "value", "array", "array", min_args=2, category=L, padded=True)
def LOOKUP(ctx: Context, value: Any, lookup: Any, result: Any = MISSING) -> Any:
    """The approximate match of ``value`` in a sorted row or column, and the matching result.

    With ``result``, the position found is taken along it, a range extended past its end in
    its own direction (a single cell to the right). Without it, an array wider than tall is
    searched in its first row and answered from its last; any other in its first column and
    answered from its last (capture ``n_lookup``).
    """
    v = _lookup_value(value, ctx)
    if isinstance(v, ErrorValue):
        return v
    if isinstance(lookup, ErrorValue):
        return lookup
    if result is not MISSING and isinstance(result, ErrorValue):
        return result
    if type(result) is Padded:  # read position by position below: made dense
        result = result.dense(getattr(ctx, "max_array_cells", None))
    grid = _grid(lookup)
    if result is MISSING:
        wide = grid.columns > grid.rows
        keys = _line(grid, wide)
        i = _approximate(v, keys, False, ctx)
        if i is None:
            return NA
        found = grid.value(grid.rows - 1, i) if wide else grid.value(i, grid.columns - 1)
        return found
    keys = _line(grid, grid.rows == 1)
    i = _approximate(v, keys, False, ctx)
    if i is None:
        return NA
    if isinstance(result, Ref):
        r, c = (result.r1, result.c1 + i) if result.rows == 1 else (result.r1 + i, result.c1)
        if r > MAX_ROW or c > MAX_COL:
            return REF
        found = Ref(result.source, result.sheet, r, c, r, c).value(0, 0)
    else:
        line = [x for row in _grid(result).array for x in row]  # type: ignore[union-attr]
        if i >= len(line):
            return NA
        found = line[i]
    return found


def _mode(arg: Any, default: int, allowed: tuple[int, ...], ctx: Context) -> int | ErrorValue:
    """A match or search mode: truncated, an omitted one its default."""
    if arg is MISSING:
        return default
    n = to_number(arg, ctx)
    if isinstance(n, ErrorValue):
        return n
    k = math.trunc(n)
    return k if k in allowed else VALUE


def _x_cells(array: Any, lazily: bool = False) -> Any:
    """A one-line range or array as (position, value), blanks left out; ``lazily``, as searched."""
    if isinstance(array, ErrorValue):
        return array
    if isinstance(array, tuple):
        if len(array) > 1 and len(array[0]) > 1:
            return VALUE
        return list(enumerate(x for row in array for x in row))
    if isinstance(array, Ref):
        if array.rows > 1 and array.columns > 1:
            return VALUE
        return _walked(array, array.rows == 1) if lazily else _line(array, array.rows == 1)
    return [(0, array)]


def _x_size(array: Any) -> int:
    """The number of positions in a one-line range or array."""
    if isinstance(array, Ref):
        return array.rows * array.columns
    if isinstance(array, tuple):
        return len(array) * len(array[0])
    return 1


def _x_rank(v: Any) -> int:
    """Excel's order across types: numbers, text, logicals, and a blank key after them."""
    if isinstance(v, bool):
        return 2
    if isinstance(v, str):
        return 1
    return 0 if isinstance(v, float) else 3


def _x_compare(key: Any, v: Any, ctx: Context, ordered: bool = False) -> int | None:
    """-1, 0 or 1 for a cell against the key; ``None`` for an error, which no search takes.

    Text is equal as ``=`` has it (``"ß"`` finds ``"ss"``; capture ``fold_functions``), unlike
    ``MATCH``'s scan. A scan compares numbers exactly, a bisection (``ordered``) as ``=`` does.
    """
    if isinstance(v, ErrorValue) or v is BLANK:
        return None
    if key is BLANK:
        return -1
    a, b = _x_rank(v), _x_rank(key)
    if a != b:
        return -1 if a < b else 1
    if ordered:
        return (
            0 if compare(v, key, "=", ctx.quirks, ctx.text_order) is True else _x_below(key, v, ctx)
        )
    if a == 1:
        return 0 if same_text(v, key, ctx.platform) else _x_below(key, v, ctx)
    if lookup_equal(key, v, ctx.platform):
        return 0
    return _x_below(key, v, ctx)


def _x_below(key: Any, v: Any, ctx: Context) -> int:
    return -1 if compare(v, key, "<", ctx.quirks, ctx.text_order) is True else 1


def _x_gap(cells: list[tuple[int, Any]], size: int, search: int) -> int | None:
    """The first blank position of a line of ``size``, or the last when searching back."""
    held = {i for i, _ in cells}
    if len(held) >= size:
        return None
    positions = range(size) if search > 0 else range(size - 1, -1, -1)
    return next(i for i in positions if i not in held)


def _x_search(
    key: Any, cells: list[tuple[int, Any]], size: int, match: int, search: int, ctx: Context
) -> int | None:
    """The position ``XLOOKUP`` and ``XMATCH`` find, or ``None``.

    A blank key finds a blank cell; otherwise blanks are never found, so only cells are read.
    """
    if key is BLANK:
        gap = _x_gap(cells, size, search)
        if gap is not None:
            return gap
    if search in (2, -2):
        return _x_binary(key, cells, match, search, ctx)
    order = cells if search == 1 else reversed(cells)
    if match == 3:  # a compiled pattern, searched in each cell's text (capture regex_family)
        return next((i for i, v in order if _regex_finds(key, v, ctx)), None)
    if match == 2 and isinstance(key, str):
        matches = wildcard(key, ctx.platform)
        return next((i for i, v in order if isinstance(v, str) and matches(v)), None)
    best = None
    best_value: Any = None
    for i, v in order:
        c = _x_compare(key, v, ctx)
        if c is None:
            continue
        if c == 0:
            return i
        if c == match and (best is None or _x_compare(best_value, v, ctx) == -match):
            best, best_value = i, v
    return best


def _regex_key(key: Any, ctx: Context) -> Any:
    """The lookup key as a compiled pattern, case sensitive, or its error."""
    from xlrecalc._functions._patterns import compiled_key

    text = to_text(key, ctx)
    return text if isinstance(text, ErrorValue) else compiled_key(text, ctx)


def _regex_finds(pattern: Any, v: Any, ctx: Context) -> bool:
    if isinstance(v, ErrorValue) or v is BLANK:
        return False
    from xlrecalc._functions._patterns import screened, search

    text = to_text(v, ctx)
    if isinstance(text, ErrorValue):
        return False
    screened(pattern, text)
    m = search(pattern, text)
    if isinstance(m, ErrorValue):
        raise NotImplementedFormError("a lookup's regular expression its engine refused to run")
    return m is not None


def _x_binary(
    key: Any, cells: list[tuple[int, Any]], match: int, search: int, ctx: Context
) -> int | None:
    """Bisection over the cells, sorted ascending (``search`` 2) or descending (-2).

    Of a run of cells equal to the key it finds the first, as Excel does (``XMATCH("a",...,0,2)``
    over ``a``, ``A`` is 1; capture ``collate_functions``): an equal cell narrows to its left.
    """
    lo, hi = 0, len(cells) - 1
    below = above = equal = None
    while lo <= hi:
        mid = (lo + hi) // 2
        i, v = cells[mid]
        c = _x_compare(key, v, ctx, ordered=True)
        if c == 0:
            equal, hi = i, mid - 1
            continue
        step_up = (c is None or c < 0) if search == 2 else (c is not None and c > 0)
        if c is not None:
            if c < 0:
                below = i if below is None or search == 2 else below
                below = i
            else:
                above = i
        if step_up:
            lo = mid + 1
        else:
            hi = mid - 1
    if equal is not None:
        return equal
    return below if match == -1 else above if match == 1 else None


@function(
    "_xlfn.XMATCH",
    "value",
    "array",
    "raw",
    "raw",
    min_args=2,
    errors=True,
    padded=True,
    category=L,
)
def XMATCH(ctx: Context, key: Any, array: Any, match: Any = MISSING, search: Any = MISSING) -> Any:
    """The position of a value in a row or column, by match and search mode."""
    v = scalar(key, ctx)
    if isinstance(v, ErrorValue):
        return v
    m = _mode(match, 0, (0, -1, 1, 2, 3), ctx)
    if isinstance(m, ErrorValue):
        return m
    s = _mode(search, 1, (1, -1, 2, -2), ctx)
    if isinstance(s, ErrorValue):
        return s
    if m in (2, 3) and s in (2, -2):
        return VALUE  # wildcards and patterns cannot be bisected (captures modern, regex_family)
    if m == 3:
        v = _regex_key(v, ctx)
        if isinstance(v, ErrorValue):
            return v
    if type(array) is Padded:
        if array.cols == 1 and v is not BLANK and s in (1, -1):
            # A linear search meets the fill's run as one entry: every one is equal, and the
            # first met in the search's direction is the one it can return (its first or last).
            start = len(array.head)
            cells = [(i, row[0]) for i, row in enumerate(array.head)]
            if array.rows > start:
                cells.append((start if s == 1 else array.rows - 1, array.fill))
            found = _x_search(v, cells, array.rows, m, s, ctx)
            return NA if found is None else float(found + 1)
        array = array.dense(getattr(ctx, "max_array_cells", None))  # a gap or a bisection
    cells = _x_cells(array, lazily=s == 1 and v is not BLANK and m in (0, 2))
    if isinstance(cells, ErrorValue):
        return cells
    found = _x_search(v, cells, _x_size(array), m, s, ctx)
    return NA if found is None else float(found + 1)


@function(
    "_xlfn.XLOOKUP",
    "key",
    "array",
    "array",
    "raw",
    "raw",
    "raw",
    min_args=3,
    errors=True,
    reference=True,
    category=L,
)
def XLOOKUP(
    ctx: Context,
    key: Any,
    array: Any,
    results: Any,
    not_found: Any = MISSING,
    match: Any = MISSING,
    search: Any = MISSING,
) -> Any:
    """The result at the position found: a cell, or the row or column of a wider range."""
    v = scalar(key, ctx)
    if isinstance(v, ErrorValue):
        return v
    m = _mode(match, 0, (0, -1, 1, 2, 3), ctx)
    if isinstance(m, ErrorValue):
        return m
    s = _mode(search, 1, (1, -1, 2, -2), ctx)
    if isinstance(s, ErrorValue):
        return s
    if m in (2, 3) and s in (2, -2):
        return VALUE  # wildcards and patterns cannot be bisected (captures modern, regex_family)
    if m == 3:
        v = _regex_key(v, ctx)
        if isinstance(v, ErrorValue):
            return v
    cells = _x_cells(array, lazily=s == 1 and v is not BLANK and m in (0, 2))
    if isinstance(cells, ErrorValue):
        return cells
    if isinstance(results, ErrorValue):
        return results
    across = isinstance(array, Ref) and array.rows == 1 and array.columns > 1
    if isinstance(array, tuple):
        across = len(array) == 1 and len(array[0]) > 1
    size = _x_size(array)
    if isinstance(results, Ref):
        if (results.columns if across else results.rows) != size:
            return VALUE
    elif isinstance(results, tuple):
        if (len(results[0]) if across else len(results)) != size:
            return VALUE
    elif size != 1:
        return VALUE
    found = _x_search(v, cells, size, m, s, ctx)
    if found is None:
        return NA if not_found is MISSING else not_found
    if isinstance(results, Ref):
        if across:
            return Ref(results.source, results.sheet, results.r1, results.c1 + found,
                       results.r2, results.c1 + found)  # fmt: skip
        return Ref(results.source, results.sheet, results.r1 + found, results.c1,
                   results.r1 + found, results.c2)  # fmt: skip
    if isinstance(results, tuple):
        if across:
            return tuple((row[found],) for row in results)
        return (results[found],)
    return results
