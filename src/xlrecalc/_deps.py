"""Reverse dependencies from templates and geometry, and dirty sets as runs (ARCHITECTURE.md §6).

No cell stores its dependents. A template's reference covers, for a formula at (row, col), a
box whose corners are offsets from (row, col) or absolute. For a changed cell (r, c), the
formula positions whose box contains it form a rectangle, found per axis:

- both ends relative (offsets d1 <= d2): positions ``[r - d2, r - d1]``;
- both ends absolute (a, b): every position when ``a <= r <= b``, none otherwise;
- one end absolute ``a``, one relative ``d`` (``$A$1:A1``, a growing range): positions
  ``[r - d, MAX]`` when ``r > a``, ``[0, r - d]`` when ``r < a``, every position when ``r = a``.

The formula cells of that template inside the rectangle are its dependents. A template's cells
are kept as row runs per column, so a rectangle yields runs, not cells. Single-cell references
with both axes relative, the common case, are grouped by offset, so a changed cell is probed
once per distinct offset (§6.1).

Dirty sets travel as runs: changing a run of cells in one column dirties runs. A template that
refers to its own column above (``C2 = C1 + B2``, a running total) makes every later cell of its
run depend on any earlier one, so a dirty cell of it dirties the rest of its run at once
(§6.4).
"""

from __future__ import annotations

import bisect
from collections import defaultdict
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, replace
from typing import TYPE_CHECKING

from xlrecalc._store import COLS, MAX_COL, MAX_ROW

if TYPE_CHECKING:
    from xlrecalc._engine import Engine
    from xlrecalc._formula._codegen import RefSpec
    from xlrecalc._formula._template import Axis

__all__ = ["DependencyIndex"]

SHEET_SHIFT = 34
Runs = dict[tuple[int, int], list[tuple[int, int]]]  # (sheet, col) -> sorted disjoint row runs


@dataclass(frozen=True, slots=True)
class _Edge:
    """One reference of one template: the formula sheets it is used on, the sheet it reads."""

    template: int
    target: int | None  # None: the formula's own sheet
    r1: int
    r1_abs: bool
    r2: int
    r2_abs: bool
    c1: int
    c1_abs: bool
    c2: int
    c2_abs: bool
    volatile_name: bool = False  # from a volatile defined name: none for a dormant cell (§6.3)


def _axis(
    x1: int, x2: int, d1: int, a1: bool, d2: int, a2: bool, top: int
) -> tuple[int, int] | None:
    """Formula positions on one axis whose box covers [x1, x2] of the changed run."""
    if not a1 and not a2:
        lo, hi = min(d1, d2), max(d1, d2)
        first, last = x1 - hi, x2 - lo
    elif a1 and a2:
        lo, hi = min(d1, d2), max(d1, d2)
        if x2 < lo or x1 > hi:
            return None
        first, last = 0, top
    else:
        a, d = (d1, d2) if a1 else (d2, d1)
        first, last = top + 1, -1
        if x2 > a:  # changed positions above a: formulas at pos >= x - d
            first, last = min(first, max(x1, a + 1) - d), top
        if x1 < a:  # below a: formulas at pos <= x - d
            first, last = 0, max(last, min(x2, a - 1) - d)
        if x1 <= a <= x2:
            first, last = 0, top
    first, last = max(first, 0), min(last, top)
    return (first, last) if first <= last else None


_Reach = tuple[
    list[tuple[int, int, int, int, list[int]]],  # (row offset, col, first row, last row, templates)
    list[tuple["_Edge", tuple[int, int], list[tuple[int, int, int]]]],  # (edge, cols, sheets' rows)
]
"""What a lookup in one (sheet, column) can reach: offsets' templates, range references."""


class DependencyIndex:
    """Templates' references and cells, for reverse lookups; built from an engine's state."""

    def __init__(self, engine: Engine) -> None:
        self.engine = engine
        self.offsets: dict[tuple[int, int], list[int]] = defaultdict(list)
        self.edges: list[_Edge] = []
        self.runs: dict[int, Runs] = defaultdict(lambda: defaultdict(list))
        self.sheets_of: dict[int, set[int]] = defaultdict(set)
        self.climbs: set[int] = set()  # templates referring to their own column above
        self._build()
        # offsets' templates by the (sheet, col) their cells are in: a lookup reaches only the
        # templates with a cell in the column it reads, in the order ``offsets`` lists them
        self.offset_columns: dict[tuple[int, int], dict[tuple[int, int], list[int]]] = {}
        for offset, tids in self.offsets.items():
            at: dict[tuple[int, int], list[int]] = defaultdict(list)
            for tid in tids:
                for key in self.runs[tid]:
                    at[key].append(tid)
            self.offset_columns[offset] = dict(at)
        # each edge's template's first and last formula column on each sheet: a lookup skips an
        # edge on the formula's own sheet whose columns there miss the columns it reaches
        self.edge_columns: list[dict[int, tuple[int, int]]] = []
        for e in self.edges:
            spans: dict[int, tuple[int, int]] = {}
            for s, c in self.runs[e.template]:
                lo, hi = spans.get(s, (c, c))
                spans[s] = (min(lo, c), max(hi, c))
            self.edge_columns.append(spans)
        self._reached: dict[tuple[int, int], _Reach] = {}  # (sheet, col) -> what it reaches

    def _build(self) -> None:
        engine = self.engine
        for s, sheet in enumerate(engine.sheets):
            for col in sorted(sheet.formula_columns):
                templates = sheet.templates
                current_tid, start, previous = -1, -1, -2
                for row in sheet.formula_columns[col]:
                    tid = templates[row * COLS + col]
                    if tid != current_tid or row != previous + 1:
                        if current_tid >= 0:
                            self.runs[current_tid][(s, col)].append((start, previous))
                        current_tid, start = tid, row
                        self.sheets_of[tid].add(s)
                    previous = row
                if current_tid >= 0:
                    self.runs[current_tid][(s, col)].append((start, previous))
        for tid, template in enumerate(engine.templates):
            if tid not in self.runs:
                continue
            for spec in template.refs:
                for edge in self._edges(tid, spec):
                    self.edges.append(edge)
                    single = (
                        edge.target is None
                        and not (edge.r1_abs or edge.r2_abs or edge.c1_abs or edge.c2_abs)
                        and edge.r1 == edge.r2
                        and edge.c1 == edge.c2
                    )
                    if single:
                        self.offsets[(edge.r1, edge.c1)].append(tid)
                        if edge.c1 == 0 and edge.r1 < 0:
                            self.climbs.add(tid)
        self.edges = [e for e in self.edges if not self._is_single(e)]

    @staticmethod
    def _is_single(e: _Edge) -> bool:
        return (
            e.target is None
            and not (e.r1_abs or e.r2_abs or e.c1_abs or e.c2_abs)
            and e.r1 == e.r2
            and e.c1 == e.c2
        )

    def _edges(self, tid: int, spec: RefSpec) -> Iterator[_Edge]:
        engine = self.engine
        if spec.kind == "name":
            volatile = (spec.name or "").casefold() in engine.volatility.names
            for s in self.sheets_of[tid]:
                for inner in engine.name_boxes(spec.name or "", s):
                    target = s if inner.sheet is None else engine.sheet_index(inner.sheet)
                    if target is not None:
                        for wrapped in _wrapped(inner):
                            yield _make(
                                tid, target, wrapped, absolute=False, volatile_name=volatile
                            )
            return
        if spec.sheet is None:
            yield _make(tid, None, spec, absolute=False)
            return
        for target in engine.span(spec.sheet) or ():  # a 3-D reference: an edge per sheet
            yield _make(tid, target, spec, absolute=False)

    # Queries ---------------------------------------------------------------------------------

    def _template_runs(
        self, tid: int, sheet: int, rows: tuple[int, int], cols: tuple[int, int]
    ) -> Iterator[tuple[int, int, int, int]]:
        """Runs (sheet, col, first, last) of a template's cells inside a rectangle."""
        by_column = self.runs[tid]
        c1, c2 = cols
        r1, r2 = rows
        keys = (
            [(sheet, c) for c in range(c1, c2 + 1) if (sheet, c) in by_column]
            if c2 - c1 < len(by_column)
            else [k for k in by_column if k[0] == sheet and c1 <= k[1] <= c2]
        )
        for key in keys:
            runs = by_column[key]
            i = max(bisect.bisect_right(runs, (r1, MAX_ROW + 1)) - 1, 0)
            while i < len(runs) and runs[i][0] <= r2:
                a, b = runs[i]
                lo, hi = max(a, r1), min(b, r2)
                if lo <= hi:
                    if tid in self.climbs:
                        hi = b  # a running total: the rest of the run depends on it
                    yield key[0], key[1], lo, hi
                i += 1

    def direct(
        self, sheet: int, col: int, first: int, last: int
    ) -> Iterator[tuple[int, int, int, int]]:
        """Runs of formula cells reading any cell of the run (sheet, col, first..last).

        What a lookup can reach depends on its column alone, apart from the rows: the offsets
        whose templates have cells in the column they point to, and the range references whose
        columns cover ``col`` and whose template has cells in the columns they reach. Those are
        listed once per (sheet, column) (``_reach``), in the order the offsets and references
        are kept, and each lookup in the column walks only them, with the rows of each
        template's cells there to skip one the run's rows cannot reach.
        """
        key = (sheet, col)
        reach = self._reached.get(key)
        if reach is None:
            reach = self._reached[key] = self._reach(sheet, col)
        singles, ranges = reach
        for dr, c, top, bottom, tids in singles:
            rows = (max(first - dr, 0), min(last - dr, MAX_ROW))
            if rows[0] > rows[1] or rows[1] < top or rows[0] > bottom:
                continue
            for tid in tids:
                yield from self._template_runs(tid, sheet, rows, (c, c))
        for e, col_span, on_sheets in ranges:
            row_span = _axis(first, last, e.r1, e.r1_abs, e.r2, e.r2_abs, MAX_ROW)
            if row_span is None:
                continue
            dormant = self.engine.dormant if e.volatile_name else None
            for s, top, bottom in on_sheets:
                if row_span[1] < top or row_span[0] > bottom:
                    continue  # none of the template's cells there is in the rows reached
                runs = self._template_runs(e.template, s, row_span, col_span)
                if dormant:
                    for run in runs:
                        yield from _without(run, dormant)
                else:
                    yield from runs

    def _reach(self, sheet: int, col: int) -> _Reach:
        """What a lookup in (sheet, col) can reach, whatever its rows: see :meth:`direct`.

        Each entry keeps the first and last row of the template's cells it can reach, so that
        a lookup skips it when its rows lie outside them: ``_template_runs`` would find none.
        """
        singles: list[tuple[int, int, int, int, list[int]]] = []
        for (dr, dc), at in self.offset_columns.items():
            c = col - dc
            if not 0 <= c <= MAX_COL:
                continue
            tids = at.get((sheet, c))
            if tids is None:  # no template of this offset has a cell in column c
                continue
            tops, bottoms = zip(
                *((self.runs[t][(sheet, c)][0][0], self.runs[t][(sheet, c)][-1][1]) for t in tids),
                strict=True,
            )
            singles.append((dr, c, min(tops), max(bottoms), tids))
        ranges: list[tuple[_Edge, tuple[int, int], list[tuple[int, int, int]]]] = []
        for e, spans in zip(self.edges, self.edge_columns, strict=True):
            if e.target is not None and e.target != sheet:
                continue
            col_span = _axis(col, col, e.c1, e.c1_abs, e.c2, e.c2_abs, MAX_COL)
            if col_span is None:
                continue
            if e.target is None:  # the formulas are on this sheet: are any in these columns?
                held = spans.get(sheet)
                if held is None or held[1] < col_span[0] or held[0] > col_span[1]:
                    continue
            formula_sheets = [sheet] if e.target is None else sorted(self.sheets_of[e.template])
            by_column = self.runs[e.template]
            c1, c2 = col_span
            on_sheets = []
            for s in formula_sheets:
                found = (
                    [by_column[(s, c)] for c in range(c1, c2 + 1) if (s, c) in by_column]
                    if c2 - c1 < len(by_column)
                    else [
                        runs
                        for (at_sheet, c), runs in by_column.items()
                        if at_sheet == s and c1 <= c <= c2
                    ]
                )
                if found:
                    top = min(runs[0][0] for runs in found)
                    bottom = max(runs[-1][1] for runs in found)
                    on_sheets.append((s, top, bottom))
            if on_sheets:
                ranges.append((e, col_span, on_sheets))
        return singles, ranges

    def dirty(self, cells: Iterable[int], ranges: Iterable[tuple[int, int, int, int]] = ()) -> Runs:
        """Every formula cell depending, directly or not, on the cells, as runs.

        ``ranges`` adds whole runs of changed cells, as (sheet, col, first row, last row).
        """
        found: Runs = defaultdict(list)
        self.spread(cells, ranges, found)
        return found

    def spread(
        self,
        cells: Iterable[int],
        ranges: Iterable[tuple[int, int, int, int]],
        found: Runs,
    ) -> list[tuple[int, int, int, int]]:
        """Add to ``found`` what depends on the cells; returns the runs it did not hold yet.

        What ``found`` already holds is not walked again, so that many calls sharing one
        ``found`` cost what one walk over all their cells costs. The walk goes a step at a time:
        the cells and runs of a step are merged into the fewest runs per column before their
        dependents are looked up, since one lookup costs about the same for a run as for a
        cell, and a run's dependents are those of its cells together (§6.4).
        """
        new: list[tuple[int, int, int, int]] = []
        step: Runs = defaultdict(list)
        for sheet, col, first, last in ranges:
            step[(sheet, col)].append((first, last))
        mask = (1 << SHEET_SHIFT) - 1
        for n in cells:
            row, col = divmod(n & mask, COLS)
            step[(n >> SHEET_SHIFT, col)].append((row, row))
        while step:
            current, step = step, defaultdict(list)
            for (sheet, col), runs in current.items():
                for first, last in _merged(runs):
                    for s, c, a, b in self.direct(sheet, col, first, last):
                        for lo, hi in _add(found[(s, c)], a, b):
                            new.append((s, c, lo, hi))
                            step[(s, c)].append((lo, hi))
        return new


def _without(
    run: tuple[int, int, int, int], dormant: set[int]
) -> Iterator[tuple[int, int, int, int]]:
    """The run (sheet, col, first, last) without its dormant cells, as runs."""
    sheet, col, first, last = run
    base = (sheet << SHEET_SHIFT) | col
    if last - first < len(dormant):
        rows = [row for row in range(first, last + 1) if base | (row * COLS) in dormant]
    else:
        rows = []
        for n in dormant:
            if n >> SHEET_SHIFT == sheet:
                row, c = divmod(n & ((1 << SHEET_SHIFT) - 1), COLS)
                if c == col and first <= row <= last:
                    rows.append(row)
        rows.sort()
    start = first
    for row in rows:
        if start < row:
            yield sheet, col, start, row - 1
        start = row + 1
    if start <= last:
        yield sheet, col, start, last


def _wrapped(spec: RefSpec) -> Iterator[RefSpec]:
    """A defined name's box from a formula cell, for its edges.

    Compiled at A1, its relative parts count from the cell and go round past the grid's edge, so
    each also stands one grid back (``$B1048576`` from row 5 is row 4).
    """
    rows = [0] + [-(MAX_ROW + 1)] * any(
        a is not None and not a.absolute and a.value for a in (spec.r1, spec.r2)
    )
    cols = [0] + [-(MAX_COL + 1)] * any(
        a is not None and not a.absolute and a.value for a in (spec.c1, spec.c2)
    )
    for dr in rows:
        for dc in cols:
            yield replace(
                spec,
                r1=_shifted(spec.r1, dr),
                r2=_shifted(spec.r2, dr),
                c1=_shifted(spec.c1, dc),
                c2=_shifted(spec.c2, dc),
            )


def _shifted(axis: Axis | None, by: int) -> Axis | None:
    if axis is None or axis.absolute or not by:
        return axis
    return replace(axis, value=axis.value + by)


def _make(
    tid: int, target: int | None, spec: RefSpec, absolute: bool, volatile_name: bool = False
) -> _Edge:
    r1, c1, r2, c2 = spec.r1, spec.c1, spec.r2, spec.c2
    assert r1 is not None
    assert c1 is not None
    assert r2 is not None
    assert c2 is not None
    return _Edge(
        tid,
        target,
        r1.value,
        r1.absolute or absolute,
        r2.value,
        r2.absolute or absolute,
        c1.value,
        c1.absolute or absolute,
        c2.value,
        c2.absolute or absolute,
        volatile_name,
    )


def _merged(runs: list[tuple[int, int]]) -> list[tuple[int, int]]:
    """Row runs as the fewest runs covering the same rows: overlapping or touching ones joined."""
    if len(runs) == 1:
        return runs
    runs.sort()
    out = [runs[0]]
    for a, b in runs[1:]:
        lo, hi = out[-1]
        if a <= hi + 1:
            if b > hi:
                out[-1] = (lo, b)
        else:
            out.append((a, b))
    return out


def _add(runs: list[tuple[int, int]], a: int, b: int) -> list[tuple[int, int]]:
    """Merge [a, b] into sorted disjoint runs; return the parts that were new."""
    new: list[tuple[int, int]] = []
    i = bisect.bisect_left(runs, (a, -1))
    if i > 0 and runs[i - 1][1] >= a - 1:
        i -= 1
    lo, hi = a, b
    cursor = a
    j = i
    while j < len(runs) and runs[j][0] <= b + 1:
        ra, rb = runs[j]
        if ra > cursor:
            new.append((cursor, min(ra - 1, b)))
        cursor = max(cursor, rb + 1)
        lo, hi = min(lo, ra), max(hi, rb)
        j += 1
    if cursor <= b:
        new.append((cursor, b))
    runs[i:j] = [(lo, hi)]
    return new
