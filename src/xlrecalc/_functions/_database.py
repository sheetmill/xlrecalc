"""Database functions: the D functions (captures ``misc`` and ``database_family``).

A database is a range whose first row names its columns; a criteria range has names in its
first row and conditions below. A record matches when every condition of some criteria row
holds; a blank criteria row matches every record, and a condition under a name the database
lacks matches none. A text condition without an operator matches text that starts with it
(``Bolt`` matches ``Boltcutter``), as in Excel; ``=Bolt`` matches only ``Bolt``. A condition that
is or reads as a number (3, ``"3"``, ``" 3"``, ``"=3.0"``) is the ``COUNTIF`` family's: the number
and every text whose ``VALUE`` is that number, while ``"<>3"`` matches every record but the number
(capture ``database_family``, rows ``*_number_text``).
A condition computed by a formula (a name the database lacks over a formula) is evaluated for
each record in the criteria cell's place, a reference with a relative row moved down by the
record's offset from the first record (capture ``database_family``, rows ``*_computed``, the
same on both platforms): ``ROW()``, ``COLUMN()`` and what ``INDIRECT`` reads are the criteria
cell's, and a reference whose rows are both absolute is read where it is, inside the database or
not. On the database's sheet, a reference with a relative row reaches only the database's
records (not its header row, the rows below it or the columns beside it): a range keeps its
cells there (``COUNTA(A$1:A2)`` is 1 for the first record), and a reference with none makes the
record fail (``#VALUE!`` where it is read). A reference to another sheet is read where it is
written, unmoved. The record matches where the result is TRUE, a number other than 0, or the
text "TRUE" in any case; ``FALSE``, 0, other text, a blank and an error do not match (an error
is not the call's result), and an array gives its first element. So the call's dependencies are
its arguments and the criteria cells' own. A criterion the captures do not decide (one calling a
defined name, one in a criteria range on a sheet other than the database's, with a relative
reference, one testing which error a reference outside the records gives) is reported
(``Report.unsupported``) and the file's value kept.
"""

from __future__ import annotations

import math
from collections.abc import Callable
from typing import Any

from xlrecalc._coerce import Context, scalar
from xlrecalc._compare import criterion, text_key
from xlrecalc._formula import MISSING
from xlrecalc._functions._registry import function
from xlrecalc._functions._statistical import _VARIANCE, _variance
from xlrecalc._numtext import text_to_number
from xlrecalc._values import BLANK, ErrorValue, Ref

VALUE, DIV0 = ErrorValue.VALUE, ErrorValue.DIV0
DB = "database"
_COMPUTED = (
    "a computed criterion the captures do not decide (calling a defined name, in a criteria range "
    "on a sheet other than the database's with a relative reference, testing which error a "
    "reference outside the records gives) is reported"
)


def _key(v: Any, platform: str) -> object:
    """A header as ``=`` takes it."""
    return text_key(v, platform) if isinstance(v, str) else None


def _condition(value: Any, ctx: Context) -> Callable[[Any], bool]:
    """A criteria cell's test: the ``COUNTIF`` family's, a text that is no number a prefix."""
    if (
        isinstance(value, str)
        and value
        and value[0] not in "<>="
        and text_to_number(
            value, ctx.quirks, date1904=ctx.date1904, today=ctx.today, region=ctx.region
        )
        is None
    ):
        value += "*"
    return criterion(
        value,
        ctx.quirks,
        ctx.text_order,
        date1904=ctx.date1904,
        today=ctx.today,
        region=ctx.region,
    )


def _by_row(ref: Ref) -> dict[int, dict[int, Any]]:
    """A range's non-blank cells, as {row offset: {column offset: value}}, in row order."""
    rows: dict[int, dict[int, Any]] = {}
    for r, c, v in ref.cells():
        rows.setdefault(r, {})[c] = v
    return rows


def _logical(value: Any) -> bool:
    """A computed criterion's result as the record's match: TRUE, a number not 0, "TRUE"."""
    while isinstance(value, tuple):  # an array: its first element
        value = value[0][0] if value and value[0] else None
    if isinstance(value, bool):
        return value
    if isinstance(value, float):
        return value != 0
    if isinstance(value, str):
        return value.casefold() == "true"
    return False


_Box = tuple[int, int, int, int]
_ERROR_TESTS = frozenset(
    {"IFERROR", "_XLFN.IFNA", "ISERROR", "ISERR", "ISNA", "ERROR.TYPE", "ISREF", "AGGREGATE"}
)
"""Calls that could tell which error a reference outside the records gives: not captured."""


def _computed(
    db: Ref, crit: Ref, row: int, col: int, records: int, ctx: Context
) -> Callable[[int], bool] | ErrorValue:
    """The test of the computed criterion at (row, col) of the sheet, by record offset.

    Or the reported construct: a reference the captures do not decide.
    """
    engine: Any = ctx
    template = engine.templates[engine.sheets[crit.sheet].templates.at(row, col)]
    a1, b1, a2, b2 = db.r1 + 1, db.c1, db.r2, db.c2  # the records
    moving = []
    for spec in template.refs:
        if spec.kind != "box" or spec.r1 is None or spec.c1 is None:
            return engine.unsupported(_COMPUTED)  # type: ignore[no-any-return]
        r2s, c2s = spec.r2 or spec.r1, spec.c2 or spec.c1
        if spec.r1.absolute and r2s.absolute:
            continue  # read where it is
        if spec.sheet is None and (crit.sheet != db.sheet or template.calls & _ERROR_TESTS):
            return engine.unsupported(_COMPUTED)  # type: ignore[no-any-return]
        moving.append((spec.sheet, spec.r1, spec.c1, r2s, c2s))

    def at(axis: Any, base: int) -> int:
        return int(axis.value) + (0 if axis.absolute else base)

    def clipped(k: int) -> dict[tuple[Any, _Box], _Box | None]:
        """What each moved reference reads instead, where that is not itself, ``None`` for none.

        On the database's sheet, its cells among the records; on another sheet, the cells it
        names in the criteria cell's place, unmoved.
        """
        out: dict[tuple[Any, _Box], _Box | None] = {}
        for sheet, r1s, c1s, r2s, c2s in moving:
            r1, r2 = sorted((at(r1s, row + k), at(r2s, row + k)))
            c1, c2 = sorted((at(c1s, col), at(c2s, col)))
            if sheet is not None:
                if k:
                    out[(sheet, (r1, c1, r2, c2))] = (r1 - k, c1, r2 - k, c2)
                continue
            if a1 <= r1 and r2 <= a2 and b1 <= c1 and c2 <= b2:
                continue
            box = (max(r1, a1), max(c1, b1), min(r2, a2), min(c2, b2))
            inside = box[0] <= box[2] and box[1] <= box[3]
            out[(None, (r1, c1, r2, c2))] = box if inside else None
        return out

    def test(k: int) -> bool:
        clips = clipped(k)
        saved = engine.sheet, engine.row, engine.col
        engine.sheet, engine.row, engine.col = crit.sheet, row, col  # in the criteria cell's place
        if clips:  # its references restricted to the records, only while it is evaluated
            cell, cref, box = engine.cell, engine.cref, engine.box

            def read_cell(sheet: Any, r: int, c: int) -> Any:
                if (sheet, (r, c, r, c)) not in clips:
                    return cell(sheet, r, c)
                part = clips[(sheet, (r, c, r, c))]
                return VALUE if part is None else cell(sheet, part[0], part[1])

            def read_cref(sheet: Any, r: int, c: int) -> Any:
                if (sheet, (r, c, r, c)) not in clips:
                    return cref(sheet, r, c)
                part = clips[(sheet, (r, c, r, c))]
                return VALUE if part is None else cref(sheet, part[0], part[1])

            def read_box(sheet: Any, r1: int, c1: int, r2: int, c2: int) -> Any:
                (top, bottom), (left, right) = sorted((r1, r2)), sorted((c1, c2))
                key = (sheet, (top, left, bottom, right))
                if key not in clips:
                    return box(sheet, r1, c1, r2, c2)
                part = clips[key]
                return VALUE if part is None else box(sheet, *part)

            engine.cell, engine.cref, engine.box = read_cell, read_cref, read_box
        try:
            value = template.fn(engine, row + k, col)  # its relative references moved
        finally:
            engine.sheet, engine.row, engine.col = saved
            if clips:
                del engine.cell, engine.cref, engine.box
        if isinstance(value, Ref):
            value = scalar(value, ctx)
        return _logical(value)

    return test


def _matching(db: Any, field: Any, crit: Any, ctx: Context) -> tuple[list[Any], int] | ErrorValue:
    """The field's values in the records that match, and how many more match with it blank.

    This walks the non-blank cells: a blank record and a blank criteria row are each tested once
    and counted, so a range over whole columns costs what its cells cost. An error given as an
    argument is the result, the first in argument order (capture ``database_family``).
    """
    for arg in (db, field, crit):
        if isinstance(arg, ErrorValue):
            return arg
    if not isinstance(db, Ref) or not isinstance(crit, Ref):
        return VALUE
    if db.rows < 2 or crit.rows < 2:
        return VALUE
    table, conditions = _by_row(db), _by_row(crit)
    header = table.pop(0, {})
    names: dict[object, int] = {}
    for c in sorted(header):
        names.setdefault(_key(header[c], ctx.platform), c)
    if len(header) < db.columns:  # a blank name, as a condition under a blank name finds it
        names.setdefault(None, min(set(range(len(header) + 1)) - set(header)))
    if field is MISSING:
        column = None
    else:
        f = scalar(field, ctx)
        if isinstance(f, ErrorValue):
            return f
        if isinstance(f, bool):  # a logical is a column number (captured: TRUE is column 1)
            f = float(f)
        if isinstance(f, str):
            named = names.get(_key(f, ctx.platform))
            if named is None:
                return VALUE
            column = named
        elif isinstance(f, float):
            k = math.trunc(f)
            if not 1 <= k <= db.columns:
                return VALUE
            column = k - 1
        else:
            return VALUE
    wanted = conditions.pop(0, {})
    columns = ctx.sheets[db.sheet].columns.values()  # type: ignore[attr-defined]
    used = max((filled[-1] for filled in columns if filled), default=-1)
    records = max(min(db.r2, used) - db.r1, 0)  # Excel tests records up to the last used row
    rows: list[list[Any]] = []
    if len(conditions) < crit.rows - 1:
        rows.append([])  # a blank criteria row matches every record
    ctx.need_formulas(crit.sheet)  # type: ignore[attr-defined]  # a lazy load's formulas
    templates = ctx.sheets[crit.sheet].templates  # type: ignore[attr-defined]
    for r, crow in conditions.items():
        tests: list[Any] = []
        for c, value in crow.items():
            key = _key(wanted.get(c, BLANK), ctx.platform)
            at = crit.r1 + r, crit.c1 + c
            if key not in names and templates.at(*at) is not None:
                computed = _computed(db, crit, *at, records, ctx)
                if isinstance(computed, ErrorValue):
                    return computed
                tests.append(("computed", computed))
                continue
            if key not in names and ctx.formula_text(crit.sheet, *at) is not None:  # type: ignore[attr-defined]
                matched = _logical(value)  # a formula of constants only: its value
                tests.append(("computed", lambda _k, m=matched: m))
                continue
            tests.append((names[key], _condition(value, ctx)) if key in names else None)
        rows.append(tests)
    any_computed = any(t is not None and t[0] == "computed" for tests in rows for t in tests)

    def holds(t: Any, record: dict[int, Any], k: int) -> bool:
        if t is None:
            return False
        if t[0] == "computed":
            return bool(t[1](k))
        return bool(t[1](record.get(t[0], BLANK)))

    def matches(record: dict[int, Any], k: int = 0) -> bool:
        return any(all(holds(t, record, k) for t in tests) for tests in rows)

    if any_computed:  # each record by its offset, blank ones too
        values: list[Any] = []
        blanks = 0
        for k in range(records):
            record = table.get(k + 1, {})
            if matches(record, k):
                if column is not None and column in record:
                    values.append(record[column])
                else:
                    blanks += 1
        return values, blanks

    values, blanks = [], 0
    for record in table.values():
        if matches(record):
            if column is None:
                blanks += 1
            elif column in record:
                values.append(record[column])
            else:
                blanks += 1
    if matches({}):  # Excel counts blank records only up to the sheet's last used row
        blanks += max(records - len(table), 0)
    return values, blanks


def _numbers(values: list[Any]) -> list[float] | ErrorValue:
    out = []
    for v in values:
        if isinstance(v, ErrorValue):
            return v
        if type(v) is float:
            out.append(v)
    return out


def _database(
    name: str, reduce: Callable[[list[float]], Any], doc: str, ulps: int = 0, reason: str = ""
) -> None:
    @function(
        name,
        "raw",
        "raw",
        "raw",
        status="partial",
        note=_COMPUTED,
        category=DB,
        ulps=ulps,
        ulps_reason=reason,
    )
    def fn(ctx: Context, db: Any, field: Any, crit: Any) -> Any:
        found = _matching(db, field, crit, ctx)
        if isinstance(found, ErrorValue):
            return found
        values, blanks = found
        if field is MISSING:
            return float(blanks) if name == "DCOUNT" else VALUE
        if name == "DCOUNT":  # it counts numbers, past any error
            return float(sum(type(v) is float for v in values))
        nums = _numbers(values)
        return nums if isinstance(nums, ErrorValue) else reduce(nums)

    fn.__doc__ = doc


def _plain_sum(values: list[float]) -> float:
    total = 0.0
    for v in values:
        total += v
    return total


_database("DSUM", _plain_sum, "Sum of a field over the matching records.")
_database(
    "DAVERAGE",
    lambda v: _plain_sum(v) / len(v) if v else DIV0,
    "Mean of a field over the matching records.",
)
_database("DCOUNT", lambda v: float(len(v)), "Numbers in a field of the matching records.")
_database("DMAX", lambda v: max(v) if v else 0.0, "Largest number of a field, matching records.")
_database("DMIN", lambda v: min(v) if v else 0.0, "Smallest number of a field, matching records.")


def _product(values: list[float]) -> float | ErrorValue:
    if not values:
        return 0.0
    total = 1.0
    for v in values:
        total *= v
    return total if math.isfinite(total) else ErrorValue.NUM


def _spread(values: list[float], sample: bool, root: bool) -> float | ErrorValue:
    var = _variance(values, sample)
    return math.sqrt(var) if root and not isinstance(var, ErrorValue) else var


_database("DPRODUCT", _product, "Product of a field over the matching records.")
_database("DVAR", lambda v: _spread(v, True, False), "Sample variance.", 4, _VARIANCE)
_database("DVARP", lambda v: _spread(v, False, False), "Population variance.", 4, _VARIANCE)
_database("DSTDEV", lambda v: _spread(v, True, True), "Sample deviation.", 4, _VARIANCE)
_database("DSTDEVP", lambda v: _spread(v, False, True), "Population deviation.", 4, _VARIANCE)


@function("DCOUNTA", "raw", "raw", "raw", status="partial", note=_COMPUTED, category=DB)
def DCOUNTA(ctx: Context, db: Any, field: Any, crit: Any) -> Any:
    """Non-blank cells of a field in the matching records."""
    found = _matching(db, field, crit, ctx)
    if isinstance(found, ErrorValue):
        return found
    return float(found[1]) if field is MISSING else float(len(found[0]))


@function("DGET", "raw", "raw", "raw", status="partial", note=_COMPUTED, category=DB)
def DGET(ctx: Context, db: Any, field: Any, crit: Any) -> Any:
    """The field's value in the one matching record: ``#VALUE!`` for none, ``#NUM!`` for more."""
    found = _matching(db, field, crit, ctx)
    if isinstance(found, ErrorValue):
        return found
    if field is MISSING:
        return VALUE
    values, blanks = found
    count = len(values) + blanks
    if count != 1:
        return VALUE if count == 0 else ErrorValue.NUM
    return values[0] if values else 0.0
