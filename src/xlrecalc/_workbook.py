"""``load`` and ``Workbook``: read and change cells, recalculate, save (ARCHITECTURE.md §11.2)."""

from __future__ import annotations

import contextlib
import datetime as dt
import io
import math
import os
import re
from collections.abc import Callable, Iterable, Iterator, Sequence
from dataclasses import dataclass
from typing import BinaryIO, TypeAlias

import xlformat
import xlio
from xlio import CellEdit

from xlrecalc._cellinfo import CellStyles
from xlrecalc._custom import Functions
from xlrecalc._engine import SPILL_MERGES_CHANGED, Engine, node
from xlrecalc._formula import FormulaSyntaxError, TokenizeError, parse, tokenize
from xlrecalc._formula._codegen import kind_at
from xlrecalc._formula._forms import display_form, file_form
from xlrecalc._formula._tables import TableInfo, display, qualify
from xlrecalc._functions import REGISTRY, SPECS
from xlrecalc._functions._registry import _LIFTED
from xlrecalc._grammar._nodes import (
    ArrayConstant,
    Binary,
    Call,
    Group,
    Invoke,
    Leaf,
    Missing,
    Node,
    Postfix,
    Prefix,
    Reference,
)
from xlrecalc._grammar._tokens import Kind, column_number
from xlrecalc._grammar._translate import translate
from xlrecalc._limits import ReadLimits, io_limits
from xlrecalc._load import (
    RecalcOnLoadArg,
    _Loader,
    recalc_mode,
    recalc_value,
    refuse_unwritable,
    refused_in_file,
)
from xlrecalc._load import load as _load_engine
from xlrecalc._opening import Opening
from xlrecalc._platform import PlatformName, resolve
from xlrecalc._quirks import Quirks
from xlrecalc._report import CellRef, CellStatus, Report, column_letters
from xlrecalc._save import array_edits, file_value, lookups, recalc_marks
from xlrecalc._store import COLS, MAX_COL, MAX_ROW
from xlrecalc._values import BLANK, ErrorValue, Value, from_xlformat

__all__ = ["CachedUpdates", "CellValue", "FormulaError", "Workbook", "file_formula", "load"]

CellValue: TypeAlias = float | str | bool | ErrorValue | None
"""A cell's value: a number (always ``float``), text, a logical, an error, or ``None`` (blank)."""

_MAX_TEXT = 32767
_REF = re.compile(
    r"""^(?:(?P<sheet>'(?:[^']|'')+'|[^'!:]+)!)?
        (?P<c1>\$?[A-Za-z]{1,3})(?P<r1>\$?\d+)
        (?::(?P<c2>\$?[A-Za-z]{1,3})(?P<r2>\$?\d+))?$""",
    re.VERBOSE,
)


@dataclass(frozen=True)
class CachedUpdates:
    """What a save writes besides the parts it copies (:meth:`Workbook.cached_updates`).

    Each field maps a sheet's name to its changes; rows and columns are 1-based; the values are
    ``xlio``'s public types, so another writer can write them.

    Attributes:
        cells: The cells to write whole (``xlio.CellEdit``): those changed through
            :meth:`Workbook.set` and :meth:`Workbook.set_formula`, and each array formula
            evaluated here with its range, or a cell an array filled before and fills no more,
            cleared.
        cached: For each sheet holding formulas, the lookup of a formula cell's cached value
            (``xlio.CachedValues``: ``(row, column)`` to the value, ``None`` to keep the one the
            file holds).
        fills: The cells array formulas fill besides their master (``xlio.ArrayFill``).
        recalculate: The formula cells Excel is to recalculate on opening (``ca="1"``), as Excel
            marks a blocked dynamic array and the cells reading it.
    """

    cells: dict[str, dict[tuple[int, int], CellEdit]]
    cached: dict[str, xlio.CachedValues]
    fills: dict[str, list[xlio.ArrayFill]]
    recalculate: dict[str, set[tuple[int, int]]]


class FormulaError(ValueError):
    """A formula the formula bar would not take: not well formed, or a form Excel refuses."""


def _axis(letters: str, digits: str) -> tuple[int, int]:
    col = column_number(letters.lstrip("$"))
    row = int(digits.lstrip("$"))
    if not (1 <= col <= MAX_COL + 1 and 1 <= row <= MAX_ROW + 1):
        raise ValueError(f"outside the sheet: {letters}{digits}")
    return row, col


def _public(value: Value) -> CellValue:
    return None if value is BLANK else value  # type: ignore[return-value]


def _constant(value: object) -> Value:
    """A value passed to ``set`` as the engine holds it."""
    if value is None:
        return BLANK
    if isinstance(value, bool):
        return value
    if isinstance(value, ErrorValue):
        return value
    if isinstance(value, xlformat.ExcelError):  # converted by its pair (ValueError: #EXTERNAL!)
        return from_xlformat(value)
    if isinstance(value, int | float):
        number = float(value)
        if not math.isfinite(number):
            raise ValueError(f"not a number Excel holds: {value!r}")
        return number
    if isinstance(value, str):
        if len(value) > _MAX_TEXT:
            raise ValueError(f"text longer than Excel's {_MAX_TEXT} characters")
        return str(value)
    raise TypeError(f"not a cell value: {value!r} (numbers, text, logicals, errors or None)")


class Workbook:
    """A workbook loaded from a file. Use :func:`load` to get one.

    Values are evaluated when asked for: a formula whose cached value the file holds and
    trusts is not evaluated until something it depends on changes. Cells are named as Excel
    names them, ``"Sheet1!B7"`` or ``"'My sheet'!B7"``, or as a :class:`CellRef`; a reference
    without a sheet (``"B7"``) is allowed only in a workbook of one sheet. One workbook is used
    from one thread at a time.

    Unlike openpyxl, where assigning ``"=A1"`` to a cell makes a formula, :meth:`set` always
    stores a constant: ``wb.set("Sheet1!A2", "=A1")`` stores the text ``=A1``. Use
    :meth:`set_formula` for a formula.
    """

    def __init__(
        self,
        engine: Engine,
        source: str | os.PathLike[str] | BinaryIO | None,
        limits: ReadLimits | None,
    ) -> None:
        self._engine = engine
        self._source = source
        self._limits = limits
        self._stamp = _stamp(source)
        if source is not None:
            engine.merges_of = self._merges_reader(engine.merges_of)
        self._edits: dict[int, dict[tuple[int, int], bool]] = {}  # sheet -> cell -> formula?
        self._formula_removed = False
        # formulas set: (legacy reading intersects, legacy file form)
        self._marked: dict[tuple[int, int, int], tuple[bool, str]] = {}
        # table name -> column name -> the calculated formula a fill made, for the table's part,
        # the typed cell (sheet, row, col), whose number format the column takes, and the rows
        # the fill wrote, whose cells without a number format of their own take it too
        self._calculated: dict[str, dict[str, tuple[str, int, int, int, tuple[int, ...]]]] = {}

    @property
    def report(self) -> Report:
        """What evaluation could not do so far (unsupported functions, uncomputed cells, ...).

        It describes what evaluation has found so far (:class:`Report`): read after
        :meth:`recalculate`, or after the statuses of the cells that matter, it is the complete
        one.
        """
        self._engine.load_all()  # it covers every sheet's formulas
        return self._engine.settled_report()

    @property
    def platform(self) -> PlatformName:
        """Which Excel computes the workbook, ``"mac"`` or ``"windows"``, as it was loaded."""
        return self._engine.platform

    @property
    def now(self) -> dt.datetime | None:
        """The clock the workbook was loaded with, a fixed moment or ``None`` for local time.

        It governs ``NOW``, ``TODAY`` and the year of a date text without one.
        """
        return self._engine.now

    @property
    def regional_settings(self) -> xlformat.RegionalSettings:
        """The viewer's regional settings the workbook was loaded with, every field filled in."""
        return self._engine.regional_settings

    @property
    def sheet_names(self) -> list[str]:
        """The names of the workbook's sheets, in order."""
        return [s.name for s in self._engine.sheets]

    # References -------------------------------------------------------------------------------

    def _box(self, ref: str | CellRef) -> tuple[int, int, int, int, int]:
        """A reference as (sheet, r1, c1, r2, c2), 1-based."""
        if isinstance(ref, CellRef):
            sheet, r1, c1 = ref
            return self._sheet(sheet), r1, c1, r1, c1
        m = _REF.match(ref.strip())
        if m is None:
            raise ValueError(f"not a cell or range reference: {ref!r}")
        name = m["sheet"]
        if name is not None and name.startswith("'"):
            name = name[1:-1].replace("''", "'")
        r1, c1 = _axis(m["c1"], m["r1"])
        r2, c2 = _axis(m["c2"], m["r2"]) if m["c2"] else (r1, c1)
        return (
            self._sheet(name),
            min(r1, r2),
            min(c1, c2),
            max(r1, r2),
            max(c1, c2),
        )

    def _sheet(self, name: str | None) -> int:
        if name is None:
            sheets = self.sheet_names
            if len(sheets) != 1:
                raise ValueError(
                    f"a reference without a sheet is ambiguous in a workbook of {len(sheets)} "
                    f"sheets; name one of {sheets}"
                )
            self._engine.need(0)
            return 0
        index = self._engine.sheet_index(name)  # loads a lazy load's sheet
        if index is None:
            raise KeyError(f"no sheet named {name!r}")
        return index

    def _cell(self, ref: str | CellRef) -> tuple[int, int, int]:
        sheet, r1, c1, r2, c2 = self._box(ref)
        if (r1, c1) != (r2, c2):
            raise ValueError(f"a single cell is needed, not a range: {ref!r}")
        return sheet, r1 - 1, c1 - 1

    def _check_editable(self, sheet: int, row: int, col: int) -> None:
        for r1, c1, r2, c2 in self._engine.locked.get(sheet, ()):
            if r1 <= row <= r2 and c1 <= col <= c2:
                raise ValueError("the cell is part of an array formula or a data table")

    # Reading ----------------------------------------------------------------------------------

    def value(self, ref: str | CellRef) -> CellValue:
        """The cell's value, evaluating what it depends on first if needed.

        An error is an :class:`ErrorValue`, never equal to text: the error ``#N/A`` and the text
        ``"#N/A"`` are different values, as in Excel.

        Read cell by cell, values are those :meth:`recalculate` gives but for two things: the
        draws of ``RAND`` and the other random functions follow the order cells are read in, and
        ``ReadLimits.max_function_steps`` counts the steps of each read apart, so a cell near the
        limit may be computed by one way and stopped by the other.
        """
        sheet, row, col = self._cell(ref)
        return _public(self._engine.get(sheet, row, col))

    def status(self, ref: str | CellRef) -> CellStatus:
        """What :attr:`report` says of the cell, reading only the sheets the cell needs.

        The cell is evaluated as :meth:`value` evaluates it. Where :attr:`report` reads every
        sheet a lazy :class:`Loader` left, this reads the cell's sheet and the sheets its
        evaluation reaches: evaluating a formula reads every sheet its references name, through
        defined names and in branches not taken too, which is where a precedent that makes the
        cell uncomputed or kept can lie. The answer equals the report's entry for the cell read
        at the same moment. The report's whole-workbook passes run when a read has left them
        due: reading a range's values first (:meth:`values`) and then each cell's status runs
        them once. Values read so differ from :meth:`recalculate`'s as :meth:`value` says.

        Raises:
            ValueError: Not a cell reference, or a sheet must be read and the book is closed.
        """
        sheet, row, col = self._cell(ref)
        return self._engine.status(sheet, row, col)

    def values(self, ref: str) -> list[list[CellValue]]:
        """The values of a range, as a list of rows.

        Each value is the one :meth:`value` gives reading the cells in turn, row by row; the
        range's stale cells are evaluated in one pass, in that order.
        """
        sheet, r1, c1, r2, c2 = self._box(ref)
        cells = [(sheet, r, c) for r in range(r1 - 1, r2) for c in range(c1 - 1, c2)]
        got = iter(self._engine.get_many(cells))
        return [[_public(next(got)) for _ in range(c1, c2 + 1)] for _ in range(r1, r2 + 1)]

    def values_at(self, refs: Iterable[str | CellRef]) -> list[CellValue]:
        """The values of cells on any sheets, in the order given, evaluated in one pass.

        Each value is the one :meth:`value` gives reading the cells in turn in that order, a cell
        given twice included: the order decides the draws of ``RAND`` and the other random
        functions, as it does for :meth:`value`. Faster than reading the cells one by one, since
        their stale precedents are evaluated in one pass; reading each cell's :meth:`status`
        after it costs what it does after reading the cells one by one.

        Raises:
            ValueError: A reference is not a single cell, or names no sheet in a workbook of
                several.
            KeyError: A reference names a sheet the workbook does not have.
        """
        cells = [self._cell(ref) for ref in refs]
        return [_public(v) for v in self._engine.get_many(cells)]

    def formula(self, ref: str | CellRef) -> str | None:
        """The cell's formula as the formula bar shows it (``"=B7*2"``), or ``None``."""
        sheet, row, col = self._cell(ref)
        text = self._engine.formula_text(sheet, row, col)
        if text is None:
            return None
        if self._engine.tables and "[" in text:
            text = display(text, self._engine.table_at(sheet, row, col))
        return "=" + display_form(text)

    # Changing ---------------------------------------------------------------------------------

    def set(self, ref: str | CellRef, value: object) -> None:
        """Make the cell a constant: a number, text, a logical, an error, or ``None`` to clear it.

        A text is always text, even ``"=A1"`` or ``"#N/A"``: this differs from openpyxl, where
        assigning ``"=A1"`` makes a formula. Use :meth:`set_formula` for a formula and
        :class:`ErrorValue` for an error. A formula the cell held is removed. In a workbook set
        to store numbers as displayed (Set precision as displayed, ``fullPrecision="0"`` in the
        file), a number is stored as the cell's number format shows it, as Excel stores one
        entered there.

        Raises:
            ValueError: The cell is part of an array formula or data table, or the value is
                not one Excel holds (a non-finite number, a text over 32,767 characters).
            TypeError: The value is not a number, text, logical, error or ``None``.
        """
        self._engine.load_all()  # where cached values stand, dependents may be on any sheet
        sheet, row, col = self._cell(ref)
        self._check_editable(sheet, row, col)
        constant = _constant(value)
        if type(constant) is float:
            constant = self._engine.as_displayed(sheet, row, col, constant)
        if row * COLS + col in self._engine.sheets[sheet].templates:
            self._formula_removed = True
        self._engine.set_value(sheet, row, col, constant)
        self._engine.edited(node(sheet, row, col))
        self._edits.setdefault(sheet, {})[row + 1, col + 1] = False

    def mark_changed(self, cells: str | CellRef | Iterable[str | CellRef]) -> None:
        """Cells another writer changed in the file this workbook was read from.

        For a program that writes cells itself and hands the edited file to xlrecalc: the cells
        hold their new content in the file read (a value, a formula, or nothing), so their
        dependents' cached values are out of date, and a formula among them is evaluated rather
        than trusted. Each is addressed as :meth:`set` addresses a cell; one cell or several.
        The values are computed when next read, or at :meth:`recalculate` or :meth:`save`.

        Raises:
            ValueError: An address is not a single cell of the workbook.
        """
        if isinstance(cells, (str, CellRef)):
            cells = [cells]
        self._engine.load_all()  # where cached values stand, dependents may be on any sheet
        for ref in cells:
            sheet, row, col = self._cell(ref)
            self._engine.changed_in_file(sheet, row, col)
            self._engine.edited(node(sheet, row, col))

    def set_formula(
        self, ref: str | CellRef, formula: str, *, fill_table_column: bool = True
    ) -> None:
        """Give the cell a formula, as typed in the formula bar: ``"=B7*2"``.

        The formula's dependents and the cell are evaluated when a value is next read, or at
        :meth:`recalculate` or :meth:`save`.

        No correction is made: a formula Excel would complete or offer to correct is refused,
        ``=SUM(A1:A3`` included, which Excel's formula bar closes without asking (capture
        ``typed_completion``, Excel for Windows).

        In a table's data row, as Excel's "Fill formulas in tables to create calculated columns"
        (on by default; ``fill_table_column=False`` is Excel with it off), a formula entered in a
        column whose other data cells are empty, or in a calculated column, fills every data cell
        of the column, each reading its own row; in a column holding anything else it sets the
        one cell (capture ``structure_table_names``, both platforms). The saved file marks the
        column as a calculated column, its formula in the table's first data row's form, and gives
        it the typed cell's number format as its data format, as Excel does (xlio's captures
        ``table_calc`` and ``table_dxf``), and each filled cell with no number format of its own
        takes the typed cell's, its other formatting kept.

        Raises:
            FormulaError: The text is not a formula the formula bar takes (no leading ``=``,
                not well formed, a tab, ``SUM( )``, a call with a number of arguments its
                function does not take, the error literals ``#SPILL!`` and ``#CALC!``), or one
                it would correct; nothing is changed.
            ValueError: The cell, or a cell of the column it fills, is part of an array formula
                or a data table; nothing is changed.
        """
        self._engine.load_all()  # where cached values stand, dependents may be on any sheet
        sheet, row, col = self._cell(ref)
        self._check_editable(sheet, row, col)
        legacy = _file_formula(formula)
        text = _file_formula(formula, dynamic=True)
        engine = self._engine
        host = None
        if engine.tables:  # structured references stored as Excel stores them (§5.5)
            host = engine.table_at(sheet, row, col)
            try:
                legacy = qualify(legacy, engine.tables, host)
                text = qualify(text, engine.tables, host)
            except ValueError as exc:
                raise FormulaError(f"{formula!r}: {exc}") from exc
        rows = [row]
        if fill_table_column and host is not None:
            rows = self._filled_rows(sheet, row, col, host) or rows
            for r in rows:
                self._check_editable(sheet, r, col)
        try:
            for r in rows:
                own = translate(text, row, col, r, col)
                own_legacy = translate(legacy, row, col, r, col)
                self._put_formula(sheet, r, col, own, own_legacy)
        except (FormulaSyntaxError, TokenizeError) as exc:
            raise FormulaError(f"{formula!r}: {exc}") from exc
        if len(rows) > 1 and host is not None:
            key = host.name.casefold(), col - host.c1
            stored = translate(legacy, row, col, rows[0], col)
            engine.calculated[key] = stored
            column = host.columns[col - host.c1]
            self._calculated.setdefault(host.name, {})[column] = (
                stored,
                sheet,
                row,
                col,
                tuple(rows),
            )

    def _filled_rows(self, sheet: int, row: int, col: int, host: TableInfo) -> list[int] | None:
        """The rows a formula entered at (row, col) fills in ``host``, or ``None`` for the cell.

        Captured (``structure_table_names``): a data row's formula fills the column's data rows
        when its other data cells are empty or it is a calculated column; not in a header or
        total row, nor in a column holding values or a text.
        """
        engine = self._engine
        top, bottom = host.r1 + host.headers, host.r2 - host.totals
        if not top <= row <= bottom or top == bottom:
            return None
        rows = list(range(top, bottom + 1))
        if (host.name.casefold(), col - host.c1) in engine.calculated:
            return rows
        s = engine.sheets[sheet]
        for r in rows:
            if r != row and (r * COLS + col in s.templates or s.get(r, col) is not BLANK):
                return None
        return rows

    def _put_formula(self, sheet: int, row: int, col: int, text: str, legacy: str) -> None:
        """One cell given a typed formula's file form (``text`` as a dynamic array's)."""
        engine = self._engine
        # As Excel 365 takes a typed formula: a dynamic array, which spills (§7.7). Its text read
        # as a legacy formula (an @ written out as _xlfn.SINGLE) tells whether the file needs the
        # dynamic-array marker: an implicit intersection anywhere else.
        template = engine.templates[engine.template_for(text, row, col, sheet=sheet)]
        intersects = template.intersects or _may_be_array(
            text, lambda name: engine._name_text(name, sheet)
        )
        engine.set_formula(sheet, row, col, text, array=(True, (row, col, row, col)))
        engine.entered.add(node(sheet, row, col))
        engine.edited(node(sheet, row, col))
        self._edits.setdefault(sheet, {})[row + 1, col + 1] = True
        self._marked[sheet, row, col] = (intersects, legacy)

    def _needs_marker(self, sheet: int, row: int, col: int) -> bool:
        """Whether a formula needs the dynamic-array marker in the file.

        A formula set here is a dynamic array; as Excel writes a typed formula (capture
        ``marker_typed``), it is marked when a legacy formula would mean something else: it
        spills, or takes an implicit intersection other than an explicit ``@`` (``=@A1:A3`` is
        written as the plain ``A1:A3``), or its text may give an array, whatever the size of the
        result (``SEQUENCE(1)``, ``-SEQUENCE(1)``, not ``SUM(SEQUENCE(3))``; ``_may_be_array``). A
        dynamic array read from the file stays one.
        """
        anchor = self._engine.anchors.get(node(sheet, row, col))
        if anchor is None:
            return False
        marked = self._marked.get((sheet, row, col))
        if marked is None:
            return True  # from the file
        r1, c1, r2, c2 = anchor.box
        return marked[0] or (r1, c1) != (r2, c2) or anchor.wanted is not None

    # Evaluating and saving --------------------------------------------------------------------

    def recalculate(self, full: bool = False) -> Report:
        """Evaluate every stale formula (every formula with ``full``); returns the report."""
        self._engine.load_all()
        return self._engine.recalculate(full=full)

    def cached_updates(self) -> CachedUpdates:
        """What :meth:`save` would write besides the parts it copies, for another writer.

        Computes first, as a save does (with iterative calculation on, the save's run of a loop
        included), then returns the cells to write, each formula cell's cached value, the cells
        array formulas fill and the cells to mark for Excel's recalculation, in ``xlio``'s public
        types. A program that writes the file itself, with :meth:`mark_changed` for the cells it
        changed, writes these instead of calling :meth:`save`; ``xlio.patch`` with them writes
        what :meth:`save` writes. Where a cell written is a shared formula's master whose group
        keeps other members, ``xlio.patch`` also needs its ``translate`` argument (moving a
        formula between cells), which this package passes in :meth:`save` and does not make
        public yet.
        """
        self._engine.load_all()
        engine = self._engine
        live = engine.loop_live()
        engine.recalculate()  # with a live loop, this is the save's run
        if not live:
            engine.save_run()  # the recalculation was the opening's: the save's run follows
        uncomputed = {
            (c.sheet.casefold(), c.row, c.col) for c in engine.settled_report().uncomputed
        }
        edits: dict[str, dict[tuple[int, int], CellEdit]] = {}
        for sheet, cells in self._edits.items():
            s = engine.sheets[sheet]
            out = edits.setdefault(s.name, {})
            for (row, col), is_formula in cells.items():
                value = s.values.get((row - 1) * COLS + col - 1, BLANK)
                text = engine.formula_text(sheet, row - 1, col - 1) if is_formula else None
                if text is not None and (s.name.casefold(), row, col) in uncomputed:
                    out[row, col] = CellEdit(text, None)
                else:
                    out[row, col] = CellEdit(text, file_value(value))
        filled_edits, fills = array_edits(engine)
        for name, filled in filled_edits.items():
            index = self._sheet(name)
            target = edits.setdefault(name, {})
            for (row, col), edit in filled.items():
                if edit.formula is not None and not self._needs_marker(index, row - 1, col - 1):
                    marked = self._marked.get((index, row - 1, col - 1))
                    text = edit.formula if marked is None else marked[1]
                    edit = CellEdit(text, edit.value)  # a plain formula means the same
                target[row, col] = edit
        return CachedUpdates(edits, lookups(engine), fills, recalc_marks(engine))

    def save(
        self, path: str | os.PathLike[str] | None = None, *, full_calc_on_load: bool = True
    ) -> None:
        """Write the workbook with its changes and current values, surgically and atomically.

        Every part the changes do not touch is copied from the source file byte for byte; see
        :func:`recalculate` for ``full_calc_on_load``.

        With iterative calculation on, saving runs a loop once more, as Excel's saving does, once
        the loop has run (an evaluating load, an edit): the values in memory change with the
        file's. A trusting load with no edit runs nothing (ARCHITECTURE.md §7.2).

        Args:
            path: Where to write; by default the file the workbook was loaded from.
            full_calc_on_load: Ask Excel to recalculate when it opens the file; with
                ``False`` a request the file held is removed, as Excel saves a file.

        Raises:
            ValueError: No ``path`` for a workbook loaded from a file object, or a workbook read
                through a :class:`Loader`, which has no file to copy.
            PackageError: The workbook was loaded from a binary file (``.xlsb``). Such a file is
                read and not written, whatever the name of ``path``; Excel can save it as
                ``.xlsx``.
        """
        self._engine.load_all()
        if self._source is None:
            raise ValueError(
                "a workbook read through a Loader has no file to copy: load or recalculate the "
                "file to save it"
            )
        if path is None:
            if not isinstance(self._source, (str, os.PathLike)):
                raise ValueError("a workbook loaded from a file object needs a path to save to")
            path = self._source
        source = self._source
        with xlio.open(source, limits=io_limits(self._limits)) as book:
            refuse_unwritable(book)
        updates = self.cached_updates()
        if not isinstance(source, (str, os.PathLike)):
            source.seek(0)
        xlio.patch(
            source,
            path,
            cached=updates.cached,
            cells=updates.cells,
            fills=updates.fills,
            translate=translate,
            drop_calc_chain=self._formula_removed,
            full_calc_on_load=full_calc_on_load,
            recalculate=updates.recalculate,
            limits=io_limits(self._limits),
            calculated_formulas=self._calculated_columns(source, updates.cells) or None,
        )
        if isinstance(source, (str, os.PathLike)) and _same_file(path, source):
            self._stamp = _stamp(source)  # its own save: the merges it keeps are the same

    def _merges_reader(
        self, first: Callable[[int], Sequence[str] | None] | None
    ) -> Callable[[int], Sequence[str] | None]:
        """A sheet's merged ranges: from the open file, else from the source kept.

        Read when a spill on the sheet first needs them, which the load did not read (a sheet
        holding no dynamic array then). A path whose file has changed since loading gives none
        (``None``): its merges may not be the loaded workbook's, and the spill is reported.
        """
        engine, source = self._engine, self._source

        def merges(k: int) -> Sequence[str] | None:
            got = first(k) if first is not None else None
            if got is not None or source is None:
                return got
            if isinstance(source, (str, os.PathLike)):
                if _stamp(source) != self._stamp:
                    engine.merges_unknown = SPILL_MERGES_CHANGED
                    return None
                opened: str | os.PathLike[str] | BinaryIO = source
            else:
                source.seek(0)
                opened = source
            with xlio.open(opened, limits=io_limits(self._limits)) as book:
                return tuple(book.sheets[k].merges)

        return merges

    def _calculated_columns(
        self,
        source: str | os.PathLike[str] | BinaryIO,
        cells: dict[str, dict[tuple[int, int], CellEdit]],
    ) -> dict[str, dict[str, xlio.CalculatedColumn]]:
        """The calculated columns fills made, and their cells' number formats in ``cells``.

        As Excel records a column a typed formula fills (xlio's captures ``table_calc`` and
        ``table_dxf``, both platforms): the column's data format is the typed cell's number
        format, and each filled cell with no number format of its own takes it, its other
        formatting kept. Read from the source the save copies. The captures:

        - https://github.com/sheetmill/xlio/blob/7e7bab51f74a5077bd510d3127c05b32efdc4822/tests/captures/table_calc.tsv
        - https://github.com/sheetmill/xlio/blob/7e7bab51f74a5077bd510d3127c05b32efdc4822/tests/captures/table_dxf.tsv
        """
        if not self._calculated:
            return {}
        engine = self._engine
        wanted = {
            (sheet, r, col)
            for columns in self._calculated.values()
            for _, sheet, _, col, rows in columns.values()
            for r in rows
        }
        with xlio.open(source) as book:
            formats = CellStyles.of(book, self.platform, engine.regional_settings)
            ids = [xf.number_format_id for xf in book.styles.cell_formats]
            styles: dict[tuple[int, int, int], int] = {}
            for sheet, r, c in wanted:
                found = book.sheets[sheet].cells(f"{column_letters(c + 1)}{r + 1}")
                styles[sheet, r, c] = next((x.style for x in found), 0) or 0
        if not isinstance(source, (str, os.PathLike)):
            source.seek(0)
        out: dict[str, dict[str, xlio.CalculatedColumn]] = {}
        for table, columns in self._calculated.items():
            for name, (formula, sheet, row, col, rows) in columns.items():
                typed = styles[sheet, row, col]
                code = formats.number_format(typed)
                out.setdefault(table, {})[name] = xlio.CalculatedColumn(formula, code)
                if code == "General":
                    continue
                given: str | int = (
                    ids[typed] if 0 <= typed < len(ids) and ids[typed] < 164 else code
                )
                edits = cells.get(engine.sheets[sheet].name, {})
                for r in rows:
                    edit = edits.get((r + 1, col + 1))
                    if (
                        r != row
                        and edit is not None
                        and formats.number_format(styles[sheet, r, col]) == "General"
                    ):
                        edits[r + 1, col + 1] = edit._replace(number_format=given)
        return out


# Arguments that carry an array to the result although the registry does not lift them: N's
# value, and INDEX's array, whose shape the text does not give (capture marker_typed).
_CARRIED = {"N": (0,), "INDEX": (0,)}
# ROW and COLUMN give an array for a range: a call's result there may be one (capture
# lambda_calls: ROW(LAMBDA(x,x)(Z2)) is marked, ISREF(LAMBDA(x,x)(Z1)) is not).
_CARRIED |= {"ROW": (0,), "COLUMN": (0,)}


def _calls_a_function(node: Node) -> bool:
    """A call of a function value, or of a function that calls one (``MAP``, ``MAKEARRAY``...)."""
    while isinstance(node, Group):
        node = node.inner
    if isinstance(node, Invoke):
        return True
    if not isinstance(node, Call):
        return False
    spec = SPECS.get(
        ((node.prefix.text if node.prefix is not None else "") + node.name.text).upper()
    )
    return spec is not None and "function" in spec.kinds


def _may_be_array(text: str, name_text: Callable[[str], str | None] | None = None) -> bool:
    """Whether a formula (file form) may give an array, read from its text as Excel reads it.

    Capture ``marker_typed``: an array constant, or a call of a function that makes an array
    (``makes_array``), carried through operators, the arguments a function takes element by
    element (``IF``'s branches, ``ABS``, ``IFERROR``, ``OFFSET``'s offsets) and those of
    ``_CARRIED``, and through a defined name (``name_text`` gives a name's formula), but not
    through a function that takes an array (``SUM``, ``ROWS``) nor ``@``; ``INDEX`` with an
    index that is not a number other than 0, and ``OFFSET`` with a height or width that is not a
    number, since their size is then not in the text. ``LET`` carries its calculation, a name in
    it standing for what it is bound to (capture ``let_typed``: ``LET(x,SEQUENCE(3),SUM(x))`` is
    not marked). A call of a function value (``LAMBDA(x,x)(Z1:Z3)``, ``ADDONE(1)`` through a
    defined name) may give an array; an uncalled ``LAMBDA`` marks the formula only as its result,
    through ``LET`` and names, not inside an operation (captures ``lambda_calls``,
    ``lambda_names``: ``=LAMBDA(x,x)+1`` and ``IF(TRUE,LAMBDA(x,x))`` are not marked).
    """
    try:
        root = parse(text).root
    except (FormulaSyntaxError, TokenizeError):
        return False
    stack: list[Node] = [root]
    result: set[int] = {id(root)}  # nodes that are the formula's result, not an operand
    seen: set[str] = set()  # names already followed: a name may refer to itself
    bound: dict[str, Node] = {}  # LET names, by their folded text, to their values
    while stack:
        node = stack.pop()
        at_result = id(node) in result
        if isinstance(node, ArrayConstant | Invoke):
            return True
        if (
            isinstance(node, Call)
            and node.prefix is None
            and node.name.text.upper() == "_XLFN.LAMBDA"
        ):
            if at_result:
                return True
            continue
        if isinstance(node, Reference) and node.token.kind is Kind.NAME and node.prefix is None:
            folded = node.token.text.casefold()
            if folded in bound:
                if folded not in seen:
                    seen.add(folded)
                    stack.append(bound[folded])
                    if at_result:
                        result.add(id(bound[folded]))
                continue
        if isinstance(node, Call) and node.prefix is None and node.name.text.upper() == "_XLFN.LET":
            args = node.args
            pairs = args if len(args) % 2 == 0 else args[:-1]
            for declared, value in zip(pairs[::2], pairs[1::2], strict=True):
                if isinstance(declared, Reference):
                    bound[declared.token.text.casefold()] = value
            if args:
                stack.append(pairs[-2] if len(args) % 2 == 0 and len(pairs) >= 2 else args[-1])
                if at_result:
                    result.add(id(stack[-1]))
            continue
        if isinstance(node, Reference) and node.token.kind is Kind.NAME and name_text is not None:
            folded = node.token.text.casefold()
            definition = name_text(node.token.text) if folded not in seen else None
            seen.add(folded)
            if definition is not None:
                with contextlib.suppress(FormulaSyntaxError, TokenizeError):
                    stack.append(parse(definition.removeprefix("=")).root)
                    if at_result:
                        result.add(id(stack[-1]))
        elif isinstance(node, Group):
            stack.append(node.inner)
            if at_result:
                result.add(id(node.inner))
        elif isinstance(node, Prefix | Postfix):
            stack.append(node.operand)
        elif isinstance(node, Binary):
            stack += (node.left, node.right)
        elif isinstance(node, Call):
            name = ((node.prefix.text if node.prefix is not None else "") + node.name.text).upper()
            spec = SPECS.get(name)
            if spec is None and name_text is not None and name_text(node.name.text) is not None:
                return True  # a call of a defined name, which holds a LAMBDA if it runs
            if spec is None or name == "_XLFN.SINGLE":
                continue
            cycle: int = getattr(REGISTRY[name], "cycle", 1)
            if spec.makes_array:
                return True
            if name == "INDEX" and any(not _nonzero_number(a) for a in node.args[1:3]):
                return True
            if name in ("ROWS", "COLUMNS") and any(_calls_a_function(a) for a in node.args):
                return True  # capture lambda_more: ROWS(MAKEARRAY(...)); not ROWS(SEQUENCE(1))
            if name == "OFFSET" and any(
                not isinstance(a, Missing) and not _nonzero_number(a) for a in node.args[3:5]
            ):
                return True
            carried = _CARRIED.get(name, ())
            stack += (
                a
                for i, a in enumerate(node.args)
                if i in carried or kind_at(spec.kinds, i, cycle) in _LIFTED
            )
    return False


def _nonzero_number(node: Node) -> bool:
    return isinstance(node, Leaf) and node.token.kind is Kind.NUMBER and float(node.token.text) != 0


def file_formula(text: str, *, dynamic: bool = True) -> str:
    """The text a file stores for a formula typed in Excel's formula bar.

    ``"=ifna(a1,0)"`` gives ``"_xlfn.IFNA(A1,0)"``: the leading ``=`` dropped, function names in
    upper case with the prefixes Excel writes for newer functions (``_xlfn.``, ``_xlfn._xlws.``),
    and spaces and line breaks as Excel keeps them (captures ``formula_bar``,
    ``formula_bar_ranges``). This is the text :meth:`Workbook.set_formula` stores.

    Args:
        text: The formula as typed, with its leading ``=``.
        dynamic: As Excel 365 takes a typed formula, a dynamic-array formula (the default):
            the implicit intersection ``@`` is written ``_xlfn.SINGLE(...)``. ``False`` gives a
            legacy formula's text, as an older Excel or a cell's ``Formula`` property writes it,
            where ``@`` is implied and not written. Excel stores a typed formula in the dynamic
            form when it marks the cell as a dynamic array (``cm``: it spills, or may give an
            array), and in the legacy form otherwise (capture ``marker_typed``: ``=@A1:A3`` is
            stored as ``A1:A3``); the two differ only where ``@`` is written. The mark is
            decided where the cell is written, not here.

    Raises:
        FormulaError: The text is not a formula the formula bar takes: no leading ``=``, not
            well formed, a tab, an argument list of spaces (``SUM( )``), a call with a number
            of arguments its function does not take (``ABS(1,1)``, ``IFS`` with an odd count),
            or the error literals ``#SPILL!`` and ``#CALC!``, which Excel refuses in a file.
            No correction is made: a formula Excel would complete or offer to correct is
            refused, ``=SUM(A1:A3`` included, which Excel's formula bar closes without asking
            (capture ``typed_completion``, Excel for Windows).
    """
    stored = _file_formula(text, dynamic)
    try:
        parse(stored)
    except (FormulaSyntaxError, TokenizeError) as exc:
        raise FormulaError(f"{text!r}: {exc}") from exc
    return stored


def _file_formula(formula: str, dynamic: bool = False) -> str:
    """The file form of a formula as typed, checked as the formula bar checks it."""
    if not isinstance(formula, str) or not formula.startswith("="):
        raise FormulaError(f"a formula starts with '=': {formula!r}")
    try:
        tokens = tokenize(formula[1:])
    except TokenizeError as exc:
        raise FormulaError(f"{formula!r}: {exc}") from exc
    previous = None
    for tok in tokens:
        if "\t" in tok.space:
            raise FormulaError(f"{formula!r}: a tab (the formula bar does not take one)")
        empty_call = previous is not None and previous.kind is Kind.OPEN
        if tok.kind is Kind.CLOSE and empty_call and tok.space:
            raise FormulaError(f"{formula!r}: an argument list of spaces")
        previous = tok
    try:
        text = file_form(formula, dynamic)
    except ValueError as exc:
        raise FormulaError(f"{formula!r}: {exc}") from exc
    reason = refused_in_file(text) or _wrong_count(text)
    if reason is not None:
        raise FormulaError(f"{formula!r}: {reason}")
    return text


# Where the formula bar takes other counts than a file's formula is evaluated with (capture
# formula_bar): IF(1) and ACCRINTM with three arguments are refused, BYCOL and BYROW take one
_BAR_COUNTS: dict[str, tuple[int, int | None]] = {
    "IF": (2, 3),
    "ACCRINTM": (4, 5),
    "_XLFN.BYCOL": (1, 2),
    "_XLFN.BYROW": (1, 2),
}
# Functions whose arguments come in pairs: an odd count is refused (capture formula_bar)
_BAR_PAIRS = frozenset({"_XLFN.IFS"})
_PREFIXES = re.compile(r"^(?:_xlfn\.)?(?:_xlws\.)?", re.IGNORECASE)


def _wrong_count(text: str) -> str | None:
    """Why the formula bar refuses a formula's file text for a call's number of arguments.

    Each call's arguments are counted as Excel counts them, missing ones included (``F()`` has
    none, ``F(,)`` two). The function is looked up by its whole name as the file writes it
    (``_xlfn.CONFIDENCE.T``); one the registry lacks, a defined name and an add-in's function
    are left alone, as is the call of a ``LAMBDA``'s result (``LAMBDA(x,x)(2)``).
    """
    open_calls: list[tuple[str, int]] = []  # per open bracket: its function (or ""), commas
    previous = None
    for tok in tokenize(text):
        kind = tok.kind
        if kind is Kind.OPEN or kind is Kind.ARRAY_OPEN:
            call = kind is Kind.OPEN and previous is not None and previous.kind is Kind.FUNCTION
            open_calls.append((previous.text if call and previous is not None else "", 0))
        elif kind is Kind.COMMA and open_calls:
            name, commas = open_calls[-1]
            open_calls[-1] = (name, commas + 1)
        elif (kind is Kind.CLOSE or kind is Kind.ARRAY_CLOSE) and open_calls:
            name, commas = open_calls.pop()
            spec = SPECS.get(name.upper()) if name else None
            if spec is not None:
                count = 0 if previous is not None and previous.kind is Kind.OPEN else commas + 1
                low, high = _BAR_COUNTS.get(spec.name, (spec.min_args, spec.max_args))
                shown = _PREFIXES.sub("", name)
                if count < low or (high is not None and count > high):
                    return f"{shown} with {count} argument{'s' * (count != 1)}"
                if spec.name in _BAR_PAIRS and count % 2:
                    return f"{shown} with {count} arguments (they come in pairs)"
        previous = tok
    return None


def load(
    source: str | os.PathLike[str] | BinaryIO,
    *,
    quirks: Quirks | None = None,
    limits: ReadLimits | None = None,
    recalc_on_load: RecalcOnLoadArg = "excel",
    trust_cached: bool | None = None,
    platform: str | xlformat.Platform | None = None,
    regional_settings: xlformat.RegionalSettings | None = None,
    functions: Functions | None = None,
    now: dt.datetime | None = None,
) -> Workbook:
    """Read a workbook: ``.xlsx``, ``.xlsm``, ``.xltx``, ``.xltm`` or binary (``.xlsb``).

    A binary workbook is read and computed as the xlsx file of the same workbook; it cannot be
    saved (:meth:`Workbook.save` refuses it).

    Nothing is evaluated yet: a value is evaluated when it is read. Cached values the file
    holds are trusted (ARCHITECTURE.md §7.4) where Excel trusts them on opening the file, by
    default: every formula is evaluated when the file has no ``calcPr``, asks for a full
    calculation on load (``fullCalcOnLoad``), was last calculated by an older Excel
    (``calcId``), was not saved by Excel (no ``<fileVersion appName="xl">``) or calls a volatile
    function in a cell without Excel's ``ca="1"`` mark; otherwise the cells so marked (volatile
    cells and their dependents) are evaluated; in manual calculation every cached value is
    trusted (``RecalcCheck`` gives the same answer without building an engine).

    Args:
        source: The file, as a path or a binary file object (read into memory).
        quirks: Which Excel quirks to reproduce; all by default.
        limits: Limits on what reading and computing the workbook may cost (``ReadLimits``):
            the package's parts and sizes, the cells an array may hold, the evaluations of one
            run of iterative calculation, and the steps of loops inside functions.
        recalc_on_load: ``"excel"``, Excel's rule above; ``"full"``, evaluate every formula,
            trusting no cached value; ``"off"``, trust every cached value the file holds but the
            volatile formulas' (``RAND``, ``NOW``..., through a defined name too). A formula with
            no cached value is evaluated in every mode. ``"always"`` and ``"never"``, the earlier
            words for ``"full"`` and ``"off"``, are deprecated and will be removed in 1.0.
        trust_cached: Deprecated, to be removed in 1.0: ``False`` is ``recalc_on_load="full"``,
            ``True`` the default.
        platform: Which Excel computes the workbook: ``"windows"`` (the default) or ``"mac"``, or
            an ``xlformat.Platform``, which counts by its name.
        regional_settings: The viewer's regional settings, an ``xlformat.RegionalSettings``
            (``RegionalSettings("de-DE")``): what text reads as a number or a date, how numbers
            become text, ``TEXT``'s codes and, by the region's language, the order of text. A field
            it does not state is its region's for the platform; by default the platform's en-US
            preset.
        functions: Overrides of Excel's functions and custom functions (``Functions``), copied when
            it is taken; none by default. A formula calling an overridden function is evaluated on
            load, since its cached value came from Excel's own function, except with
            ``recalc_on_load="off"``, which still evaluates nothing the file has a value for; the
            report's ``notes`` say which.
        now: The clock, a ``datetime`` in local time as Excel reads it: ``NOW`` is that moment,
            ``TODAY`` its date, and a date text without a year (``"3/4"``) takes its year; by
            default the system's local time, read once a calculation.

    Raises:
        PackageError: The file is not a workbook this package reads.
        LimitError: The file exceeds ``limits``.
    """
    name, regional = resolve(platform, regional_settings)  # checked before the file is read
    if not isinstance(source, (str, os.PathLike)):
        source = io.BytesIO(source.read())
    mode = recalc_mode(recalc_on_load, "trust_cached", trust_cached, stacklevel=2)
    engine = _load_engine(
        source,
        quirks=quirks,
        limits=limits,
        recalc_on_load=mode,
        platform=name,
        regional_settings=regional,
        functions=functions,
        now=now,
    )
    return Workbook(engine, source, limits)


def _same_file(a: str | os.PathLike[str], b: str | os.PathLike[str]) -> bool:
    try:
        return os.path.samefile(a, b)
    except OSError:
        return False


def _stamp(source: object) -> tuple[int, int] | None:
    """A path's size and modification time, to tell whether its file has changed; else None."""
    if not isinstance(source, (str, os.PathLike)):
        return None
    try:
        info = os.stat(source)
    except OSError:
        return (-1, -1)
    return info.st_size, info.st_mtime_ns


class Loader:
    """Read a workbook whose cells the caller already streams through ``xlio``, reading them once.

    A caller that opens a workbook with ``xlio`` and reads every sheet's cells for its own use would
    read the file a second time with :func:`load`. A ``Loader`` takes the open workbook instead:
    each sheet's cells pass through :meth:`cells`, which records every cell and hands it on, so the
    caller keeps its one loop over the cells, as with ``csv.reader`` over a file the caller owns.
    :meth:`workbook` then gives the :class:`Workbook` that :func:`load` would give, by the same
    code: ``load`` is a ``Loader`` with every sheet fed in order.

    Sheets are fed in any order, and any of them need not be fed: the loader reads a sheet not fed,
    or one whose loop the caller left part-way, again from its start, recording the cells not yet
    recorded. It reads such a sheet only when a value needs it, a sheet no value reaches never,
    where no cell of a sheet read later can change how the others load: where every formula is
    computed (an older Excel's file, one another program wrote, ``fullCalcOnLoad``,
    ``recalc_on_load="full"``), and where none is (``opening`` is ``"none"``: every cached value
    stands, and no formula is compiled until one is needed). Otherwise (``"some"``, or iterative
    calculation) :meth:`workbook` reads them all. The answer comes from the cells fed, or else
    from ``xlio``'s formulas-only reading of the sheets not fed (``Sheet.formulas``), which reads
    no value. A sheet the loader has read for itself can still be fed: its cells are handed on
    from ``xlio`` again, unrecorded, and a loop the caller is still running when the loader reads
    its sheet hands on the rest of its cells unrecorded. The result is the same whatever the
    order; a sheet read twice costs only the time of that second reading.

    Example::

        with xlio.open(path) as book:
            loader = xlrecalc.Loader(book)
            for sheet in book.sheets:
                for cell in loader.cells(sheet):
                    ...  # the caller's own use of the cell
            workbook = loader.finish()

    Args:
        book: An open ``xlio`` workbook, which the caller opens and closes. After :meth:`finish`,
            which reads every sheet not read yet, it may be closed. After :meth:`workbook`
            alone, a sheet not read yet is read from it when a value needs it, and that read
            raises ``ValueError`` once it is closed. Its archive limits are the ones it was
            opened with. A sheet's merged ranges, which can block a dynamic array's spill, are
            read while it is open only for the sheets holding a dynamic array; a dynamic array
            that spills later, once it is closed, on another sheet (one set with
            :meth:`Workbook.set_formula`) is reported as uncomputed (``Report.uncomputed``, its
            label naming the merged cells) rather than spilled over a merge that cannot be seen.
            :func:`load`'s workbook reads them again from the file it keeps.
        recalc_on_load: As for :func:`load`: ``"excel"``, Excel's rule on opening; ``"full"``;
            ``"off"`` (``"always"`` and ``"never"``, deprecated).
        limits: The computing limits (``max_array_cells``, ``max_iteration_evaluations``,
            ``max_function_steps``); the archive limits are the book's.
        platform: As for :func:`load`.
        regional_settings: As for :func:`load`.
        functions: As for :func:`load`.
        now: The clock, as for :func:`load`.

    The workbook :meth:`workbook` returns is computed and edited as any other, but has no file
    to copy, so :meth:`Workbook.save` raises; :func:`recalculate` writes a file's values.
    """

    def __init__(
        self,
        book: xlio.Workbook,
        *,
        recalc_on_load: RecalcOnLoadArg = "excel",
        limits: ReadLimits | None = None,
        platform: str | xlformat.Platform | None = None,
        regional_settings: xlformat.RegionalSettings | None = None,
        functions: Functions | None = None,
        now: dt.datetime | None = None,
    ) -> None:
        name, regional = resolve(platform, regional_settings)
        self._loader = _Loader(
            book,
            recalc_on_load=recalc_value(recalc_on_load, stacklevel=2),
            limits=limits,
            platform=name,
            regional_settings=regional,
            functions=functions,
            now=now,
        )
        self._limits = limits
        self._workbook: Workbook | None = None

    def cells(self, sheet: xlio.Sheet, *, rich: bool = False) -> Iterator[xlio.Cell]:
        """Each cell of a sheet, as ``sheet.cells(rich=rich)`` gives it, recorded as it passes.

        Valid for each sheet once, in any order, at any time: also after :meth:`workbook` or
        :meth:`finish`. A sheet the loader has already read is handed on unrecorded.

        Args:
            sheet: One of the book's sheets; a chart sheet passes no cells.
            rich: As for ``xlio``'s ``Sheet.cells``: give string cells their runs and phonetic
                guides (``Cell.rich``). What is recorded is the same either way, and a sheet the
                loader reads for itself is read without them.

        Raises:
            ValueError: The sheet is not the book's, or was fed already.
        """
        return self._loader.cells(sheet, rich=rich)

    @property
    def opening(self) -> Opening | None:
        """What the load computes on opening, ``"all"``, ``"some"`` or ``"none"`` formulas.

        :class:`RecalcCheck`'s answer, from the same rule and the same facts about the formulas,
        so a caller using a ``Loader`` needs no ``RecalcCheck``. Asked before every sheet is
        fed, it reads the formulas of the sheets not fed (``Sheet.formulas``, no values) to
        answer; ``None`` only once the book is closed with the answer still depending on a sheet
        not read. A formula Excel refuses in a file is left out (Excel refuses the file);
        ``RecalcCheck`` cannot tell one.
        """
        return self._loader.opening

    def workbook(self) -> Workbook:
        """The workbook, the same each call; a sheet not fed is read when a value needs it.

        Where the opening rule answers ``"some"``, or with iterative calculation, every sheet not
        fed, or left part-way, is read now. :attr:`Workbook.report`, :meth:`Workbook.recalculate`,
        :meth:`Workbook.set` and :meth:`Workbook.set_formula` read and compile every sheet not
        yet read, since they cover the whole workbook. The book stays open while a sheet not read
        yet may be needed; :meth:`finish` reads every one.

        Raises:
            ValueError: A sheet must be read, and the book is closed (here, or from a
                :class:`Workbook` method).
        """
        if self._workbook is None:
            self._workbook = Workbook(self._loader.settle(), None, self._limits)
        return self._workbook

    def finish(self) -> Workbook:
        """:meth:`workbook`, at the end of the caller's reading, with every sheet not read yet read.

        The same object as :meth:`workbook` returns. Every sheet not fed, or left part-way, is
        read now, so the book may be closed afterwards: the workbook reads nothing more from it.
        Where the opening rule answers ``"none"``, formulas are still compiled only when needed,
        from what was read.

        Raises:
            ValueError: :meth:`finish` was called already, or a sheet must be read and the
                book is closed.
        """
        self._loader.finish()
        return self.workbook()
