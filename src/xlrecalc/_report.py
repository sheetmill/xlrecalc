"""What a recalculation could not do, and the cells it names (ARCHITECTURE.md §7.6)."""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from typing import Literal, NamedTuple

from xlrecalc._grammar._sheets import sheet_prefix

__all__ = ["CellRef", "CellState", "CellStatus", "Report", "column_letters"]


def column_letters(col: int) -> str:
    """A 1-based column number as letters: 1 is ``A``, 28 is ``AB``."""
    letters = ""
    while col:
        col, rest = divmod(col - 1, 26)
        letters = chr(65 + rest) + letters
    return letters


class CellRef(NamedTuple):
    """A cell of a workbook: sheet name, row and column, both 1-based.

    ``str()`` gives the address as Excel writes it, the sheet quoted when its name needs it:

    >>> str(CellRef("Sheet 1", 7, 2))
    "'Sheet 1'!B7"
    """

    sheet: str
    row: int
    col: int

    def __str__(self) -> str:
        return f"{sheet_prefix(self.sheet)}{column_letters(self.col)}{self.row}"


CellState = Literal["constant", "computed", "uncomputed", "kept", "circular", "refused"]


@dataclass(frozen=True, slots=True)
class CellStatus:
    """What :attr:`Workbook.report` says of one cell, as :meth:`Workbook.status` gives it.

    ``state`` is, in this order: ``"refused"``, the cell is in ``Report.refused``;
    ``"uncomputed"``, in ``Report.uncomputed``; ``"circular"``, in ``Report.circular``;
    ``"kept"``, in ``Report.from_kept`` (it holds the file's value of a function or feature
    not implemented, or was computed from one); ``"computed"``, any other formula cell (its
    value is the engine's: computed, or the file's value where the opening rule trusts it, as
    Excel shows it); ``"constant"``, a cell without a formula, as Excel's Go To Special names
    one.

    Attributes:
        state: The cell's state, as above.
        labels: The functions or features not implemented, or the limits passed, by the
            cell's own formula: keys of ``Report.unsupported``.
        error: The internal error caught evaluating the cell (``Report.exceptions``).
        refusal: Why Excel refuses the cell's formula in a file (``Report.refused``).
        inherited: ``True`` when an ``"uncomputed"`` or ``"kept"`` state comes from a precedent
            rather than from the cell's own formula (which then has no ``labels`` or ``error``).
        anchor: For a cell an array formula fills, that formula's cell, whose status this is;
            ``None`` otherwise.
    """

    state: CellState
    labels: tuple[str, ...] = ()
    error: str | None = None
    refusal: str | None = None
    inherited: bool = False
    anchor: CellRef | None = None


@dataclass
class Report:
    """What a recalculation could not do: the cells it left as they were, and why.

    The report accumulates over the recalculations of one workbook. Cells are ``CellRef``
    values. ``refused`` and ``exceptions`` are in sheet, row and column order, and
    ``unsupported`` in the order of its labels' text, however the workbook was read and computed.

    The report describes what evaluation has found so far. Read before the cells are evaluated
    (values read one by one, or none yet), it names only what the evaluated cells and the
    formulas' own text show: a cell computed from a kept value is in ``from_kept`` once it has
    been evaluated, and what a formula reads through ``OFFSET`` or ``INDIRECT`` is known once it
    has. :meth:`Workbook.status` evaluates the cell it is asked about first. A report read after
    the statuses of the cells that matter, or after :meth:`Workbook.recalculate`, which evaluates
    every stale cell, is the complete one.

    Attributes:
        unsupported: Unsupported function or feature, and the number of cells using it. A run
            of iterative calculation that would pass ``ReadLimits.max_iteration_evaluations``
            counts its cells under a label naming that limit. A name Excel writes with a file
            prefix, called without it (``XLOOKUP`` for ``_xlfn.XLOOKUP``), is ``#NAME?`` as in
            Excel, and its cells are counted under a label saying so; in a file Excel saved, or
            one holding a VBA project, it is a macro's or an add-in's function, kept and counted
            under a label saying that.
        exceptions: Cells where an internal error was caught, with the error; such a cell is
            ``#VALUE!`` and uncomputed.
        circular: Cells on a circular reference or depending on one, with iterative calculation
            off. Excel leaves them uncalculated: they keep the value the file holds, and one
            without a value is the empty text (0 for a formula set through the API).
        from_kept: A cell holding the cached value of a function or feature not implemented, and
            every cell computed from one. Such a value is right if the file's value is. After a
            change upstream of that formula, the file's value is out of date: the cells leave this
            set for ``uncomputed``. A change that removes the reliance takes them out altogether.
            The two sets never overlap.
        refused: Cells whose formula Excel refuses in a file, with the reason. They keep their
            cached value and are written as they were; Excel's repair turns each into a
            constant holding that value when it opens the file.
        uncomputed: Cells whose value could not be computed (an unsupported function or
            feature without a cached value, a caught internal error, a run of iterative
            calculation past its limit, or an uncomputed precedent). A written file keeps their
            cached values as they were. An array formula is named by its first cell, and the
            cells of its range keep their values with it.
        notes: What the caller's function overrides changed about the workbook's evaluation
            (``functions=``): cells evaluated on load because they call an overridden function,
            or kept with ``recalc_on_load="off"``, and functions made volatile or not.
    """

    unsupported: Counter[str] = field(default_factory=Counter)
    exceptions: dict[CellRef, str] = field(default_factory=dict)
    circular: set[CellRef] = field(default_factory=set)
    from_kept: set[CellRef] = field(default_factory=set)
    refused: dict[CellRef, str] = field(default_factory=dict)
    uncomputed: set[CellRef] = field(default_factory=set)
    notes: list[str] = field(default_factory=list)

    @property
    def reasons(self) -> dict[str, str]:
        """Each label of ``unsupported`` with the class of its reason (:func:`reason`)."""
        return {label: reason(label) for label in self.unsupported}


NEEDS_OVERRIDE = "needs an override"
NOT_IMPLEMENTED = "not implemented"
CUSTOM_FUNCTION = "custom function"
DECLINED = "declined by an override"
DECLINED_CUSTOM = "declined by a custom function"
LIMIT = "limit"
PARTIAL = "partial"


def reason(label: str) -> str:
    """The class of an ``unsupported`` label.

    ``"needs an override"``: a function that needs something outside the workbook (``WEBSERVICE``,
    ``RTD``, the ``CUBE`` functions...), computed only through ``Functions.override``; ``"not
    implemented"``: another of Excel's functions the package does not compute; ``"custom
    function"``: a name Excel does not have itself, a macro's or an add-in's function
    (``Functions.custom`` supplies it); ``"declined by an override"`` or ``"declined by a custom
    function"``, the caller's own raising ``UnsupportedError``; ``"limit"``: past one of
    ``ReadLimits``' limits; ``"partial"``: a case of a function or a form the package does not
    compute.
    """
    from xlrecalc._custom import PROVIDERS
    from xlrecalc._functions._excel_names import EXCEL_NAMES

    if label.endswith("declined by its override"):
        return DECLINED
    if label.endswith("declined by its custom function"):
        return DECLINED_CUSTOM
    if label.startswith(
        ("an array of more than", "function steps past", "iterative calculation past")
    ):
        return LIMIT
    if "a macro's or an add-in's function" in label:
        return CUSTOM_FUNCTION
    name = label.upper()
    for prefix in ("_XLFN._XLWS.", "_XLFN."):
        name = name.removeprefix(prefix)
    if name in PROVIDERS:
        return NEEDS_OVERRIDE
    if name in EXCEL_NAMES:
        return NOT_IMPLEMENTED
    if _NAME.fullmatch(label):  # a name Excel does not have: a macro's or an add-in's
        return CUSTOM_FUNCTION
    return PARTIAL


_NAME = re.compile(r"[A-Za-z_\\][A-Za-z0-9_.\\]*")
