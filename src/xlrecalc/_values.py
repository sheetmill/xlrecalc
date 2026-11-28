"""Excel's value types that Python has no type for (ARCHITECTURE.md §4.1 and §4.2)."""

from __future__ import annotations

import enum
from collections.abc import Iterator
from typing import Any, ClassVar, Final

import xlformat

__all__ = ["BLANK", "Areas", "ErrorValue", "Lambda", "Ref", "Value"]

USUAL: Final = {
    "#NULL!": 1, "#DIV/0!": 2, "#VALUE!": 3, "#REF!": 4, "#NAME?": 5, "#NUM!": 6, "#N/A": 7,
    "#GETTING_DATA": 8, "#SPILL!": 9, "#CONNECT!": 10, "#BLOCKED!": 11, "#UNKNOWN!": 12,
    "#FIELD!": 13, "#CALC!": 14, "#BUSY!": 16, "#PYTHON!": 19, "#TIMEOUT!": 20,
}  # fmt: skip
"""Each text Excel shows for an error and its usual ``ERROR.TYPE``, what a formula gives (xlio's
capture ``error_kinds``, on both platforms)."""
LEGACY: Final = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")
"""The seven codes a file's cell holds plainly and a criterion's text names (capture
``error_text``)."""
_NAMES: Final = {
    "NULL": "#NULL!", "DIV0": "#DIV/0!", "VALUE": "#VALUE!", "REF": "#REF!", "NAME": "#NAME?",
    "NUM": "#NUM!", "NA": "#N/A", "GETTING_DATA": "#GETTING_DATA", "SPILL": "#SPILL!",
    "CONNECT": "#CONNECT!", "BLOCKED": "#BLOCKED!", "UNKNOWN": "#UNKNOWN!", "FIELD": "#FIELD!",
    "CALC": "#CALC!", "BUSY": "#BUSY!", "PYTHON": "#PYTHON!", "TIMEOUT": "#TIMEOUT!",
}  # fmt: skip


class ErrorValue:
    """An Excel error value: the text Excel shows and its ``ERROR.TYPE``. Not a ``str``.

    One text can stand for more than one error: a file's rich value can hold ``#CALC!`` with
    ``ERROR.TYPE`` 15, where a computed ``#CALC!`` gives 14. The constants (``ErrorValue.NA``,
    ``ErrorValue.CALC``, ...) are the usual pair of each text, what a formula gives;
    ``ErrorValue("#N/A")`` is ``ErrorValue.NA``, and ``ErrorValue("#CALC!", 15)`` makes another
    pair. Errors are interned: each pair is one object.

    An error equals only an error with the same pair, never its text: ``ErrorValue.NA == "#N/A"``
    is false, as Excel keeps the error and the text apart (capture ``error_text``). Test for an
    error with ``isinstance(value, ErrorValue)``. ``str()`` gives the text; ``repr()`` names the
    constant (``ErrorValue.NA``) or shows the pair (``ErrorValue('#CALC!', 15)``). Errors of
    other packages are converted with the constructor, never compared: xlio's by its pair,
    ``ErrorValue(e.text, e.error_type)``; xlformat's by its pair where it is one, and by its text,
    ``ErrorValue(str(e))``, where it is an enum of texts.

    Args:
        text: One of the texts Excel shows for an error, as the constants hold them.
        error_type: Its ``ERROR.TYPE``, a non-negative ``int``; ``None``, the text's usual one.

    Raises:
        ValueError: ``text`` is not one of the constants' texts (``#EXTERNAL!`` is not: no form
            of it in xlio's capture ``error_kinds`` is an error), or ``error_type`` is not a
            non-negative ``int`` (a ``bool`` is not).

    Attributes:
        text: The text Excel shows (``"#N/A"``).
        error_type: The number ``ERROR.TYPE`` gives (7).
    """

    __slots__ = ("error_type", "text")
    text: str
    error_type: int
    _interned: ClassVar[dict[tuple[str, int], ErrorValue]] = {}

    NULL: ClassVar[ErrorValue]
    DIV0: ClassVar[ErrorValue]
    VALUE: ClassVar[ErrorValue]
    REF: ClassVar[ErrorValue]
    NAME: ClassVar[ErrorValue]
    NUM: ClassVar[ErrorValue]
    NA: ClassVar[ErrorValue]
    GETTING_DATA: ClassVar[ErrorValue]
    SPILL: ClassVar[ErrorValue]
    CONNECT: ClassVar[ErrorValue]
    BLOCKED: ClassVar[ErrorValue]
    UNKNOWN: ClassVar[ErrorValue]
    FIELD: ClassVar[ErrorValue]
    CALC: ClassVar[ErrorValue]
    BUSY: ClassVar[ErrorValue]
    PYTHON: ClassVar[ErrorValue]
    TIMEOUT: ClassVar[ErrorValue]

    def __new__(cls, text: str, error_type: int | None = None) -> ErrorValue:
        if not isinstance(text, str) or text not in USUAL:
            raise ValueError(f"not an error Excel shows: {text!r}")
        if error_type is None:
            error_type = USUAL[text]
        elif isinstance(error_type, bool) or not isinstance(error_type, int) or error_type < 0:
            raise ValueError(f"ERROR.TYPE is a non-negative int, not {error_type!r}")
        key = (str(text), int(error_type))
        known = cls._interned.get(key)
        if known is None:
            known = object.__new__(cls)
            object.__setattr__(known, "text", key[0])
            object.__setattr__(known, "error_type", key[1])
            known = cls._interned.setdefault(key, known)
        return known

    def __setattr__(self, name: str, value: object) -> None:
        raise AttributeError("ErrorValue is immutable")

    def __delattr__(self, name: str) -> None:
        raise AttributeError("ErrorValue is immutable")

    def __reduce__(self) -> tuple[type[ErrorValue], tuple[str, int]]:
        return (ErrorValue, (self.text, self.error_type))

    def __eq__(self, other: object) -> bool:
        if not isinstance(other, ErrorValue):
            return NotImplemented
        return self.text == other.text and self.error_type == other.error_type

    def __hash__(self) -> int:
        return hash((self.text, self.error_type))

    def __repr__(self) -> str:
        name = _CONSTANT_NAMES.get((self.text, self.error_type))
        if name is not None:
            return f"ErrorValue.{name}"
        return f"ErrorValue({self.text!r}, {self.error_type!r})"

    def __str__(self) -> str:
        return self.text

    def to_xlformat(self) -> xlformat.ExcelError:
        """The same error as xlformat's ``ExcelError``.

        By its pair, or by its text alone where xlformat's error is an enum of texts.
        """
        if _XLFORMAT_ENUM:
            return xlformat.ExcelError(self.text)
        return xlformat.ExcelError(self.text, self.error_type)  # type: ignore[call-arg, unused-ignore]


_XLFORMAT_ENUM: Final = isinstance(xlformat.ExcelError, enum.EnumMeta)
"""Whether the installed xlformat's error is an enum of texts (xlformat 0.12.0 and earlier) rather
than a pair of ``text`` and ``error_type``; the requirement admits both shapes."""
_CONSTANT_NAMES: Final = {(text, USUAL[text]): name for name, text in _NAMES.items()}


def from_xlformat(error: xlformat.ExcelError) -> ErrorValue:
    """The package's error for one of xlformat's.

    By its pair where xlformat's error is a pair of ``text`` and ``error_type``, and by its text
    alone where it is an enum of texts: ``ErrorValue(str(error))``, the text's usual pair.

    Raises:
        ValueError: A text the package does not know as an error (``#EXTERNAL!``).
    """
    if _XLFORMAT_ENUM:
        return ErrorValue(str(error))
    return ErrorValue(error.text, error.error_type)  # type: ignore[attr-defined, unused-ignore]


class _Blank:
    """An empty cell: 0, ``""`` or FALSE by what it meets. Distinct from ``""`` and 0."""

    __slots__ = ()
    _instance: ClassVar[_Blank | None] = None

    def __new__(cls) -> _Blank:
        if cls._instance is None:
            cls._instance = object.__new__(cls)
        return cls._instance

    def __repr__(self) -> str:
        return "BLANK"

    def __reduce__(self) -> str:
        return "BLANK"


BLANK: Final = _Blank()


for _name, _text in _NAMES.items():
    setattr(ErrorValue, _name, ErrorValue(_text))
del _name, _text


class Lambda:
    """A function value made by ``LAMBDA`` (ARCHITECTURE.md §5.4): never a cell's value.

    ``body`` is the compiled body, a function of ``(ctx, r, c, E)`` returning a value or, when
    the body calls a function value itself, a generator the call stack in ``Ops`` runs;
    ``env`` the environment the ``LAMBDA`` was evaluated in, so a body reads the names around
    it (a closure); ``r`` and ``c`` the cell it was made in. Its ``required`` parameters come
    first, then the optional ones (``[y]``), ``total`` in all; a call of it costs ``cost`` of
    Excel's recursion budget while it runs.
    """

    __slots__ = ("body", "c", "cost", "env", "r", "required", "total")

    def __init__(
        self, body: Any, env: Any, r: int, c: int, required: int, total: int, cost: int
    ) -> None:
        self.body, self.env, self.r, self.c = body, env, r, c
        self.required, self.total, self.cost = required, total, cost

    def __repr__(self) -> str:
        return f"Lambda({self.required}/{self.total})"


class Areas:
    """A reference of several areas during evaluation: a 3-D reference or a union.

    A 3-D reference is one :class:`Ref` per sheet of its span, in tab order; a union
    (``(A1:A3,C1:C3)``, ``union`` true) its areas as written, nested unions flattened, on one
    sheet (ARCHITECTURE.md §7.3). The functions that read the areas receive them (the registry's
    ``_AREAS`` and ``_UNION_AREAS`` tables, from captures ``three_d`` and ``unions``); as a value
    a 3-D reference is ``#REF!`` and a union ``#VALUE!``.
    """

    __slots__ = ("refs", "union")

    def __init__(self, refs: tuple[Ref, ...], union: bool = False) -> None:
        self.refs = refs
        self.union = union

    @property
    def as_value(self) -> ErrorValue:
        """The reference as one value, in an operator or as a formula's result."""
        return ErrorValue.VALUE if self.union else ErrorValue.REF


class Ref:
    """A reference during evaluation: a box of cells on one sheet, 0-based and inclusive.

    It reads its cells through ``source`` (the engine: ``get(sheet, row, col)`` and
    ``box(sheet, r1, c1, r2, c2)``), and exists only while a formula is being evaluated.
    """

    __slots__ = ("c1", "c2", "r1", "r2", "sheet", "source")

    def __init__(self, source: object, sheet: int, r1: int, c1: int, r2: int, c2: int) -> None:
        self.source = source
        self.sheet = sheet
        self.r1, self.c1 = min(r1, r2), min(c1, c2)
        self.r2, self.c2 = max(r1, r2), max(c1, c2)

    @property
    def rows(self) -> int:
        return self.r2 - self.r1 + 1

    @property
    def columns(self) -> int:
        return self.c2 - self.c1 + 1

    def value(self, row: int, col: int) -> Value:
        """The cell at (row, col), offsets from the box's top-left corner."""
        return self.source.get(self.sheet, self.r1 + row, self.c1 + col)  # type: ignore[attr-defined, no-any-return]

    def cells(self) -> Iterator[tuple[int, int, Value]]:
        """Non-blank cells, row-major, as (row offset, col offset, value)."""
        for r, c, v in self.source.box(self.sheet, self.r1, self.c1, self.r2, self.c2):  # type: ignore[attr-defined]
            yield r - self.r1, c - self.c1, v

    def walk(self) -> Iterator[tuple[int, int, Value]]:
        """Non-blank cells as ``cells`` yields them, checked one by one as they are reached.

        For a search that stops at what it finds: it depends only on the cells it reached.
        """
        for r, c, v in self.source.walk(self.sheet, self.r1, self.c1, self.r2, self.c2):  # type: ignore[attr-defined]
            yield r - self.r1, c - self.c1, v

    def values(self) -> list[Value]:
        """The non-blank values, row-major, as ``cells`` yields them, in one list."""
        return self.source.values(self.sheet, self.r1, self.c1, self.r2, self.c2)  # type: ignore[attr-defined, no-any-return]

    def check(self) -> None:
        """Check the box as reading all of it would, without reading it (``OFFSET``, §6.3)."""
        self.source.box(self.sheet, self.r1, self.c1, self.r2, self.c2)  # type: ignore[attr-defined]

    def is_cell(self) -> bool:
        return self.r1 == self.r2 and self.c1 == self.c2

    def __repr__(self) -> str:
        return f"Ref({self.sheet}, {self.r1}, {self.c1}, {self.r2}, {self.c2})"


Value = float | str | bool | ErrorValue | _Blank
"""A cell value: number, text, logical, error or blank (arrays come with spill)."""
