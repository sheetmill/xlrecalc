"""Where Excel shows ``@`` in a legacy formula's text (capture ``formulatext_at``).

Excel for Microsoft 365 shows a formula from a file without dynamic-array marks as it would
compute it in a legacy cell, writing ``@`` (implicit intersection) where that one value is taken:

- before a reference to more than one cell, or an array constant of more than one element, where
  a value is expected: the whole formula, an operator's operand, and an argument of a function's
  value parameter (``=@A1:A3``, ``=@A1:A3+1``, ``=LEN(@A1:A3)``, ``=COUNTIF(A1:A3,@A1:A3)``,
  ``=TRANSPOSE(@A1:A3)``). A parameter that takes a reference takes the range as it is
  (``=SUM(A1:A3)``), but an operator inside it computes on values (``=SUM(@A1:A3*@B1:B3)``); a
  parameter that takes an array keeps operators on arrays (``=SUMPRODUCT(A1:A3*2)``);
- before a call that may give more than one cell, where a value is expected: a function that
  makes arrays (``=@SEQUENCE(2)``), ``INDIRECT``, a spill reference, and calls whose shape their
  arguments decide (``=@INDEX(A1:A3,0)`` but ``=INDEX(A1:A3,1)``; ``OFFSET``, ``ROW``,
  ``COLUMN``, ``CHOOSE``, ``XLOOKUP``, ``LET`` and ``CELL`` likewise).

- a defined name is the shape of what it names: a reference's, an array constant's, and for a
  formula whether it would show ``@`` itself (``=@Many``, ``=One``, ``=SUM(Many)``); a table's
  column of data rows taken as a value is shown as that row's cell (``=T[@A]+1``), other parts of
  a table by their shape (``=@T[#Headers]``, ``=@T``) (capture ``formulatext_names``);
- ``IF`` and ``IFNA`` take their branches as they are and show ``@`` before the call when a
  branch may be more than one cell (``=@IF(B1>0,A1:A3,0)``), where ``IFERROR`` shows it before
  the branch; a parenthesized range shows it inside the parentheses (``=(@A1:A3)+1``); a union
  never shows it; ``CELL``, ``TRIMRANGE`` and ``REGEXEXTRACT`` show it always; a ``LAMBDA``
  called in place shows it before the call and before each use of a parameter taken as a value
  (``=@LAMBDA(x,@x+1)(A1)``).

The registry's argument kinds give each parameter's class: ``number``, ``value``, ``text``,
``logical``, ``key`` and ``matrix`` take a value, ``raw`` a reference, ``array`` an array.
Where the capture does not decide (a name scoped by a sheet, a table's column of one data row, a
``LET`` name taken as a value, a shape the arguments leave open), :func:`at_edits` gives ``None``
and the formula is reported rather than guessed.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Mapping
from contextvars import ContextVar
from dataclasses import dataclass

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
    Union,
)
from xlrecalc._grammar._structured import TableInfo, escape_column, parse_structured
from xlrecalc._grammar._structured import box as structured_box
from xlrecalc._grammar._tokens import Kind

_ROWS, _COLS = 1_048_576, 16_384
_VALUE, _STRICT, _RAW, _ARRAY = range(4)
"""Contexts: a value; a value where a mark is not captured (reported); a reference; an array."""

_CONTEXT = {
    "number": _VALUE,
    "value": _VALUE,
    "text": _VALUE,
    "logical": _VALUE,
    "key": _VALUE,
    "matrix": _VALUE,  # TRANSPOSE's argument shows @ (=@TRANSPOSE(@A1:A3))
    "raw": _RAW,
    "array": _ARRAY,
}
_BRANCH_VALUES = frozenset({"IFERROR"})  # whose branch arguments the capture shows taking a value
_BRANCH_CALLS = frozenset({"IF", "_XLFN.IFNA"})  # @ before the call when a branch may be many
_ALWAYS = frozenset({"INDIRECT", "_XLFN.ANCHORARRAY", "CELL", "_XLFN.TRIMRANGE",
                     "_XLFN.REGEXEXTRACT"})  # fmt: skip
_UNDECIDED = frozenset({"_XLFN.FILTERXML"})
_NAME_DEPTH = 8
"""How deep names naming names are followed before the formula is reported."""
_CELL = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)")
_COLUMNS = re.compile(r"\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})")
_ROW_SPAN = re.compile(r"\$?(\d+):\$?(\d+)")

Box = tuple[int, int, int, int]
Shape = tuple[int, int]


class _UndecidedError(Exception):
    """The capture does not decide where this formula shows ``@``."""


@dataclass(frozen=True, slots=True)
class Workbook:
    """What the shapes of names and structured references rest on.

    ``names`` gives a workbook-scoped defined name's definition, parsed, or ``None``; ``tables``
    maps each table's folded name to its place.
    """

    names: Callable[[str], Node | None]
    tables: Mapping[str, TableInfo]


_BOOK: ContextVar[tuple[Workbook | None, int]] = ContextVar("_BOOK", default=(None, 0))


def at_positions(root: Node, book: Workbook | None = None) -> list[int] | None:
    """The positions in the formula's text before which Excel shows ``@``, in ascending order.

    ``None`` where the capture does not decide, or where the formula's text changes otherwise
    (a table's column shown as one row's cell: :func:`at_edits`).
    """
    edits = at_edits(root, book)
    if edits is None or any(text != "@" for _, _, text in edits):
        return None
    return [p for p, _, _ in edits]


def at_edits(root: Node, book: Workbook | None = None) -> list[tuple[int, int, str]] | None:
    """Excel's changes to a legacy formula's text: (start, end, new text), in ascending order.

    An ``@`` is inserted (start equals end); a table's column taken as a value is replaced by
    that row's form. ``None`` where the capture does not decide.
    """
    outer, depth = _BOOK.get()
    token = _BOOK.set((book if book is not None else outer, depth))
    try:
        marks, rewrites = _walk(root)
    except _UndecidedError:
        return None
    finally:
        _BOOK.reset(token)
    edits = [(p, p, "@") for p in marks] + [(a, b, t) for a, (b, t) in rewrites.items()]
    return sorted(edits)


def _walk(root: Node) -> tuple[set[int], dict[int, tuple[int, str]]]:
    marks: set[int] = set()
    rewrites: dict[int, tuple[int, str]] = {}
    none: frozenset[str] = frozenset()
    stack: list[tuple[Node, int, frozenset[str]]] = [(root, _VALUE, none)]
    while stack:
        node, ctx, params = stack.pop()
        taking_value = ctx in (_VALUE, _STRICT)
        if isinstance(node, Group):
            stack.append((node.inner, ctx, params))  # @ inside the parentheses: (@A1:A3)
            continue
        if isinstance(node, Union):  # taken as a value shows none, as any other (capture)
            continue
        if isinstance(node, (Leaf, Missing)):
            continue
        if isinstance(node, Invoke):
            if not taking_value or ctx == _STRICT:
                raise _UndecidedError
            lam = node.callee
            if not (isinstance(lam, Call) and _name(lam) == "_XLFN.LAMBDA" and lam.args):
                raise _UndecidedError
            marks.add(_start(node))
            bound = frozenset(_param(a) for a in lam.args[:-1])
            stack.append((lam.args[-1], _VALUE, params | bound))
            stack.extend((a, _RAW, params) for a in node.args)
            continue
        if isinstance(node, Reference) and node.token.kind is Kind.NAME:
            if not taking_value:
                continue
            folded = node.token.text.casefold()
            if node.prefix is None and folded in params:  # a LAMBDA's parameter: any shape
                if ctx == _STRICT:
                    raise _UndecidedError
                marks.add(_start(node))
                continue
            if _name_many(node):
                if ctx == _STRICT:
                    raise _UndecidedError
                marks.add(_start(node))
            continue
        if isinstance(node, Reference) and node.token.kind is Kind.STRUCTURED:
            if not taking_value:
                continue
            row_form = _this_row(node)
            if row_form is not None:
                if ctx == _STRICT:
                    raise _UndecidedError
                start = _start(node)
                rewrites[start] = (start + len(node.token.text), row_form)
                continue
        if _is_reference(node) or isinstance(node, ArrayConstant):
            if not taking_value:
                continue
            shape = _shape(node)
            if shape is None:
                raise _UndecidedError
            if shape != (1, 1):
                if ctx == _STRICT:
                    raise _UndecidedError
                marks.add(_start(node))
            continue
        if isinstance(node, (Prefix, Postfix)):
            stack.append((node.operand, ctx if ctx != _RAW else _VALUE, params))
            continue
        if isinstance(node, Binary):  # an operator other than a range's
            inner = ctx if ctx != _RAW else _VALUE
            stack.append((node.right, inner, params))
            stack.append((node.left, inner, params))
            continue
        assert isinstance(node, Call)
        many, contexts = _call(node)
        if taking_value and many:
            if ctx == _STRICT:
                raise _UndecidedError
            marks.add(_start(node))
        for arg, arg_ctx in zip(node.args, contexts, strict=True):
            if arg_ctx is not None:
                stack.append((arg, arg_ctx, params))
    return marks, rewrites


def _param(node: Node) -> str:
    """A ``LAMBDA`` parameter's folded name."""
    if isinstance(node, Reference) and node.token.kind is Kind.NAME and node.prefix is None:
        return node.token.text.casefold()
    raise _UndecidedError


def _name_many(node: Reference) -> bool:
    """Whether a defined name may be more than one cell: whether its definition shows ``@``.

    Names naming names are followed :data:`_NAME_DEPTH` deep.
    """
    book, depth = _BOOK.get()
    text = node.token.text
    if book is None or node.prefix is not None or text.casefold().startswith("_xlpm."):
        raise _UndecidedError
    definition = book.names(text)
    if definition is None or depth >= _NAME_DEPTH:
        raise _UndecidedError
    token = _BOOK.set((book, depth + 1))
    try:
        marks, rewrites = _walk(definition)
    finally:
        _BOOK.reset(token)
    return bool(marks or rewrites)


def _name_shape(node: Reference) -> Shape | None:
    """The shape of the reference or array constant a defined name gives, or ``None``."""
    book, depth = _BOOK.get()
    text = node.token.text
    if book is None or node.prefix is not None or depth >= _NAME_DEPTH:
        return None
    definition = book.names(text)
    if definition is None:
        return None
    token = _BOOK.set((book, depth + 1))
    try:
        return _value_shape(definition)
    finally:
        _BOOK.reset(token)


def _table_box(node: Reference) -> tuple[TableInfo, tuple[int, int, int, int], bool] | None:
    """A qualified structured reference's table, box and whether it is a column of data rows.

    ``None`` for one Excel's text does not show (an unqualified or unknown one, a part not
    captured).
    """
    book, _ = _BOOK.get()
    spec = parse_structured(node.token.text)
    if book is None or spec is None or spec.table is None or node.prefix is not None:
        return None
    table = book.tables.get(spec.table.casefold())
    found = structured_box(spec, book.tables) if table is not None else None
    if table is None or found is None:
        return None
    if found.this_row:  # one row's cells: one cell for one column
        if found.c1 != found.c2:
            return None
        return table, (found.r1, found.c1, found.r1, found.c2), False
    if spec.parts - {"#data", "#headers"}:
        return None
    data = not spec.parts or spec.parts == {"#data"}
    column = data and spec.first is not None and (spec.last or spec.first) == spec.first
    return table, (found.r1, found.c1, found.r2, found.c2), column


def _this_row(node: Reference) -> str | None:
    """A table's column of data rows taken as a value: its row form (``T[[#This Row],[A]]``).

    ``None`` for another structured reference; a column of one data row is not captured.
    """
    found = _table_box(node)
    if found is None:
        if parse_structured(node.token.text) is not None and _structured_shape(node) is None:
            raise _UndecidedError
        return None
    _, (r1, _, r2, _), column = found
    if not column:
        return None
    if r1 == r2:
        raise _UndecidedError
    spec = parse_structured(node.token.text)
    assert spec is not None
    assert spec.first is not None
    name = node.token.text[: node.token.text.index("[")]
    return f"{name}[[#This Row],{escape_column(spec.first)}]"


def _structured_shape(node: Reference) -> Shape | None:
    found = _table_box(node)
    if found is None:
        return None
    r1, c1, r2, c2 = found[1]
    return (r2 - r1 + 1, c2 - c1 + 1)


def _start(node: Node) -> int:
    from xlrecalc._grammar._nodes import tokens

    return next(tokens(node)).pos


def _name(call: Call) -> str:
    return call.name.text.upper()


def _call(call: Call) -> tuple[bool, list[int | None]]:
    """Whether the call may give more than one cell, and each argument's context."""
    from xlrecalc._formula._codegen import kind_at
    from xlrecalc._functions._registry import REGISTRY, SPECS

    name = _name(call)
    if name not in REGISTRY and "_XLFN." + name in REGISTRY:  # written bare: shown as Excel's
        name = "_XLFN." + name  # (capture formulatext_names: =@IFNA(A1:A3,0) from IFNA bare)
    fn = REGISTRY.get(name)
    if fn is None or name in _UNDECIDED or call.prefix is not None:
        raise _UndecidedError
    if name in _BRANCH_CALLS:
        return _branches(name, call.args)
    kinds: tuple[str, ...] = fn.kinds  # type: ignore[attr-defined]
    cycle: int = fn.cycle  # type: ignore[attr-defined]
    contexts: list[int | None] = []
    for i in range(len(call.args)):
        kind = kind_at(kinds, i, cycle) if kinds else "raw"
        if kind == "branch":
            contexts.append(_VALUE if name in _BRANCH_VALUES else _STRICT)
        else:
            contexts.append(_CONTEXT.get(kind, _STRICT))
    args = call.args
    if name == "_XLFN.LET":
        return _let(args), [None if i % 2 == 0 and i < len(args) - 1 else _RAW
                            for i in range(len(args))]  # fmt: skip
    if name == "CHOOSE":
        contexts = [_VALUE, *[_RAW for _ in args[1:]]]  # the choices are taken as given
        shapes = [_value_shape(a) for a in args[1:]]
        if any(s is not None and s != (1, 1) for s in shapes):
            return True, contexts
        if any(s is None for s in shapes):
            raise _UndecidedError
        return False, contexts
    if name == "_XLFN.XLOOKUP":
        return _xlookup(args), contexts
    if SPECS[name].makes_array or name in _ALWAYS:
        return True, contexts
    if name == "INDEX":
        return _index(args), contexts
    if name == "OFFSET":
        return _offset(args), contexts
    if name in ("ROW", "COLUMN"):
        if not args or isinstance(args[0], Missing):
            return False, contexts
        shape = _shape(args[0]) if _is_reference(args[0]) else None
        if shape is None:
            raise _UndecidedError
        return (shape[0] if name == "ROW" else shape[1]) > 1, contexts
    return False, contexts


def _branches(name: str, args: list[Node]) -> tuple[bool, list[int | None]]:
    """``IF`` and ``IFNA``: the branches taken as they are, ``@`` before the call for a range.

    ``IF``'s condition takes a value; ``IFNA``'s first argument is a branch.
    """
    first = 1 if name == "IF" else 0
    contexts: list[int | None] = [_VALUE if i < first else _RAW for i in range(len(args))]
    many = False
    for arg in args[first:]:
        many = many or _may_be_many(arg)
    return many, contexts


def _may_be_many(node: Node) -> bool:
    """Whether a branch may be more than one cell."""
    while isinstance(node, Group):
        node = node.inner
    if isinstance(node, (Leaf, Missing)):
        return False
    if isinstance(node, Reference) and node.token.kind is Kind.NAME:
        return _name_many(node)
    if isinstance(node, Call):
        return _call(node)[0]
    shape = _value_shape(node)
    if shape is None:
        raise _UndecidedError
    return shape != (1, 1)


def _let(args: list[Node]) -> bool:
    """Whether a ``LET``'s result may be more than one cell: by its last argument.

    A name bound to a reference or an array constant has its shape; a call, its own; a nested
    ``LET``, its last argument's.
    """
    while True:
        body = args[-1]
        while isinstance(body, Group):
            body = body.inner
        if isinstance(body, Call) and _name(body) == "_XLFN.LET" and body.args:
            args = body.args
            continue
        break
    if isinstance(body, Reference) and body.token.kind is Kind.NAME and body.prefix is None:
        bound = {
            name.token.text.casefold(): value
            for name, value in zip(args[0:-1:2], args[1:-1:2], strict=True)
            if isinstance(name, Reference)
        }
        value = bound.get(body.token.text.casefold())
        shape = _value_shape(value) if value is not None else None
        if shape is None:
            raise _UndecidedError
        return shape != (1, 1)
    if isinstance(body, Call):  # not a LET: its own shape
        return _call(body)[0]
    if isinstance(body, Leaf):
        return False
    raise _UndecidedError


def _literal(node: Node) -> float | None:
    """A number written in the formula (``2``, ``-1``), else ``None``."""
    sign = 1.0
    while isinstance(node, Prefix) and node.op.text in "+-":
        sign = -sign if node.op.text == "-" else sign
        node = node.operand
    if isinstance(node, Leaf) and node.token.kind is Kind.NUMBER:
        return sign * float(node.token.text)
    return None


def _index(args: list[Node]) -> bool:
    """``INDEX``'s shape: a 0 row or column takes the whole of it (captured), else one."""
    base: Node = args[0]
    while isinstance(base, Group):
        base = base.inner
    if isinstance(base, Union):
        area = _literal(args[3]) if len(args) > 3 else 1.0
        if area is None or not 1 <= area <= len(base.items):
            raise _UndecidedError
        base = base.items[int(area) - 1]
    shape = _value_shape(base)
    if shape is None:
        raise _UndecidedError
    rows, cols = shape
    given = list(args[1:3])
    row = given[0] if given else None
    col = given[1] if len(given) > 1 else None
    if col is None or isinstance(col, Missing):  # one index: the row, or a single row's column
        if row is None or isinstance(row, Missing) or (rows > 1 and cols > 1):
            raise _UndecidedError
        k = _literal(row)
        return k == 0 and max(rows, cols) > 1
    if row is None or isinstance(row, Missing):
        raise _UndecidedError
    r, c = _literal(row), _literal(col)
    return (r == 0 and rows > 1) or (c == 0 and cols > 1)


def _offset(args: list[Node]) -> bool:
    """``OFFSET``'s shape: its height and width, or the base reference's."""
    shape = _shape(args[0]) if _is_reference(args[0]) else None
    if shape is None:
        raise _UndecidedError
    size = []
    for i, base in ((3, shape[0]), (4, shape[1])):
        if len(args) <= i or isinstance(args[i], Missing):
            size.append(float(base))
            continue
        k = _literal(args[i])
        if k is None:
            raise _UndecidedError
        size.append(abs(k))
    return size != [1.0, 1.0]


def _xlookup(args: list[Node]) -> bool:
    """Whether ``XLOOKUP`` gives more than one cell: a row or column of its return array."""
    if len(args) < 3:
        raise _UndecidedError
    look, back = _value_shape(args[1]), _value_shape(args[2])
    if look is None or back is None:
        raise _UndecidedError
    if look[1] == 1 and look[0] > 1:  # down a column: one row of the return array
        return back[1] > 1
    if look[0] == 1 and look[1] > 1:  # along a row: one column of it
        return back[0] > 1
    raise _UndecidedError


def _value_shape(node: Node) -> Shape | None:
    while isinstance(node, Group):
        node = node.inner
    if isinstance(node, Reference) and node.token.kind is Kind.STRUCTURED:
        return _structured_shape(node)
    if isinstance(node, Reference) and node.token.kind is Kind.NAME:
        return _name_shape(node)
    if _is_reference(node) or isinstance(node, ArrayConstant):
        return _shape(node)
    if isinstance(node, Leaf):
        return (1, 1)
    return None


def _is_reference(node: Node) -> bool:
    if isinstance(node, Reference):
        return True
    return isinstance(node, Binary) and (node.op is None or node.op.text == ":")


def _shape(node: Node) -> Shape | None:
    """The rows and columns a reference, a union or an array constant spans, if known."""
    if isinstance(node, ArrayConstant):
        rows = len(node.rows)
        return (rows, len(node.rows[0])) if rows else None
    if isinstance(node, Union):
        return None
    if isinstance(node, Reference) and node.token.kind is Kind.STRUCTURED:
        return _structured_shape(node)
    box = _box(node)
    return None if box is None else (box[2] - box[0] + 1, box[3] - box[1] + 1)


def _box(node: Node) -> Box | None:
    """The cells a reference spans: rows and columns from 0, as (r1, c1, r2, c2)."""
    if isinstance(node, Reference):
        text, kind = node.token.text, node.token.kind
        if kind is Kind.CELL and (m := _CELL.fullmatch(text)):
            r, c = int(m[2]) - 1, _column(m[1])
            return (r, c, r, c)
        if kind is Kind.COLUMNS and (m := _COLUMNS.fullmatch(text)):
            a, b = sorted((_column(m[1]), _column(m[2])))
            return (0, a, _ROWS - 1, b)
        if kind is Kind.ROWS and (m := _ROW_SPAN.fullmatch(text)):
            a, b = sorted((int(m[1]) - 1, int(m[2]) - 1))
            return (a, 0, b, _COLS - 1)
        return None
    if isinstance(node, Binary) and _is_reference(node.left) and _is_reference(node.right):
        left, right = _box(node.left), _box(node.right)
        if left is None or right is None:
            return None
        if node.op is not None:  # A1:B3, the box spanning both
            return (min(left[0], right[0]), min(left[1], right[1]),
                    max(left[2], right[2]), max(left[3], right[3]))  # fmt: skip
        box = (max(left[0], right[0]), max(left[1], right[1]),
               min(left[2], right[2]), min(left[3], right[3]))  # fmt: skip
        return box if box[0] <= box[2] and box[1] <= box[3] else None
    return None


def _column(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n - 1
