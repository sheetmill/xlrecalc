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

The registry's argument kinds give each parameter's class: ``number``, ``value``, ``text``,
``logical``, ``key`` and ``matrix`` take a value, ``raw`` a reference, ``array`` an array.
Where the capture does not decide (a defined name, a structured reference, a union taken as a
value, an ``IF`` branch, a shape the arguments leave open), :func:`at_positions` gives ``None``
and the formula is reported rather than guessed.
"""

from __future__ import annotations

import re

from xlrecalc._formula._nodes import (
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
from xlrecalc._formula._tokens import Kind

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
_ALWAYS = frozenset({"INDIRECT", "_XLFN.ANCHORARRAY"})
_UNDECIDED = frozenset({"_XLFN.TRIMRANGE", "_XLFN.REGEXEXTRACT", "_XLFN.FILTERXML"})
_CELL = re.compile(r"\$?([A-Za-z]{1,3})\$?(\d+)")
_COLUMNS = re.compile(r"\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})")
_ROW_SPAN = re.compile(r"\$?(\d+):\$?(\d+)")

Box = tuple[int, int, int, int]
Shape = tuple[int, int]


class _UndecidedError(Exception):
    """The capture does not decide where this formula shows ``@``."""


def at_positions(root: Node) -> list[int] | None:
    """The positions in the formula's text before which Excel shows ``@``, in ascending order.

    ``None`` where the capture does not decide.
    """
    try:
        return sorted(_marks(root))
    except _UndecidedError:
        return None


def _marks(root: Node) -> set[int]:
    marks: set[int] = set()
    stack: list[tuple[Node, int]] = [(root, _VALUE)]
    while stack:
        node, ctx = stack.pop()
        if isinstance(node, Group):
            # a parenthesized range taken as a value is not captured
            stack.append((node.inner, _STRICT if ctx in (_VALUE, _STRICT) else ctx))
            continue
        if isinstance(node, (Leaf, Missing)):
            continue
        if isinstance(node, Invoke):
            raise _UndecidedError
        taking_value = ctx in (_VALUE, _STRICT)
        if _is_reference(node) or isinstance(node, (ArrayConstant, Union)):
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
            stack.append((node.operand, ctx if ctx != _RAW else _VALUE))
            continue
        if isinstance(node, Binary):  # an operator other than a range's
            inner = ctx if ctx != _RAW else _VALUE
            stack.append((node.right, inner))
            stack.append((node.left, inner))
            continue
        assert isinstance(node, Call)
        many, contexts = _call(node)
        if taking_value and many:
            if ctx == _STRICT:
                raise _UndecidedError
            marks.add(_start(node))
        for arg, arg_ctx in zip(node.args, contexts, strict=True):
            if arg_ctx is not None:
                stack.append((arg, arg_ctx))
    return marks


def _start(node: Node) -> int:
    from xlrecalc._formula._nodes import tokens

    return next(tokens(node)).pos


def _name(call: Call) -> str:
    return call.name.text.upper()


def _call(call: Call) -> tuple[bool, list[int | None]]:
    """Whether the call may give more than one cell, and each argument's context."""
    from xlrecalc._formula._codegen import kind_at
    from xlrecalc._functions._registry import REGISTRY, SPECS

    name = _name(call)
    fn = REGISTRY.get(name)
    if fn is None or name in _UNDECIDED or call.prefix is not None:
        raise _UndecidedError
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
        contexts[0] = _STRICT  # an array of lookup values is not captured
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
    if name == "CELL":  # captured with a range only: @CELL("row",A1:A3)
        shape = _shape(args[1]) if len(args) > 1 and _is_reference(args[1]) else None
        if shape is None or shape == (1, 1):
            raise _UndecidedError
        return True, contexts
    return False, contexts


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
