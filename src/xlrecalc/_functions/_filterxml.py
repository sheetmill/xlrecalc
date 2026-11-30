"""FILTERXML, as Excel for Windows computes it (capture ``filterxml_family``).

Excel for Mac does not know the function (``#NAME?``, ``xlrecalc._functions._UNKNOWN``). XPath is
:mod:`xlrecalc._xpath`'s; a construct it does not cover is reported.
"""

from __future__ import annotations

from typing import Any

from xlrecalc._coerce import Context
from xlrecalc._functions._registry import function
from xlrecalc._numtext import text_to_number
from xlrecalc._values import ErrorValue
from xlrecalc._xpath import InvalidError, Node, UnsupportedError, select

VALUE = ErrorValue.VALUE


def _value(node: Node, ctx: Context) -> Any:
    """A selected node as a cell value: its text as a typed entry reads it, or ``#VALUE!``.

    An element gives its text when it holds text only, an attribute its value; an element with
    element children, an empty one and a text node are ``#VALUE!``.
    """
    if node.kind == "attr":
        text = node.value
    elif node.kind == "elem":
        kinds = {c.kind for c in node.children}
        if "elem" in kinds:
            return VALUE
        if "comment" in kinds:
            return ctx.unsupported("FILTERXML of an element holding a comment")  # type: ignore[attr-defined]
        text = node.string()
    elif node.kind == "comment":
        return ctx.unsupported("FILTERXML of a comment")  # type: ignore[attr-defined]
    else:
        return VALUE
    if not text.strip():
        return VALUE
    if text.strip().upper() in ("TRUE", "FALSE"):
        return text.strip().upper() == "TRUE"
    n = text_to_number(text, ctx.quirks, date1904=ctx.date1904, today=ctx.today)
    return text if n is None else n


@function("_xlfn.FILTERXML", "value", "value", category="web", legacy_single=True)
def FILTERXML(ctx: Context, xml: Any, path: Any) -> Any:
    """The values the XPath ``path`` selects in ``xml``, as a column; one alone as a value.

    Both arguments must be text (a number is ``#VALUE!``). No node selected, XML or XPath that
    Excel rejects, and an XPath whose result is no node-set are ``#VALUE!``.
    """
    if not isinstance(xml, str) or not isinstance(path, str):
        return VALUE
    try:
        nodes = select(xml, path)
    except InvalidError:
        return VALUE
    except UnsupportedError as why:
        return ctx.unsupported(f"FILTERXML's {why}")  # type: ignore[attr-defined]
    if not nodes:
        return VALUE
    values = [_value(n, ctx) for n in nodes]
    return values[0] if len(values) == 1 else tuple((v,) for v in values)
