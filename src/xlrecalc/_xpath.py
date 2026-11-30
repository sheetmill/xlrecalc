"""XPath 1.0 over a parsed XML text, as ``FILTERXML`` needs it (Excel for Windows' MSXML).

``select(xml, path)`` gives the nodes ``path`` selects, in document order, or raises
``InvalidError`` (Excel's ``#VALUE!``: XML or XPath it rejects, or a result that is not a
node-set) or ``UnsupportedError`` (what this evaluator does not cover: the cell is reported). As
MSXML parses by default, text nodes holding only whitespace are left out; a name test without a
prefix matches an element of any namespace by its local name, and a prefix is the document's own
(capture ``filterxml_family``). The tree is walked with explicit stacks; the parser nests at most
``_DEPTH`` levels of expression.
"""

from __future__ import annotations

import math
import re
import xml.etree.ElementTree as ET
from collections.abc import Callable
from typing import Any, cast

from xlrecalc._arith import plain_sum

__all__ = ["InvalidError", "Node", "UnsupportedError", "select"]

_DEPTH = 64


class InvalidError(Exception):
    """XML or XPath that MSXML rejects, or a result that is not a node-set."""


class UnsupportedError(Exception):
    """An XPath construct this evaluator does not cover; the message names it."""


class Node:
    """A node of the document: ``kind`` is doc, elem, text, attr or comment."""

    __slots__ = ("attrs", "children", "kind", "local", "order", "parent", "uri", "value")

    def __init__(self, kind: str, local: str = "", uri: str = "", value: str = "") -> None:
        self.kind, self.local, self.uri, self.value = kind, local, uri, value
        self.parent: Node | None = None
        self.children: list[Node] = []
        self.attrs: list[Node] = []
        self.order = 0

    def string(self) -> str:
        """The XPath string-value."""
        if self.kind in ("text", "attr", "comment"):
            return self.value
        out: list[str] = []
        stack = list(reversed(self.children))
        while stack:
            n = stack.pop()
            if n.kind == "text":
                out.append(n.value)
            elif n.kind == "elem":
                stack.extend(reversed(n.children))
        return "".join(out)


def _split(tag: str) -> tuple[str, str]:
    if tag.startswith("{"):
        uri, _, local = tag[1:].partition("}")
        return uri, local
    return "", tag


def _parse(xml: str) -> tuple[Node, dict[str, str]]:
    """The document node and the namespace prefixes the document declares."""
    prefixes: dict[str, str] = {}
    try:
        puller: Any = ET.XMLPullParser(events=("start-ns",))
        puller.feed(xml)
        puller.close()
        for event in puller.read_events():
            prefix, uri = cast(tuple[str, str], cast(Any, event)[1])
            prefixes.setdefault(prefix, uri)
        parser = ET.XMLParser(target=ET.TreeBuilder(insert_comments=True))
        parser.feed(xml)
        root = parser.close()
    except ET.ParseError as error:
        raise InvalidError(str(error)) from None
    doc = Node("doc")

    def text(value: str | None, parent: Node) -> None:
        if value and value.strip():  # whitespace alone is no text node, as MSXML parses
            t = Node("text", value=value)
            t.parent = parent
            parent.children.append(t)

    def make(element: Any, parent: Node) -> Node:
        if element.tag is ET.Comment:
            node = Node("comment", value=element.text or "")
        else:
            uri, local = _split(element.tag)
            node = Node("elem", local, uri)
            for name, value in element.attrib.items():
                a_uri, a_local = _split(name)
                attr = Node("attr", a_local, a_uri, value)
                attr.parent = node
                node.attrs.append(attr)
        node.parent = parent
        parent.children.append(node)
        return node

    stack = [(root, make(root, doc))]
    while stack:
        element, node = stack.pop()
        if node.kind != "elem":
            continue
        text(element.text, node)
        filled = []
        for child in element:
            filled.append((child, make(child, node)))
            text(child.tail, node)
        stack.extend(reversed(filled))
    _number(doc)
    return doc, prefixes


def _number(doc: Node) -> None:
    order = 0
    stack = [doc]
    while stack:
        n = stack.pop()
        n.order = order
        order += 1
        for a in n.attrs:
            a.order = order
            order += 1
        stack.extend(reversed(n.children))


# Tokens ----------------------------------------------------------------------------------------

_TOKEN = re.compile(
    r"\s*(?:(?P<num>\d+(?:\.\d*)?|\.\d+)|(?P<lit>'[^']*'|\"[^\"]*\")"
    r"|(?P<op>//|::|\.\.|!=|<=|>=|[/()\[\]@,|.*=<>+\-$])"
    r"|(?P<name>[A-Za-z_][\w.\-]*(?::(?:[A-Za-z_][\w.\-]*|\*))?))"
)


def _tokens(path: str) -> list[tuple[str, str]]:
    out: list[tuple[str, str]] = []
    i = 0
    while i < len(path):
        if path[i:].strip() == "":
            break
        m = _TOKEN.match(path, i)
        if m is None or m.end() == i:
            raise InvalidError(f"XPath at {path[i:]!r}")
        kind = m.lastgroup or ""
        out.append((kind, m[kind]))
        i = m.end()
    return out


_AXES = {
    "child", "descendant", "descendant-or-self", "self", "parent", "ancestor",
    "ancestor-or-self", "following-sibling", "preceding-sibling", "attribute", "following",
    "preceding",
}  # fmt: skip
_NODE_TYPES = {"node", "text", "comment"}


class _Parser:
    """XPath 1.0 into closures over a context ``(node, position, size)``."""

    def __init__(self, path: str, prefixes: dict[str, str]) -> None:
        self.toks = _tokens(path)
        self.i = 0
        self.depth = 0
        self.prefixes = prefixes

    def peek(self, k: int = 0) -> tuple[str, str]:
        j = self.i + k
        return self.toks[j] if j < len(self.toks) else ("", "")

    def take(self, value: str | None = None) -> tuple[str, str]:
        tok = self.peek()
        if tok == ("", "") or (value is not None and tok[1] != value):
            raise InvalidError(f"XPath expects {value!r}")
        self.i += 1
        return tok

    def operator(self, *names: str) -> str | None:
        kind, value = self.peek()
        if value in names and (kind == "op" or (kind == "name" and self._operator_position())):
            self.i += 1
            return value
        return None

    def _operator_position(self) -> bool:
        if self.i == 0:
            return False
        kind, value = self.toks[self.i - 1]
        return not (kind == "op" and value in ("@", "::", "(", "[", ",", "/", "//", "|")) and not (
            kind == "op" and value in ("and", "or", "=", "!=", "<", "<=", ">", ">=", "+", "-")
        )

    def parse(self) -> Callable[[Any], Any]:
        expr = self.expr()
        if self.i != len(self.toks):
            raise InvalidError("XPath has more after its end")
        return expr

    def expr(self) -> Callable[[Any], Any]:
        self.depth += 1
        if self.depth > _DEPTH:
            raise UnsupportedError("an XPath nested past 64 levels")
        try:
            return self._binary(0)
        finally:
            self.depth -= 1

    _LEVELS = (("or",), ("and",), ("=", "!="), ("<", "<=", ">", ">="), ("+", "-"),
               ("*", "div", "mod"))  # fmt: skip

    def _binary(self, level: int) -> Callable[[Any], Any]:
        if level == len(self._LEVELS):
            return self.unary()
        left = self._binary(level + 1)
        while True:
            op = self.operator(*self._LEVELS[level])
            if op is None:
                return left
            right = self._binary(level + 1)
            left = _combine(op, left, right)

    def unary(self) -> Callable[[Any], Any]:
        if self.peek() == ("op", "-"):
            self.i += 1
            inner = self.unary()
            return lambda c: -_to_number(inner(c))
        return self.union()

    def union(self) -> Callable[[Any], Any]:
        first = self.path()
        parts = [first]
        while self.peek() == ("op", "|"):
            self.i += 1
            parts.append(self.path())
        if len(parts) == 1:
            return first

        def joined(c: Any) -> Any:
            found: dict[int, Node] = {}
            for p in parts:
                v = p(c)
                if not isinstance(v, list):
                    raise InvalidError("| of a value that is not a node-set")
                for n in v:
                    found[id(n)] = n
            return sorted(found.values(), key=lambda n: n.order)

        return joined

    def path(self) -> Callable[[Any], Any]:
        kind, value = self.peek()
        if kind == "op" and value in ("/", "//"):
            self.i += 1
            if value == "/" and not self._step_starts():
                return lambda c: [_root(c[0])]
            steps = self.steps(value == "//")
            return lambda c: _walk([_root(c[0])], steps)
        if self._step_starts():
            steps = self.steps(False)
            return lambda c: _walk([c[0]], steps)
        primary = self.filter_expr()
        if self.peek()[1] in ("/", "//"):
            sep = self.take()[1]
            steps = self.steps(sep == "//")

            def chained(c: Any) -> Any:
                start = primary(c)
                if not isinstance(start, list):
                    raise InvalidError("a path from a value that is not a node-set")
                return _walk(start, steps)

            return chained
        return primary

    def _step_starts(self) -> bool:
        kind, value = self.peek()
        if kind == "op":
            return value in (".", "..", "@", "*")
        if kind == "name":
            nxt = self.peek(1)
            if nxt == ("op", "::"):
                return True
            if nxt == ("op", "("):
                return value in _NODE_TYPES
            return True
        return False

    def filter_expr(self) -> Callable[[Any], Any]:
        kind, value = self.peek()
        if kind == "num":
            self.i += 1
            x = float(value)
            base: Callable[[Any], Any] = lambda c: x  # noqa: E731
        elif kind == "lit":
            self.i += 1
            s = value[1:-1]
            base = lambda c: s  # noqa: E731
        elif value == "(":
            self.i += 1
            inner = self.expr()
            self.take(")")
            base = inner
        elif kind == "name" and self.peek(1) == ("op", "("):
            base = self.call()
        elif value == "$":
            raise UnsupportedError("an XPath variable")
        else:
            raise InvalidError(f"XPath at {value!r}")
        predicates = self.predicates()
        if not predicates:
            return base

        def filtered(c: Any) -> Any:
            v = base(c)
            if not isinstance(v, list):
                raise InvalidError("a predicate on a value that is not a node-set")
            return _filter(v, predicates)

        return filtered

    def predicates(self) -> list[Callable[[Any], Any]]:
        out = []
        while self.peek() == ("op", "["):
            self.i += 1
            out.append(self.expr())
            self.take("]")
        return out

    def steps(self, descend_first: bool) -> list[tuple[str, Any, list[Any]]]:
        steps: list[tuple[str, Any, list[Any]]] = []
        if descend_first:
            steps.append(("descendant-or-self", ("type", "node"), []))
        while True:
            steps.append(self.step())
            sep = self.peek()
            if sep == ("op", "/"):
                self.i += 1
            elif sep == ("op", "//"):
                self.i += 1
                steps.append(("descendant-or-self", ("type", "node"), []))
            else:
                return steps

    def step(self) -> tuple[str, Any, list[Any]]:
        kind, value = self.peek()
        if value == ".":
            self.i += 1
            return ("self", ("type", "node"), [])
        if value == "..":
            self.i += 1
            return ("parent", ("type", "node"), [])
        axis = "child"
        if value == "@":
            self.i += 1
            axis = "attribute"
        elif kind == "name" and self.peek(1) == ("op", "::"):
            if value not in _AXES:
                raise (UnsupportedError if value == "namespace" else InvalidError)(f"axis {value}")
            axis = value
            self.i += 2
        kind, value = self.take()
        if kind == "op" and value == "*":
            test: Any = ("name", None, None)
        elif kind == "name" and self.peek() == ("op", "(") and value in _NODE_TYPES:
            self.i += 1
            self.take(")")
            test = ("type", value)
        elif kind == "name" and value == "processing-instruction":
            raise UnsupportedError("processing-instruction()")
        elif kind == "name":
            prefix, _, local = value.rpartition(":")
            if prefix:
                if prefix not in self.prefixes:
                    raise InvalidError(f"prefix {prefix}")
                test = ("name", self.prefixes[prefix], None if local == "*" else local)
            else:
                test = ("name", None, local)
        else:
            raise InvalidError(f"XPath step at {value!r}")
        return (axis, test, self.predicates())

    def call(self) -> Callable[[Any], Any]:
        name = self.take()[1]
        self.take("(")
        args: list[Callable[[Any], Any]] = []
        if self.peek() != ("op", ")"):
            args.append(self.expr())
            while self.peek() == ("op", ","):
                self.i += 1
                args.append(self.expr())
        self.take(")")
        fn = _FUNCTIONS.get(name)
        if fn is None:
            raise UnsupportedError(f"the XPath function {name}()")
        return lambda c: fn(c, [a(c) for a in args])


def _root(n: Node) -> Node:
    while n.parent is not None:
        n = n.parent
    return n


def _axis(n: Node, axis: str) -> list[Node]:
    if axis == "child":
        return n.children
    if axis == "attribute":
        return n.attrs
    if axis == "self":
        return [n]
    if axis == "parent":
        return [] if n.parent is None else [n.parent]
    if axis in ("ancestor", "ancestor-or-self"):
        out = [n] if axis == "ancestor-or-self" else []
        p = n.parent
        while p is not None:
            out.append(p)
            p = p.parent
        return out
    if axis in ("descendant", "descendant-or-self"):
        out = [n] if axis == "descendant-or-self" else []
        stack = list(reversed(n.children))
        while stack:
            d = stack.pop()
            out.append(d)
            stack.extend(reversed(d.children))
        return out
    if axis in ("following-sibling", "preceding-sibling"):
        if n.parent is None or n.kind == "attr":
            return []
        sibs = n.parent.children
        k = next(i for i, s in enumerate(sibs) if s is n)
        return sibs[k + 1 :] if axis == "following-sibling" else list(reversed(sibs[:k]))
    raise UnsupportedError(f"the {axis} axis")


def _matches(n: Node, axis: str, test: Any) -> bool:
    if test[0] == "type":
        return bool(test[1] == "node" or n.kind == test[1])
    principal = "attr" if axis == "attribute" else "elem"
    if n.kind != principal:
        return False
    _, uri, local = test
    return (local is None or n.local == local) and (uri is None or n.uri == uri)


def _walk(start: list[Node], steps: list[tuple[str, Any, list[Any]]]) -> list[Node]:
    current = start
    for axis, test, predicates in steps:
        found: dict[int, Node] = {}
        for n in current:
            selected = [m for m in _axis(n, axis) if _matches(m, axis, test)]
            for m in _filter(selected, predicates):
                found[id(m)] = m
        current = sorted(found.values(), key=lambda m: m.order)
    return current


def _filter(nodes: list[Node], predicates: list[Callable[[Any], Any]]) -> list[Node]:
    for pred in predicates:
        size = len(nodes)
        kept = []
        for k, n in enumerate(nodes, 1):
            v = pred((n, k, size))
            if (v == k) if isinstance(v, float) else _to_bool(v):
                kept.append(n)
        nodes = kept
    return nodes


# Values ------------------------------------------------------------------------------------------


def _to_string(v: Any) -> str:
    if isinstance(v, list):
        return v[0].string() if v else ""
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, float):
        if math.isnan(v):
            return "NaN"
        if math.isinf(v):
            return "Infinity" if v > 0 else "-Infinity"
        return str(int(v)) if v == int(v) else repr(v)
    return str(v)


_XNUM = re.compile(r"\s*-?(\d+(\.\d*)?|\.\d+)\s*")


def _to_number(v: Any) -> float:
    if isinstance(v, float):
        return v
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    s = _to_string(v)
    return float(s) if _XNUM.fullmatch(s) else math.nan


def _to_bool(v: Any) -> bool:
    if isinstance(v, list):
        return bool(v)
    if isinstance(v, float):
        return v != 0 and not math.isnan(v)
    if isinstance(v, bool):
        return v
    return bool(v != "")


def _compare(op: str, a: Any, b: Any) -> bool:
    if isinstance(a, list) or isinstance(b, list):
        if isinstance(a, list) and isinstance(b, list):
            return any(_compare(op, x.string(), y.string()) for x in a for y in b)
        if isinstance(a, list):
            if isinstance(b, bool):
                return _compare(op, bool(a), b)
            return any(
                _compare(op, x.string() if isinstance(b, str) else _to_number(x.string()), b)
                for x in a
            )
        if isinstance(a, bool):
            return _compare(op, a, bool(b))
        return any(
            _compare(op, a, y.string() if isinstance(a, str) else _to_number(y.string())) for y in b
        )
    if op in ("=", "!="):
        if isinstance(a, bool) or isinstance(b, bool):
            x, y = _to_bool(a), _to_bool(b)
        elif isinstance(a, float) or isinstance(b, float):
            x, y = _to_number(a), _to_number(b)  # type: ignore[assignment]
        else:
            x, y = _to_string(a), _to_string(b)  # type: ignore[assignment]
        return (x == y) if op == "=" else (x != y)
    x, y = _to_number(a), _to_number(b)  # type: ignore[assignment]
    return {"<": x < y, "<=": x <= y, ">": x > y, ">=": x >= y}[op]


def _combine(
    op: str, left: Callable[[Any], Any], right: Callable[[Any], Any]
) -> Callable[[Any], Any]:
    if op == "or":
        return lambda c: _to_bool(left(c)) or _to_bool(right(c))
    if op == "and":
        return lambda c: _to_bool(left(c)) and _to_bool(right(c))
    if op in ("=", "!=", "<", "<=", ">", ">="):
        return lambda c: _compare(op, left(c), right(c))

    def arith(c: Any) -> float:
        x, y = _to_number(left(c)), _to_number(right(c))
        if op == "+":
            return x + y
        if op == "-":
            return x - y
        if op == "*":
            return x * y
        if op == "div":
            return (
                x / y
                if y
                else (
                    math.nan
                    if x == 0 or math.isnan(x)
                    else math.copysign(math.inf, x) * (1 if str(y)[0] != "-" else -1)
                )
            )
        return math.fmod(x, y) if y else math.nan

    return arith


def _nodes(v: Any) -> list[Node]:
    if not isinstance(v, list):
        raise InvalidError("a node-set is needed")
    return v


def _optional_node(c: Any, args: list[Any]) -> Node | None:
    if not args:
        node: Node = c[0]
        return node
    nodes = _nodes(args[0])
    return nodes[0] if nodes else None


def _local_name(c: Any, args: list[Any]) -> str:
    n = _optional_node(c, args)
    return "" if n is None or n.kind not in ("elem", "attr") else n.local


def _name(c: Any, args: list[Any]) -> str:
    n = _optional_node(c, args)
    if n is not None and n.uri:
        raise UnsupportedError("name() of a node in a namespace")
    return _local_name(c, args)


def _string(c: Any, args: list[Any]) -> str:
    return c[0].string() if not args else _to_string(args[0])


def _substring(c: Any, args: list[Any]) -> str:
    s = _to_string(args[0])
    start = _round(_to_number(args[1]))
    end = start + _round(_to_number(args[2])) if len(args) > 2 else math.inf
    return "".join(ch for k, ch in enumerate(s, 1) if start <= k < end)


def _round(x: float) -> float:
    return x if math.isnan(x) or math.isinf(x) else math.floor(x + 0.5)


def _translate(c: Any, args: list[Any]) -> str:
    s, a, b = (_to_string(v) for v in args)
    table: dict[int, int | None] = {}
    for k, ch in enumerate(a):
        table.setdefault(ord(ch), ord(b[k]) if k < len(b) else None)
    return s.translate(table)


_FUNCTIONS: dict[str, Callable[[Any, list[Any]], Any]] = {
    "last": lambda c, a: float(c[2]),
    "position": lambda c, a: float(c[1]),
    "count": lambda c, a: float(len(_nodes(a[0]))),
    "local-name": _local_name,
    "name": _name,
    "string": _string,
    "concat": lambda c, a: "".join(_to_string(v) for v in a),
    "starts-with": lambda c, a: _to_string(a[0]).startswith(_to_string(a[1])),
    "contains": lambda c, a: _to_string(a[1]) in _to_string(a[0]),
    "substring-before": lambda c, a: (
        _to_string(a[0]).partition(_to_string(a[1]))[0]
        if _to_string(a[1]) in _to_string(a[0])
        else ""
    ),
    "substring-after": lambda c, a: (
        _to_string(a[0]).partition(_to_string(a[1]))[2]
        if _to_string(a[1]) in _to_string(a[0])
        else ""
    ),
    "substring": _substring,
    "string-length": lambda c, a: float(len(c[0].string() if not a else _to_string(a[0]))),
    "normalize-space": lambda c, a: " ".join(
        (c[0].string() if not a else _to_string(a[0])).split()
    ),
    "translate": _translate,
    "not": lambda c, a: not _to_bool(a[0]),
    "true": lambda c, a: True,
    "false": lambda c, a: False,
    "boolean": lambda c, a: _to_bool(a[0]),
    "number": lambda c, a: _to_number(c[0].string() if not a else a[0]),
    "sum": lambda c, a: plain_sum([_to_number(n.string()) for n in _nodes(a[0])]),
    "floor": lambda c, a: (
        math.floor(_to_number(a[0])) * 1.0 if math.isfinite(_to_number(a[0])) else _to_number(a[0])
    ),
    "ceiling": lambda c, a: (
        math.ceil(_to_number(a[0])) * 1.0 if math.isfinite(_to_number(a[0])) else _to_number(a[0])
    ),
    "round": lambda c, a: _round(_to_number(a[0])),
}


def select(xml: str, path: str) -> list[Node]:
    """The nodes ``path`` selects in ``xml``, in document order."""
    doc, prefixes = _parse(xml)
    try:
        expr = _Parser(path, prefixes).parse()
        result = expr((doc, 1, 1))
    except (IndexError, KeyError, TypeError, ValueError) as error:  # an argument missing
        raise InvalidError(str(error)) from None
    if not isinstance(result, list):
        raise InvalidError("the XPath gives no node-set")
    return result
