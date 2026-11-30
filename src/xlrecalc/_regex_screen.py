r"""The worst case of a regular expression's search, estimated before ``re`` runs it.

Excel's regular expressions are PCRE2's, which stop a search past a match limit: past about
1,000,000 steps Excel gives ``#VALUE!`` (capture ``regex_limit``, Excel for Mac and Excel for
Windows, which agree). ``re`` has no such limit, and a pattern that backtracks can run for hours
on a short text. Before a search, :func:`passes` estimates its worst case from the pattern's shape
and the text's length; a search whose estimate passes Excel's limit is not run, and the cell is
reported, keeping its value. The estimate is not PCRE2's step count (which counts what PCRE2's own
optimizations leave), and it errs toward reporting: a search that would finish soon may be
reported, one estimated within the limit runs in ``re`` as it is.

The shapes:

- a repetition of something that can be split more than one way (a nested quantifier, an
  alternation whose branches can start alike or match nothing, a backreference) is exponential,
  ``(1 + depth) ** n`` steps from each start for ``n`` characters, ``depth`` the nesting of such
  repetitions. A repeated body of fixed width (``(\\d{3})*``) or one closed by a character no other
  part of it matches (``([a-z]+\\.)+``) splits one way only and is not;
- otherwise ``k`` unbounded quantifiers in a row that can take each other's characters
  (``a*a*a*``, ``.*x.*``) are polynomial, ``n ** k`` steps from each start;
- an unanchored search starts at every position, ``n + 1`` of them.

Characters are compared over the Basic Multilingual Plane. A pattern the stdlib's parser cannot
read is reported.
"""

from __future__ import annotations

import functools
import math
import re
from dataclasses import dataclass, field
from typing import Any

LIMIT = 1_000_000
"""Excel's match limit, about 1,000,000 PCRE2 steps (capture ``regex_limit``)."""

_INF = float("inf")
_PLANE = 0x10000


@functools.cache
def _universe() -> str:
    return "".join(map(chr, range(_PLANE)))


@functools.cache
def _category_mask(name: str) -> int:
    """The characters of a category as a bit mask over the Basic Multilingual Plane."""
    pattern = {
        "DIGIT": r"\d",
        "NOT_DIGIT": r"\D",
        "SPACE": r"\s",
        "NOT_SPACE": r"\S",
        "WORD": r"\w",
        "NOT_WORD": r"\W",
        "LINEBREAK": r"\n",
        "NOT_LINEBREAK": r"[^\n]",
    }[name]
    mask = 0
    for m in re.finditer(pattern, _universe()):
        mask |= 1 << m.start()
    return mask


_ALL = (1 << _PLANE) - 1


def _range_mask(lo: int, hi: int) -> int:
    hi = min(hi, _PLANE - 1)
    return 0 if lo > hi else ((1 << (hi - lo + 1)) - 1) << lo


def _literal_mask(code: int, ignore_case: bool) -> int:
    chars = {chr(code)}
    if ignore_case:
        c = chr(code)
        chars |= {c.lower(), c.upper(), c.casefold(), c.swapcase()}
    mask = 0
    for c in chars:
        if len(c) == 1 and ord(c) < _PLANE:
            mask |= 1 << ord(c)
    return mask or (1 << 0)  # an astral character: a bit standing for it


def _set_mask(items: list[Any], ignore_case: bool) -> int:
    mask, negate = 0, False
    for op, av in items:
        name = str(op)
        if name == "NEGATE":
            negate = True
        elif name == "LITERAL":
            mask |= _literal_mask(av, ignore_case)
        elif name == "RANGE":
            mask |= _range_mask(*av)
            if ignore_case:
                mask |= _range_mask(*av)  # letters' other cases below
                for code in range(av[0], min(av[1], 0x24F) + 1):
                    mask |= _literal_mask(code, True)
        elif name == "CATEGORY":
            mask |= _category_mask(str(av).removeprefix("CATEGORY_").removeprefix("UNI_"))
        else:  # anything else in a set: every character, which errs toward overlapping
            mask = _ALL
    return (_ALL & ~mask) if negate else mask


@dataclass(slots=True)
class _Summary:
    """What a part of a pattern can do, for the estimate."""

    minw: float = 0.0
    maxw: float = 0.0
    chars: int = 0  # every character it may consume
    first: int = 0  # the characters it may start with
    nullable: bool = True
    variable: bool = False  # holds a quantifier of varying count
    ambiguous: bool = False  # holds an alternation whose branches may start alike or be empty
    reference: bool = False  # holds a backreference
    exp: int = 0  # the nesting of repetitions that may split more than one way
    deg: int = 0  # unbounded quantifiers in a row, closed by something that can fail
    open: int = 0  # such quantifiers at the end, with nothing after them that can fail yet
    fails: bool = False  # it can fail to match where it stands (a character, an anchor...)
    repeat: bool = False  # it is an unbounded repetition itself: a factor n in a chain
    count: float = 1.0  # a bounded repetition's number of lengths: its factor in a chain
    const: float = 1.0  # the largest product of bounded factors in a chain within
    vlen: int = 0  # the longest chain of varying parts within, bounded or not
    single: bool = False  # it is one character, always taken
    group: bool = False  # a group: its items stand in its place
    items: list[_Summary] = field(default_factory=list)


def _sequence(given: list[_Summary]) -> _Summary:
    items: list[_Summary] = []
    for i in given:  # a group's items in its place (one level: a group's own are flat)
        items.extend(i.items if i.group else [i])
    s = _Summary(items=items)
    for i in items:  # widths, in characters (inf for unbounded): not Excel's sums
        s.minw += i.minw
        s.maxw += i.maxw
    s.nullable = all(i.nullable for i in items)
    for i in items:
        s.chars |= i.chars
        s.variable |= i.variable
        s.ambiguous |= i.ambiguous
        s.reference |= i.reference
        s.exp = max(s.exp, i.exp)
        s.deg = max(s.deg, i.deg)
        s.const = max(s.const, i.const)
        s.vlen = max(s.vlen, i.vlen)
    for i in items:
        s.first |= i.first
        if not i.nullable:
            break
    s.fails = any(i.fails for i in items)
    chain, factor, length, mask = 0, 1.0, 0, 0  # factors n, bounded factors, parts; characters
    for i in items:
        if i.repeat or i.open or i.count > 1:  # a varying part, or one open at a part's end
            width = max(i.open, 1) if i.repeat or i.open else 0
            # one chain where it can take the chain's characters, or cannot fail: the chain
            # before it is still open, and backtracks over it when something after fails
            if length and (i.chars & mask or not i.fails):
                chain, factor, length = chain + width, factor * i.count, length + 1
                mask |= i.chars
            else:  # a new chain; where its first character can fail, the old one backtracks
                if i.fails:
                    s.deg, s.const = max(s.deg, chain), max(s.const, factor)
                chain, factor, length, mask = width, i.count, 1, i.chars
        elif i.fails:  # something after the chain can fail: the chain backtracks over it
            s.deg, s.const = max(s.deg, chain), max(s.const, factor)
            if i.minw and not i.chars & mask:  # a character the chain cannot take ends it
                chain, factor, length, mask = 0, 1.0, 0, 0
        s.vlen = max(s.vlen, length)
    s.open = chain
    return s


def _delimited(body: _Summary) -> bool:
    r"""A body that begins or ends with one character no other part of it can match.

    Only a body with one varying part at most (and nothing else that splits) splits one way
    between two delimiters: ``(a+a+\.)+`` splits each round's ``a`` run several ways.
    """
    if body.vlen > 1 or body.exp or body.ambiguous or body.reference:
        return False
    parts = body.items
    for k in (0, len(parts) - 1) if parts else ():
        d = parts[k]
        rest = 0
        for j, p in enumerate(parts):
            if j != k:
                rest |= p.chars
        if d.single and not d.chars & rest:
            return True
    return False


def _repeat(lo: int, hi: float, body: _Summary, possessive: bool) -> _Summary:
    s = _Summary()
    s.minw = lo * body.minw
    s.maxw = _INF if hi == _INF and body.maxw > 0 else hi * body.maxw
    s.chars, s.first = body.chars, body.first
    s.nullable = lo == 0 or body.nullable
    s.variable = hi != lo or body.variable
    s.ambiguous, s.reference = body.ambiguous, body.reference
    s.repeat = s.maxw == _INF
    if not s.repeat and s.maxw > s.minw:  # bounded: as many ways as lengths, times its body's
        s.count = (s.maxw - s.minw + 1) * body.const
    s.const, s.vlen = body.const, body.vlen
    delimited = _delimited(body)
    split = (body.variable or body.nullable) and body.minw != body.maxw and not delimited
    risky = hi > 1 and not possessive and (body.ambiguous or body.reference or body.exp or split)
    s.exp = body.exp + (1 if risky else 0)
    s.fails = lo > 0 and body.fails
    inner = max(body.deg, body.open) if hi > 1 else body.deg  # the next round follows the body
    s.deg = inner + 1 if s.repeat and inner and not delimited else inner
    s.open = body.open if hi <= 1 else 0
    return s


def _branch(alternatives: list[_Summary]) -> _Summary:
    s = _Summary()
    s.minw = min(a.minw for a in alternatives)
    s.maxw = max(a.maxw for a in alternatives)
    s.nullable = any(a.nullable for a in alternatives)
    seen = 0
    for a in alternatives:
        s.chars |= a.chars
        s.variable |= a.variable
        s.reference |= a.reference
        s.ambiguous |= a.ambiguous or bool(a.first & seen)
        s.exp = max(s.exp, a.exp)
        s.deg = max(s.deg, a.deg)
        s.open = max(s.open, a.open)
        s.const = max(s.const, a.const, a.count)
        s.vlen = max(s.vlen, a.vlen)
        seen |= a.first
    s.first = seen
    s.variable |= s.minw != s.maxw
    s.ambiguous |= s.nullable and len(alternatives) > 1
    s.fails = all(a.fails for a in alternatives)
    return s


def _char(mask: int) -> _Summary:
    return _Summary(1.0, 1.0, mask, mask, False, single=True, fails=True)


def _zero(inner: _Summary | None = None) -> _Summary:
    """An anchor, or a look-around: it consumes nothing and can fail."""
    s = _Summary(fails=True)
    if inner is not None:  # a look-around: what it does inside, its open end closed by it
        s.variable, s.ambiguous, s.reference = inner.variable, inner.ambiguous, inner.reference
        s.exp, s.deg = inner.exp, max(inner.deg, inner.open)
    return s


def _summarize(parsed: Any, ignore_case: bool, dotall: bool) -> _Summary:
    """The summary of a parsed pattern, built bottom up with a stack of tasks, not recursion."""
    root: list[_Summary] = []
    stack: list[tuple[Any, ...]] = [("sequence", list(parsed), root)]
    while stack:
        task = stack.pop()
        if task[0] == "sequence":
            _, items, out = task
            stack.extend(("item", item, out) for item in reversed(items))
            continue
        if task[0] == "build":
            _, kind, data, built, out = task
            out.append(_finish(kind, data, built))
            continue
        _, (op, av), out = task
        name = str(op)
        children: list[Any] = []
        kind, data = "", None
        if name in ("LITERAL", "NOT_LITERAL"):
            mask = _literal_mask(av, ignore_case)
            out.append(_char(mask if name == "LITERAL" else _ALL & ~mask))
        elif name == "ANY":
            out.append(_char(_ALL if dotall else _ALL & ~(1 << 10)))
        elif name == "IN":
            out.append(_char(_set_mask(av, ignore_case)))
        elif name == "CATEGORY":
            out.append(_char(_set_mask([(op, av)], ignore_case)))
        elif name == "AT":
            out.append(_zero())
        elif name in ("MAX_REPEAT", "MIN_REPEAT", "POSSESSIVE_REPEAT"):
            lo, hi, body = av
            unbounded = hi == re._constants.MAXREPEAT  # type: ignore[attr-defined]
            kind, data = "repeat", (lo, _INF if unbounded else float(hi), name[0] == "P")
            children = [body]
        elif name == "SUBPATTERN":
            kind, children = "group", [av[-1]]
        elif name == "ATOMIC_GROUP":
            kind, children = "atomic", [av]
        elif name in ("ASSERT", "ASSERT_NOT"):
            kind, children = "assert", [av[1]]
        elif name == "BRANCH":
            kind, children = "branch", list(av[1])
        elif name == "GROUPREF_EXISTS":
            kind, children = "branch", [av[1], av[2] if av[2] is not None else []]
        elif name.startswith("GROUPREF"):
            out.append(_Summary(0.0, _INF, _ALL, _ALL, True, True, False, True, fails=True))
        else:  # anything not known: as wide and ambiguous as can be
            out.append(_Summary(0.0, _INF, _ALL, _ALL, True, True, True, True, exp=1, fails=True))
        if kind:
            parts: list[list[_Summary]] = [[] for _ in children]
            stack.append(("build", kind, data, parts, out))
            for child, part in zip(reversed(children), reversed(parts), strict=True):
                stack.append(("sequence", list(child), part))
    return _sequence(root)


def _finish(kind: str, data: Any, parts: list[list[_Summary]]) -> _Summary:
    if kind == "branch":
        return _branch([_sequence(p) for p in parts])
    body = _sequence(parts[0])
    if kind == "repeat":
        lo, hi, possessive = data
        return _repeat(lo, hi, body, possessive)
    if kind == "atomic":  # entered once: what follows never backtracks into it
        body.repeat, body.deg, body.open = False, max(body.deg, body.open), 0
        return body
    if kind == "assert":
        return _zero(body)
    body.group = True  # a group: its items in its place
    return body


@dataclass(frozen=True, slots=True)
class Screen:
    """A pattern's worst case, as a function of the text's length."""

    anchored: bool  # it starts at the text's start only
    exp: int
    deg: int
    const: float = 1.0  # the bounded quantifiers' factor
    refused: bool = False  # the stdlib's parser cannot read it: never run

    def steps(self, n: int) -> float:
        """The estimated worst-case steps of a search over ``n`` characters."""
        starts = 1 if self.anchored else n + 1
        if self.exp:
            return starts * self.const * math.exp(min(n * math.log(1 + self.exp), 700.0))
        return float(starts) * self.const * float(max(n, 1)) ** self.deg

    def passes(self, n: int) -> bool:
        """Whether the estimate stays within Excel's limit."""
        return not self.refused and self.steps(n) <= LIMIT


_REFUSED = Screen(False, 0, 0, refused=True)  # what the stdlib's parser cannot read: never run


@functools.lru_cache(maxsize=1024)
def screen(pattern: str, flags: int) -> Screen:
    """The screen of a compiled pattern's text and flags (cached)."""
    try:
        from re import _parser  # type: ignore[attr-defined]

        parsed = _parser.parse(pattern, flags)
    except Exception:  # the parser is the stdlib's own: anything it refuses is not run
        return _REFUSED
    all_flags = flags | parsed.state.flags
    summary = _summarize(parsed, bool(all_flags & re.IGNORECASE), bool(all_flags & re.DOTALL))
    anchored = False
    for op, av in parsed:
        if str(op) == "AT" and str(av) in ("AT_BEGINNING", "AT_BEGINNING_STRING"):
            anchored = str(av) == "AT_BEGINNING_STRING" or not all_flags & re.MULTILINE
        break
    return Screen(anchored, summary.exp, summary.deg, summary.const)


def passes(compiled: re.Pattern[str], n: int) -> bool:
    """Whether a search of ``compiled`` over ``n`` characters is estimated within the limit."""
    return screen(compiled.pattern, compiled.flags).passes(n)
