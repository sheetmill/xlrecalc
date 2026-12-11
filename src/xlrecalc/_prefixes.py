"""A part's elements under the names the structural rules look for, whatever its prefixes.

Internal. ``xlrecalc._structure`` finds elements by the names Excel writes: ``<row>``,
``<x14:sparkline>``, ``<xm:f>``. XML lets a file bind any prefix to a namespace, and some programs
write ``<x:row>``; XML also lets an attribute's value stand in single quotes, with spaces around its
``=`` (``r = '1'``). :func:`plain` gives such a part Excel's prefixes and its attributes as Excel
writes them, ``r="1"``, so that the rules see one spelling; a part that has them already, as nearly
every file's, is returned as it is after a search of its declarations and tags. A part it cannot
rewrite without changing what an element is raises ``ValueError``: an edit never passes over cells
it does not recognize.
"""

from __future__ import annotations

import re
from collections.abc import Iterator, Mapping

__all__ = ["DRAWING", "PART", "VML", "plain"]

_MICROSOFT = b"http://schemas.microsoft.com/office/"
_ECMA = b"http://schemas.openxmlformats.org/"
_STRICT = b"http://purl.oclc.org/ooxml/"
_MC = _ECMA + b"markup-compatibility/2006"
_XML = b"http://www.w3.org/XML/1998/namespace"
_MAIN = (_ECMA + b"spreadsheetml/2006/main", _STRICT + b"spreadsheetml/main")

Spellings = Mapping[bytes, tuple[bytes, re.Pattern[bytes]]]
"""For each namespace the rules look into, the prefix Excel gives it and those the rules accept."""


def _only(prefix: bytes) -> tuple[bytes, re.Pattern[bytes]]:
    return prefix, re.compile(re.escape(prefix))


_ANY = re.compile(rb"\w*")
_SOME = re.compile(rb"\w+")

PART: Spellings = {
    **dict.fromkeys(_MAIN, _only(b"")),
    _MICROSOFT + b"spreadsheetml/2009/9/main": _only(b"x14"),
    _MICROSOFT + b"spreadsheetml/2009/9/ac": _only(b"x14ac"),
    _MICROSOFT + b"excel/2006/main": _only(b"xm"),
    _ECMA + b"officeDocument/2006/relationships": _only(b"r"),
    _STRICT + b"officeDocument/relationships": _only(b"r"),
    _ECMA + b"drawingml/2006/spreadsheetDrawing": _only(b"xdr"),
    _STRICT + b"drawingml/spreadsheetDrawing": _only(b"xdr"),
    _MICROSOFT + b"spreadsheetml/2018/threadedcomments": (b"", _ANY),
}
"""A sheet, the workbook, the styles, a table, a pivot table or its cache, notes, threads."""

DRAWING: Spellings = {
    _ECMA + b"drawingml/2006/spreadsheetDrawing": (b"xdr", _ANY),
    _STRICT + b"drawingml/spreadsheetDrawing": (b"xdr", _ANY),
    _ECMA + b"drawingml/2006/chart": (b"c", _ANY),
    _STRICT + b"drawingml/chart": (b"c", _ANY),
    _MICROSOFT + b"drawing/2012/chart": (b"c15", _ANY),
}
"""A drawing or a chart."""

VML: Spellings = {
    b"urn:schemas-microsoft-com:vml": (b"v", _SOME),
    b"urn:schemas-microsoft-com:office:excel": (b"x", _SOME),
    b"urn:schemas-microsoft-com:office:office": _only(b"o"),
}
"""A legacy drawing."""

_DECLARED = re.compile(rb"""xmlns(?::([^\s=]+))?\s*=\s*(?:"([^"]*)"|'([^']*)')""")
_TOKEN = re.compile(
    rb"""<!--.*?-->|<!\[CDATA\[.*?\]\]>|<\?.*?\?>"""
    rb"""|<(/?)([^\s/>!?]+)([^>"']*(?:(?:"[^"]*"|'[^']*')[^>"']*)*)>""",
    re.S,
)
_ATTRIBUTE = re.compile(rb"""(\s)([^\s=/]+)(\s*=\s*)("[^"]*"|'[^']*')""")
_ROOT = re.compile(
    rb"""(?:\xef\xbb\xbf)?\s*(?:(?:<\?(?:[^?]|\?(?!>))*\?>|<!--(?:[^-]|-(?!->))*-->)\s*)*"""
    rb"""<([^\s/>!?:]+):([^\s/>]+)([^>]*)>"""
)
"""The part's first element, where its name has a prefix; each declaration or comment before it
matched to its own end, so that a part without one is passed over at once."""
_PREFIX_LISTS = (b"Ignorable", b"MustUnderstand", b"ProcessContent")
"""Attributes of the markup compatibility namespace whose values list prefixes."""


def _declarations(xml: bytes) -> Iterator[tuple[bytes, bytes]]:
    """Each ``(prefix, namespace)`` the part seems to declare, text that only looks like one too."""
    at = xml.find(b"xmlns")
    while at >= 0:
        m = _DECLARED.match(xml, at)
        if m is not None:
            yield m[1] or b"", m[2] if m[2] is not None else m[3]
        at = xml.find(b"xmlns", at + 5)


_SPELLED = re.compile(rb"""\s=|=\s|='""")
"""Where an attribute may be written otherwise than ``name="value"``: in a tag, or in text."""


def _respelled(xml: bytes) -> bool:
    """Whether a tag of the part writes an attribute otherwise than Excel does."""
    for m in _SPELLED.finditer(xml):
        if xml.rfind(b"<", 0, m.start()) > xml.rfind(b">", 0, m.start()):
            return True
    return False


def _quoted(m: re.Match[bytes]) -> bytes:
    value = m[4]
    if value[:1] == b"'":
        value = b'"' + value[1:-1].replace(b'"', b"&quot;") + b'"'
    return m[1] + m[2] + b"=" + value


def _unusual(xml: bytes, spellings: Spellings) -> bool:
    """Whether a prefix the rules do not accept may name something in the part."""
    for prefix, uri in _declarations(xml):
        known = spellings.get(uri)
        if known is None or known[1].fullmatch(prefix):
            continue
        # Excel declares x for the main namespace in some parts and names nothing with it
        if not prefix or re.search(rb"[<\s]" + re.escape(prefix) + rb":", xml):
            return True
    return False


class _Scope:
    """The prefixes bound at an element: as the part binds them and as the rewritten part does."""

    __slots__ = ("depth", "new", "old", "prefixes", "tags")

    def __init__(self, depth: int, outer: _Scope | None) -> None:
        self.depth = depth
        self.old: dict[bytes, bytes] = dict(outer.old) if outer else {b"xml": _XML}
        self.new: dict[bytes, bytes] = dict(outer.new) if outer else {b"xml": _XML}
        self.prefixes: dict[bytes, bytes] = dict(outer.prefixes) if outer else {}
        self.tags: dict[bytes, bytes] = {}  # each element name met here, rewritten

    def prefix(self, prefix: bytes) -> bytes:
        """The rewritten part's prefix for one of this part's, checked to mean the same."""
        if prefix and prefix not in self.old:
            raise ValueError(f"the prefix {prefix.decode()!r} is bound to no namespace")
        made = self.prefixes.get(prefix, prefix)
        if self.new.get(made, b"") != self.old.get(prefix, b""):
            raise ValueError(
                f"the prefixes of this part are bound in a way that cannot be rewritten: "
                f"{prefix.decode()!r} for {self.old.get(prefix, b'').decode()!r}"
            )
        return made

    def tag(self, name: bytes) -> bytes:
        made = self.tags.get(name)
        if made is None:
            prefix, _, local = name.rpartition(b":")
            new = self.prefix(prefix)
            made = self.tags[name] = new + b":" + local if new else local
        return made

    def listed(self, value: bytes) -> bytes:
        """A list of prefixes, or of names with one (``x14ac xr``, ``x14:*``)."""

        def one(m: re.Match[bytes]) -> bytes:
            if m[0] not in self.old:
                return m[0]
            made = self.prefix(m[0])
            if not made:
                raise ValueError(f"the main namespace's prefix {m[0].decode()!r} is listed by name")
            return made

        return re.sub(rb"""(?<![^\s"'])[^\s:"']+""", one, value)


def _declare(attrs: bytes, scope: _Scope, spellings: Spellings) -> bytes:
    """The element's declarations rewritten, ``scope`` taking them."""
    here: dict[bytes, bytes] = {}

    def declaration(m: re.Match[bytes]) -> bytes:
        name, uri = m[2], m[4][1:-1]
        if name != b"xmlns" and not name.startswith(b"xmlns:"):
            return m[0]
        prefix = name[6:]
        known = spellings.get(uri)
        made = prefix if known is None or known[1].fullmatch(prefix) else known[0]
        scope.old[prefix], scope.prefixes[prefix] = uri, made
        if made in here:
            if here[made] != uri:
                raise ValueError(f"two namespaces for the prefix {made.decode()!r} on one element")
            return b""
        here[made] = uri
        return m[1] + (b"xmlns:" + made if made else b"xmlns") + m[3] + m[4]

    out = _ATTRIBUTE.sub(declaration, attrs)
    scope.new.update(here)
    return out


def _attributes(attrs: bytes, scope: _Scope, local: bytes) -> bytes:
    """An element's attributes with their prefixes rewritten."""

    def attribute(m: re.Match[bytes]) -> bytes:
        name, value = m[2], m[4]
        if name == b"xmlns" or name.startswith(b"xmlns:"):
            return m[0]
        prefix, colon, own = name.partition(b":")
        if not colon:
            return m[0]
        made = scope.prefix(prefix)
        if prefix and not made:
            raise ValueError(f"an attribute with the main namespace's prefix: {name.decode()}")
        if scope.old[prefix] == _MC and own in _PREFIX_LISTS:
            value = scope.listed(value)
        return m[1] + made + b":" + own + m[3] + value

    out = _ATTRIBUTE.sub(attribute, attrs)
    if local == b"Choice":
        out = re.sub(
            rb"""(\sRequires\s*=\s*)("[^"]*"|'[^']*')""", lambda m: m[1] + scope.listed(m[2]), out
        )
    return out


def plain(xml: bytes, spellings: Spellings = PART) -> bytes:
    """``xml`` with Excel's prefixes and its attributes as Excel writes them (``name="value"``).

    The prefixes are those of the namespaces ``spellings`` names. The same bytes where the part has
    them already; otherwise the same XML, every element and attribute in its namespace, its text
    untouched.

    Raises:
        ValueError: The part's prefixes cannot be rewritten: one is bound to no namespace, or
            Excel's is bound to another namespace where it is needed.
    """
    if not _unusual(xml, spellings) and not _respelled(xml):
        root = _ROOT.match(xml, 0, 65536) if spellings is PART else None
        bound = root is None or re.search(rb"\sxmlns:" + re.escape(root[1]) + rb"\s*=", root[3])
        if root is not None and not bound:
            raise ValueError(f"the prefix {root[1].decode()!r} is bound to no namespace")
        return xml
    scopes = [_Scope(0, None)]
    depth = 0

    def token(m: re.Match[bytes]) -> bytes:
        nonlocal depth
        closing, name, attrs = m.groups()
        if name is None:  # a comment, a processing instruction or character data
            return m[0]
        scope = scopes[-1]
        if closing:
            made = scope.tag(name)
            if depth == scope.depth and len(scopes) > 1:
                scopes.pop()
            depth -= 1
            return b"</" + made + attrs + b">"
        empty = attrs.endswith(b"/")
        depth += 1
        if b"=" in attrs:
            attrs = _ATTRIBUTE.sub(_quoted, attrs)
        if b"xmlns" in attrs:
            scope = _Scope(depth, scope)
            attrs = _declare(attrs, scope, spellings)
            if not empty:
                scopes.append(scope)
        if b":" in attrs or name.endswith(b"Choice"):
            attrs = _attributes(attrs, scope, name.rpartition(b":")[2])
        if empty:
            depth -= 1
        return b"<" + scope.tag(name) + attrs + b">"

    out = _TOKEN.sub(token, xml)
    if depth != 0 or len(scopes) != 1:
        raise ValueError("the part's elements do not close: its prefixes cannot be rewritten")
    return out
