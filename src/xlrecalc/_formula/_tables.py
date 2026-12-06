"""Structured references resolved against a workbook's tables (ARCHITECTURE.md §5.5).

A structured reference names cells of a table by its parts: ``Sales[Amount]`` is the data rows of
the column Amount, ``Sales[[#Headers],[Amount]]`` its header cell, ``Sales[[#This Row],[Amount]]``
the cell of the formula's own row. Given the table's place, each is a box on the table's sheet,
fixed but for the this-row forms, whose row is the formula's own: so the code generator turns it
into an ordinary reference, and dependencies, evaluation and implicit intersection treat it as
one. Coordinates are 0-based.
"""

from __future__ import annotations

import re
from collections.abc import Mapping
from dataclasses import dataclass

from xlrecalc._values import ErrorValue

__all__ = ["Resolved", "TableInfo", "display", "parse_structured", "qualify", "resolve"]

_SPECIALS = {"#all", "#data", "#headers", "#totals", "#this row"}


@dataclass(frozen=True, slots=True)
class TableInfo:
    """A table's place: its sheet, its box (header and total rows included) and its columns."""

    name: str
    sheet: str
    r1: int
    c1: int
    r2: int
    c2: int
    headers: int  # header rows, 0 or 1
    totals: int  # total rows, 0 or 1
    columns: tuple[str, ...]


@dataclass(frozen=True, slots=True)
class Spec:
    """A structured reference's parts.

    Its table (``None`` when unqualified), its row parts (``#Data`` and the like, lower case) and
    its first and last columns (``None``: all).
    """

    table: str | None
    parts: frozenset[str]
    first: str | None
    last: str | None


@dataclass(frozen=True, slots=True)
class Resolved:
    """The box a structured reference names.

    A ``this_row`` box takes the formula's row, between ``r1`` and ``r2`` (the data rows), and is
    ``#VALUE!`` elsewhere.
    """

    sheet: str
    r1: int
    c1: int
    r2: int
    c2: int
    this_row: bool = False


def _unescape(text: str) -> str:
    """A column name as a reference writes it: ``'`` escapes the next character."""
    out, i = [], 0
    while i < len(text):
        if text[i] == "'" and i + 1 < len(text):
            out.append(text[i + 1])
            i += 2
        else:
            out.append(text[i])
            i += 1
    return "".join(out)


def _items(inner: str) -> list[str] | None:
    """The bracketed items of ``[a],[b]:[c]`` as written (``[a]``, ``[b]:[c]``)."""
    items, i, n = [], 0, len(inner)
    while i < n:
        while i < n and inner[i] in " ,":
            i += 1
        if i >= n:
            break
        start = i
        while i < n and inner[i] != ",":
            if inner[i] == "'":
                i += 2
                continue
            if inner[i] == "[":
                i += 1
                while i < n and inner[i] != "]":
                    i += 2 if inner[i] == "'" else 1
                if i >= n:
                    return None
            i += 1
        items.append(inner[start:i].strip())
    return items


def parse_structured(text: str) -> Spec | None:
    """A structured reference's parts, or ``None`` when the text is not one this reads."""
    at = text.find("[")
    if at < 0 or not text.endswith("]"):
        return None
    table = text[:at].strip() or None
    inner = text[at + 1 : -1]
    parts: set[str] = set()
    columns: list[str] = []
    if inner.startswith("@"):  # the typed form of #This Row
        parts.add("#this row")
        inner = inner[1:].strip()
        if inner and not inner.startswith("["):
            inner = f"[{inner}]"
    if not inner.strip():
        items: list[str] = []
    elif inner.lstrip().startswith("["):
        found = _items(inner)
        if found is None:
            return None
        items = found
    else:
        items = [f"[{inner}]"]
    for item in items:
        ends = []
        for piece in _split_range(item):
            if not (piece.startswith("[") and piece.endswith("]")):
                return None
            ends.append(piece[1:-1])
        if len(ends) == 1 and ends[0].strip().casefold() in _SPECIALS:
            parts.add(ends[0].strip().casefold())
            continue
        if any(e.strip().casefold() in _SPECIALS for e in ends) or columns:
            return None
        columns = [_unescape(e) for e in ends]
    first = columns[0] if columns else None
    last = columns[-1] if columns else None
    return Spec(table, frozenset(parts), first, last)


def _split_range(item: str) -> list[str]:
    """``[a]:[b]`` into its ends; anything else alone."""
    depth, i = 0, 0
    while i < len(item):
        ch = item[i]
        if ch == "'":
            i += 2
            continue
        if ch == "[":
            depth += 1
        elif ch == "]":
            depth -= 1
        elif ch == ":" and depth == 0:
            return [item[:i].strip(), item[i + 1 :].strip()]
        i += 1
    return [item]


def resolve(
    spec: Spec, tables: Mapping[str, TableInfo], host: TableInfo | None = None
) -> Resolved | ErrorValue:
    """The box ``spec`` names, on its table or ``host`` (the table holding the formula).

    An unknown table or column, or a header or total row the table lacks, is ``#REF!``.
    """
    table = host if spec.table is None else tables.get(spec.table.casefold())
    if table is None:
        return ErrorValue.REF
    folded = [c.casefold() for c in table.columns]
    if spec.first is None:
        c1, c2 = table.c1, table.c2
    else:
        try:
            a = folded.index(spec.first.casefold())
            b = folded.index((spec.last or spec.first).casefold())
        except ValueError:
            return ErrorValue.REF
        c1, c2 = table.c1 + min(a, b), table.c1 + max(a, b)
    top = table.r1 + table.headers
    bottom = table.r2 - table.totals
    parts = spec.parts
    if "#this row" in parts:
        return Resolved(table.sheet, top, c1, bottom, c2, this_row=True)
    if "#all" in parts:
        return Resolved(table.sheet, table.r1, c1, table.r2, c2)
    want_headers, want_totals = "#headers" in parts, "#totals" in parts
    want_data = "#data" in parts or not (want_headers or want_totals)
    if (want_headers and not table.headers) or (want_totals and not table.totals):
        return ErrorValue.REF
    if want_headers and want_totals and not want_data:
        return ErrorValue.REF  # not adjacent
    r1 = table.r1 if want_headers else top
    r2 = table.r2 if want_totals else bottom
    if not want_data:
        r1, r2 = (table.r1, table.r1) if want_headers else (table.r2, table.r2)
    return Resolved(table.sheet, r1, c1, r2, c2)


_CANONICAL = {s: "#" + s[1:].title() for s in _SPECIALS}


def _escape(name: str) -> str:
    """A column name as a reference writes it: ``'``, ``[``, ``]`` and ``#`` escaped."""
    return "".join("'" + ch if ch in "'[]#" else ch for ch in name)


def _canonical(text: str, table: TableInfo) -> str:
    """A structured reference's text as Excel stores it.

    The table's name and its columns' names as the table spells them, and the row parts' own
    spelling.
    """
    at = text.find("[")
    body = text[at:]
    out, i, n = [], 0, len(body)
    columns = {c.casefold(): c for c in table.columns}
    while i < n:
        if body[i] != "[":
            out.append(body[i])
            i += 1
            continue
        j = i + 1
        while j < n and body[j] not in "[]":
            j += 2 if body[j] == "'" else 1
        if j < n and body[j] == "]":  # an innermost item
            item = body[i + 1 : j]
            key = _unescape(item).strip().casefold()
            if key in _CANONICAL:
                item = _CANONICAL[key]
            elif key in columns:
                item = _escape(columns[key])
            out.append(f"[{item}]")
            i = j + 1
        else:
            out.append("[")
            i += 1
    return table.name + "".join(out)


def qualify(text: str, tables: Mapping[str, TableInfo], host: TableInfo | None) -> str:
    """A typed formula's file form completed as Excel stores it (capture ``structured_refs``).

    Each structured reference names its table (``host``, the table holding the cell, for an
    unqualified one) and spells the table, its columns and row parts as the table does; a table's
    bare name is ``Table[]``. A reference to no table is left as written.

    Raises:
        ValueError: An unqualified reference outside every table, which Excel refuses.
    """
    from xlrecalc._grammar._tokens import Kind, tokenize

    toks = tokenize(text)
    out = text
    for k in range(len(toks) - 1, -1, -1):
        tok = toks[k]
        before = toks[k - 1] if k else None
        if tok.kind is Kind.STRUCTURED:
            spec = parse_structured(tok.text)
            if spec is None:
                continue
            if spec.table is None and host is None:
                raise ValueError(f"{tok.text!r} names no table and the cell is in none")
            table = host if spec.table is None else tables.get(spec.table.casefold())
            if table is None:
                continue
            new = _canonical(tok.text, table)
        elif (
            tok.kind is Kind.NAME
            and tok.text.casefold() in tables
            and (before is None or before.kind is not Kind.PREFIX)
        ):
            new = tables[tok.text.casefold()].name + "[]"
        else:
            continue
        out = out[: tok.pos] + new + out[tok.pos + len(tok.text) :]
    return out


_PLAIN = re.compile(r"[^\s'\[\]#,:@]+")


def display(text: str, host: TableInfo | None) -> str:
    """A file form's structured references as the formula bar shows them.

    Capture ``structured_refs`` (``Range.Formula2``).

    ``[[#This Row],[Col]]`` is ``[@Col]`` (``[@[Unit Price]]`` where the name needs its
    brackets, ``[@[A]:[B]]`` for columns, ``[@]`` for the whole row), and a reference to
    ``host``, the table holding the cell, drops the table's name; ``Table[]``, which Excel stores
    for a typed bare name, is the bare name.
    """
    from xlrecalc._grammar._tokens import Kind, tokenize

    toks = tokenize(text)
    out = text
    for tok in reversed(toks):
        if tok.kind is not Kind.STRUCTURED:
            continue
        at = tok.text.find("[")
        table, body = tok.text[:at], tok.text[at:]
        m = re.fullmatch(r"\[\s*\[#This Row\]\s*(?:,\s*(.*))?\]", body, re.S | re.I)
        if m is not None:
            rest = (m.group(1) or "").strip()
            single = re.fullmatch(r"\[([^\[\]]*)\]", rest)
            if not rest:
                body = "[@]"
            elif single is not None and _PLAIN.fullmatch(single.group(1)):
                body = f"[@{single.group(1)}]"
            else:
                body = f"[@{rest}]"
        if body.strip() == "[]":  # stored for a typed bare name (capture structured_refs)
            body = ""
        elif host is not None and table.strip().casefold() == host.name.casefold():
            table = ""
        out = out[: tok.pos] + table + body + out[tok.pos + len(tok.text) :]
    return out
