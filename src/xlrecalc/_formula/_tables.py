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

from xlrecalc._grammar._structured import (
    _SPECIALS,
    Resolved,
    Spec,
    TableInfo,
    _unescape,
    box,
    parse_structured,
)
from xlrecalc._values import ErrorValue

__all__ = ["Resolved", "TableInfo", "display", "parse_structured", "qualify", "resolve"]


def resolve(
    spec: Spec, tables: Mapping[str, TableInfo], host: TableInfo | None = None
) -> Resolved | ErrorValue:
    """The box ``spec`` names, on its table or ``host`` (the table holding the formula).

    An unknown table or column, or a header or total row the table lacks, is ``#REF!``.
    """
    found = box(spec, tables, host)
    return ErrorValue.REF if found is None else found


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
