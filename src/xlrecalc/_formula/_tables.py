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
    Resolved,
    Spec,
    TableInfo,
    box,
    parse_structured,
    qualify,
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
