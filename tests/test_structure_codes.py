"""``_structure.CODES`` lists every code ``structure.refusal`` can return, and no other.

The codes are found in the module's source: each string literal ``<kind>.<what>``, and each f-string
``{lines}.<what>`` taken with the lines its conditions allow (``LINES``): ``rows`` and ``columns``
for rows or columns inserted or deleted, ``cells`` for cells shifted. ``auto_filter`` and ``table``
are refused only for cells shifted (both need a span), ``table_header`` only for rows deleted.
``tools/doc_check.py`` checks that the docs and the changelog name every one."""

from __future__ import annotations

import ast
import re
from pathlib import Path

from xlrecalc import _structure

SOURCE = Path(_structure.__file__)
LITERAL = re.compile(r"(range|copy|sort|table)\.[a-z_]+")
ENDING = re.compile(r"\.[a-z_]+")
EVERY = ("rows", "columns", "cells")
LINES = {".auto_filter": ("cells",), ".table": ("cells",), ".table_header": ("rows",)}


def _returned() -> set[str]:
    found = set()
    tree = ast.parse(SOURCE.read_text(encoding="utf-8"))
    registry = {  # the registry's own keys are not codes returned
        id(n)
        for top in tree.body
        if isinstance(top, ast.AnnAssign) and getattr(top.target, "id", "") == "CODES"
        for n in ast.walk(top)
    }
    assert registry, "no CODES registry in the module"
    for node in ast.walk(tree):
        if id(node) in registry:
            continue
        if isinstance(node, ast.Constant) and isinstance(node.value, str):
            if LITERAL.fullmatch(node.value):
                found.add(node.value)
        elif isinstance(node, ast.JoinedStr) and len(node.values) == 2:
            first, rest = node.values
            ending = rest.value if isinstance(rest, ast.Constant) else None
            if (
                isinstance(first, ast.FormattedValue)
                and isinstance(first.value, ast.Name)
                and first.value.id == "lines"
                and isinstance(ending, str)
                and ENDING.fullmatch(ending)
            ):
                found |= {f"{lines}{ending}" for lines in LINES.get(ending, EVERY)}
    return found


def test_the_registry_is_the_codes_returned() -> None:
    returned = _returned()
    assert returned, "no code found in the source"
    assert returned - set(_structure.CODES) == set(), "returned, not in CODES"
    assert set(_structure.CODES) - returned == set(), "in CODES, never returned"
