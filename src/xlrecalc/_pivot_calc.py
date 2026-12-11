"""A pivot table's calculated fields: each formula evaluated over a cell's sums.

Excel evaluates a calculated field's formula once per value cell, each field it names bound to
the Sum of that field over the cell's records (capture ``pivot_calc``, both platforms; the rules
in :mod:`xlrecalc.pivot`). The formula is an ordinary Excel formula whose references are field
names: matched without regard to case, quoted as a sheet name is (``'Unit Price'``, ``'Bob''s'``)
or, with a space, unquoted (``Unit Price*2``). A name may be another calculated field's, which
evaluates over the same sums. ``Calculated`` finds the names, puts generated names in their place
(``_pf0``, ``_pf1``, ...) so that the engine's parser reads the rest as it reads any formula, and
binds them on each evaluation. Workbook text goes only to the formula parser, never into
generated Python source.
"""

from __future__ import annotations

import datetime as dt
import re
from collections.abc import Callable, Mapping, Sequence
from typing import Any

from xlrecalc._quirks import Quirks
from xlrecalc._values import ErrorValue

_WORD = re.compile(r"[A-Za-z_\\][A-Za-z0-9_.\\]*")
_NUMBER = re.compile(r"(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")
_NAME_CHAR = re.compile(r"[A-Za-z0-9_.\\]")


def exact(bound: Mapping[str, Any]) -> tuple[dict[str, Any], dict[str, Any]]:
    """Cells and names for ``Formula.evaluate`` that give each name its exact value.

    A name's number is read as a formula's is, to 15 digits; one of more is a cell's, taken by
    value (capture ``pivot_shapes``: a calculated field's sums keep all their digits).
    """
    cells: dict[str, Any] = {}
    names = dict(bound)
    for name, value in bound.items():
        if isinstance(value, float) and float(f"{value:.15g}") != value:
            cell = f"A{len(cells) + 1}"
            cells[cell], names[name] = value, f"=+{cell.replace('A', '$A$')}"
    return cells, names


class Calculated:
    """The calculated fields of one pivot table, each compiled once.

    Args:
        formulas: Each calculated field's formula, by its name, with or without a leading ``=``.
        fields: The source's field names.
        platform: The platform the engine computes for.

    Raises:
        UnsupportedError: A formula naming itself through other calculated fields, or one the
            engine does not compute.
    """

    def __init__(
        self,
        formulas: Mapping[str, str],
        fields: Sequence[str],
        platform: str,
        now: dt.datetime | None = None,
        quirks: Quirks = Quirks.EXCEL,
    ) -> None:
        from xlrecalc._evaluate import Formula

        self.quirks = quirks
        self.now = now  # one clock for every formula (TODAY, NOW)

        names = [*fields, *formulas]
        self._lower: dict[str, str] = {}
        for name in names:
            self._lower.setdefault(name.lower(), name)
        self.calculated = set(formulas)
        self._compiled: dict[str, tuple[Any, list[str]]] = {}
        for name, formula in formulas.items():
            text = formula[1:] if formula.startswith("=") else formula
            rewritten, refs = self._rewrite(text)
            self._compiled[name] = (
                Formula.parse(rewritten, platform=platform, quirks=quirks),
                refs,
            )
        self.uses: dict[str, set[str]] = {}  # each calculated field's source fields, through others
        for name in formulas:
            self.uses[name] = self._sources(name, [])

    def _sources(self, name: str, stack: list[str]) -> set[str]:
        from xlrecalc._evaluate import UnsupportedError

        if name in stack:
            raise UnsupportedError(f"a pivot's calculated field {name!r} naming itself")
        out: set[str] = set()
        for ref in self._compiled[name][1]:
            out |= self._sources(ref, [*stack, name]) if ref in self.calculated else {ref}
        return out

    def _rewrite(self, text: str) -> tuple[str, list[str]]:
        """``text`` with each field name in it replaced by ``_pf<k>``, and the names in order.

        A name that is no field's becomes ``#NAME?``, as Excel writes it when a refresh loses the
        field.
        """
        out: list[str] = []
        refs: list[str] = []

        def ref(name: str | None) -> None:
            if name is None:
                out.append("#NAME?")
                return
            if name not in refs:
                refs.append(name)
            out.append(f"_pf{refs.index(name)}")

        i, n = 0, len(text)
        while i < n:
            ch = text[i]
            if ch == '"':  # a text: as it is, "" inside
                j = i + 1
                while j < n and not (text[j] == '"' and text[j + 1 : j + 2] != '"'):
                    j += 2 if text[j] == '"' else 1
                out.append(text[i : j + 1])
                i = j + 1
            elif ch == "'":  # a quoted name, '' inside
                j, name = i + 1, []
                while j < n:
                    if text[j] == "'":
                        if text[j + 1 : j + 2] == "'":
                            name.append("'")
                            j += 2
                            continue
                        break
                    name.append(text[j])
                    j += 1
                ref(self._lower.get("".join(name).lower()))
                i = j + 1
            elif ch == "#":  # an error literal: as it is
                m = re.match(r"#[A-Z0-9/]+[!?]?", text[i:])
                end = i + (len(m[0]) if m else 1)
                out.append(text[i:end])
                i = end
            elif _NUMBER.match(text, i) and not _WORD.match(text, i):
                m = _NUMBER.match(text, i)
                assert m is not None
                out.append(m[0])
                i = m.end()
            elif _WORD.match(text, i):
                m = _WORD.match(text, i)
                assert m is not None
                rest = text[m.end() :].lstrip(" ")
                if rest.startswith("(") or m[0].upper() in ("TRUE", "FALSE"):
                    out.append(m[0])  # a function's name, or a logical
                    i = m.end()
                    continue
                found = self._longest(text, i)
                if found is None:
                    ref(None)
                    i = m.end()
                else:
                    ref(self._lower[text[i:found].lower()])
                    i = found
            else:
                out.append(ch)
                i += 1
        return "".join(out), refs

    def _longest(self, text: str, i: int) -> int | None:
        """Where the longest field name starting at ``i`` ends (a name may hold spaces)."""
        best = None
        low = text.lower()
        for name in self._lower:
            end = i + len(name)
            if (
                low.startswith(name, i)
                and not _NAME_CHAR.match(text, end)
                and (best is None or end > best)
            ):
                best = end
        return best

    def value(self, name: str, sums: Callable[[str], Any]) -> Any:
        """Calculated field ``name``'s value, ``sums(field)`` giving a source field's sum.

        A logical is shown as 1 or 0, a text as ``#VALUE!`` (capture ``pivot_calc``).

        Raises:
            UnsupportedError: A formula giving an array.
        """
        from xlrecalc._evaluate import UnsupportedError

        parsed, refs = self._compiled[name]
        bound = {
            f"_pf{k}": self.value(ref, sums) if ref in self.calculated else sums(ref)
            for k, ref in enumerate(refs)
        }
        cells, names = exact(bound)
        got = parsed.evaluate(cells, names=names, now=self.now)
        if isinstance(got, bool):
            return 1.0 if got else 0.0
        if isinstance(got, ErrorValue):
            return got
        if isinstance(got, str):
            return ErrorValue.VALUE
        if isinstance(got, tuple):
            raise UnsupportedError(f"a pivot's calculated field {name!r} giving an array")
        return 0.0 if got is None else float(got)
