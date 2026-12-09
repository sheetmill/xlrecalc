"""A pivot table's calculated items: each formula's references to other items, and its value.

A calculated item's formula names items of the pivot's fields (capture ``pivot_citem``, both
platforms; the rules in :mod:`xlrecalc.pivot`): ``Field[Item]`` (Excel's stored form), an item of
the item's own field by its name, bare or quoted as a sheet name is (``East``, ``'North'``), an
item by its position, absolute (``Region[1]``, the first) or relative to the calculated item's
own place (``Region[-1]``, ``Region[+1]``). ``Items`` finds the references, puts generated names in
their place (``_ci0``, ``_ci1``, ...) so that the engine's parser reads the rest as it reads any
formula, and binds them on each evaluation. The ``Field[Item]`` form is this module's: a cell
formula never takes it. Workbook text goes only to the formula parser, never into generated
Python source.
"""

from __future__ import annotations

import datetime as dt
import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from typing import Any

from xlrecalc._values import ErrorValue

_WORD = re.compile(r"[A-Za-z_\\][A-Za-z0-9_.\\]*")
_NUMBER = re.compile(r"(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")


@dataclass(frozen=True)
class Ref:
    """A reference to an item.

    Its field, and its name, or its position (absolute from 1, or relative to the calculated
    item's own place when ``relative``).
    """

    field: str
    name: str | None = None
    position: int = 0
    relative: bool = False


class Items:
    """The calculated items of one pivot table, each compiled once.

    Args:
        formulas: ``(field, name, formula)`` for each, in the file's order (the solve order).
        items: Each field's item texts, by field (to tell a bare item name from anything else).
        fields: The pivot's field names.
        platform: The platform the engine computes for.
    """

    def __init__(
        self,
        formulas: Sequence[tuple[str, str, str]],
        items: Mapping[str, Sequence[str]],
        fields: Sequence[str],
        platform: str,
        now: dt.datetime | None = None,
    ) -> None:
        from xlrecalc._evaluate import Formula

        self.now = now  # one clock for every formula (TODAY, NOW)

        self._fields = {f.lower(): f for f in fields}
        self._items = {f: {str(v).lower(): str(v) for v in vs} for f, vs in items.items()}
        self.order = [(field, name) for field, name, _ in formulas]
        self._compiled: dict[tuple[str, str], tuple[Any, list[Ref]]] = {}
        for field, name, formula in formulas:
            text = formula[1:] if formula.startswith("=") else formula
            rewritten, refs = self._rewrite(text, field)
            self._compiled[(field, name)] = (Formula.parse(rewritten, platform=platform), refs)

    def _rewrite(self, text: str, own: str) -> tuple[str, list[Ref]]:
        out: list[str] = []
        refs: list[Ref] = []

        def ref(found: Ref | None) -> None:
            if found is None:
                out.append("#NAME?")
                return
            if found not in refs:
                refs.append(found)
            out.append(f"_ci{refs.index(found)}")

        def quoted(i: int) -> tuple[str, int]:
            j, name = i + 1, []
            while j < len(text):
                if text[j] == "'":
                    if text[j + 1 : j + 2] == "'":
                        name.append("'")
                        j += 2
                        continue
                    break
                name.append(text[j])
                j += 1
            return "".join(name), j + 1

        i, n = 0, len(text)
        while i < n:
            ch = text[i]
            if ch == '"':
                j = i + 1
                while j < n and not (text[j] == '"' and text[j + 1 : j + 2] != '"'):
                    j += 2 if text[j] == '"' else 1
                out.append(text[i : j + 1])
                i = j + 1
                continue
            if ch == "#":
                m = re.match(r"#[A-Z0-9/]+[!?]?", text[i:])
                end = i + (len(m[0]) if m else 1)
                out.append(text[i:end])
                i = end
                continue
            word: str | None = None
            if ch == "'":
                word, i = quoted(i)
            elif _WORD.match(text, i) and not (_NUMBER.match(text, i) and not _WORD.match(text, i)):
                m = _WORD.match(text, i)
                assert m is not None
                rest = text[m.end() :].lstrip(" ")
                if rest.startswith("(") or m[0].upper() in ("TRUE", "FALSE"):
                    out.append(m[0])
                    i = m.end()
                    continue
                word, i = m[0], m.end()
            if word is None:
                m = _NUMBER.match(text, i)
                if m is not None:
                    out.append(m[0])
                    i = m.end()
                else:
                    out.append(ch)
                    i += 1
                continue
            if text[i : i + 1] == "[":  # Field[Item], Field[1], Field[-1]
                close = text.find("]", i)
                inside = text[i + 1 : close].strip()
                i = close + 1
                field = self._fields.get(word.lower())
                if field is None:
                    ref(None)
                elif re.fullmatch(r"[+-]\d+", inside):
                    ref(Ref(field, position=int(inside), relative=True))
                elif re.fullmatch(r"\d+", inside):
                    ref(Ref(field, position=int(inside)))
                else:
                    name = inside[1:-1].replace("''", "'") if inside.startswith("'") else inside
                    ref(self._item(field, name))
                continue
            ref(self._item(own, word))  # an item of the calculated item's own field
        return "".join(out), refs

    def _item(self, field: str, name: str) -> Ref | None:
        found = self._items.get(field, {}).get(name.lower())
        return None if found is None else Ref(field, name=found)

    def refs(self, field: str, name: str) -> list[Ref]:
        return self._compiled[(field, name)][1]

    def value(self, field: str, name: str, bind: Callable[[Ref], Any]) -> Any:
        """The calculated item's value, ``bind(ref)`` giving each referenced cell's value.

        A logical is shown as 1 or 0, a text as ``#VALUE!``, an empty cell taken as 0.

        Raises:
            UnsupportedError: A formula giving an array.
        """
        from xlrecalc._evaluate import UnsupportedError

        parsed, refs = self._compiled[(field, name)]
        bound = {}
        for k, ref in enumerate(refs):
            got = bind(ref)
            bound[f"_ci{k}"] = 0.0 if got is None else got
        got = parsed.evaluate(names=bound, now=self.now)
        if isinstance(got, bool):
            return 1.0 if got else 0.0
        if isinstance(got, ErrorValue):
            return got
        if isinstance(got, str):
            return ErrorValue.VALUE
        if isinstance(got, tuple):
            raise UnsupportedError(f"a pivot's calculated item {name!r} giving an array")
        return 0.0 if got is None else float(got)
