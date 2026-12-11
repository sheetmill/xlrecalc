"""A pivot table's calculated items: each formula's references to other items, and its value.

A calculated item's formula names items of the pivot's fields (captures ``pivot_citem`` and
``pivot_keys``, both platforms; the rules in :mod:`xlrecalc.pivot`): ``Field[Item]`` (Excel's stored
form), an item by its name alone, bare or quoted as a sheet name is (``East``, ``'North'``), an item
by its position, absolute (``Region[1]``, the first) or relative to the calculated item's own place
(``Region[-1]``, ``Region[+1]``). ``Items`` finds the references, puts generated names in their
place (``_ci0``, ``_ci1``, ...) so that the engine's parser reads the rest as it reads any formula,
and binds them on each evaluation; ``text`` holds each formula as Excel stores it. The
``Field[Item]`` form is this module's: a cell formula never takes it. Workbook text goes only to the
formula parser, never into generated Python source.
"""

from __future__ import annotations

import datetime as dt
import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from typing import Any

from xlrecalc._numtext import number_to_text
from xlrecalc._pivot_calc import exact
from xlrecalc._quirks import Quirks
from xlrecalc._values import ErrorValue

_WORD = re.compile(r"[^\W\d][\w.?\\]*|\\[\w.?\\]*")
"""A name Excel writes without quotes (but ``TRUE`` and ``FALSE``), and reads so."""
_NUMBER = re.compile(r"(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?")
_FUNCTION = re.compile(r"(_xl\w*\.)*(.*)", re.S)


def spelled(name: str) -> str:
    """A field's or an item's name as Excel writes it in a formula: quoted where it must be."""
    if _WORD.fullmatch(name) and name.upper() not in ("TRUE", "FALSE"):
        return name
    return "'" + name.replace("'", "''") + "'"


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


def _quoted(text: str, i: int) -> tuple[str, int]:
    """The name quoted at ``i`` (``''`` for a quote), and where it ends."""
    name = []
    j = i + 1
    while j < len(text):
        if text[j] == "'":
            if text[j + 1 : j + 2] != "'":
                break
            j += 1
        name.append(text[j])
        j += 1
    return "".join(name), j + 1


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
        quirks: Quirks = Quirks.EXCEL,
    ) -> None:
        from xlrecalc._evaluate import Formula

        self.quirks = quirks
        self.now = now  # one clock for every formula (TODAY, NOW)

        self._fields = {f.lower(): f for f in fields}
        self._items = {f: {str(v).lower(): str(v) for v in vs} for f, vs in items.items()}
        self.order = [(field, name) for field, name, _ in formulas]
        self.text: dict[tuple[str, str], str] = {}
        self._compiled: dict[tuple[str, str], tuple[Any, list[Ref]]] = {}
        for field, name, formula in formulas:
            text = formula[1:] if formula.startswith("=") else formula
            rewritten, refs, self.text[(field, name)] = self._rewrite(text)
            self._compiled[(field, name)] = (
                Formula.parse(rewritten, platform=platform, quirks=quirks),
                refs,
            )

    def _rewrite(self, text: str) -> tuple[str, list[Ref], str]:
        """The formula for the engine, its references, and its text as Excel stores it.

        Excel keeps a formula's spaces but those before a comma and those after an item, where it
        writes the ones that stood before the item (capture ``pivot_keys``).
        """
        from xlrecalc._evaluate import UnsupportedError

        out: list[str] = []
        kept: list[str] = []
        refs: list[Ref] = []
        owed: int | None = None  # the spaces that stood before the item just written

        def put(token: str, spaces: int, written: str | None = None) -> None:
            nonlocal owed
            out.append(" " * spaces + token)
            before = spaces if owed is None else owed
            owed = None
            kept.append(("" if token == "," else " " * before) + (written or token))

        def item(ref: Ref, spaces: int) -> None:
            nonlocal owed
            if re.match(r" *\(", text[i:]):
                raise UnsupportedError("a calculated item naming an item before a parenthesis")
            if ref not in refs:
                refs.append(ref)
            out.append(" " * spaces + f"_ci{refs.index(ref)}")
            inside = spelled(ref.name) if ref.name is not None else f"{ref.position:+d}"
            if ref.name is None and not ref.relative:
                inside = str(ref.position)
            kept.append(f"{spelled(ref.field)}[{inside}]")
            owed = spaces

        i, n = 0, len(text)
        while i < n:
            start = i
            while text[i : i + 1] == " ":
                i += 1
            spaces = i - start
            if i == n:
                break
            ch = text[i]
            if ch == '"':
                j = i + 1
                while j < n and not (text[j] == '"' and text[j + 1 : j + 2] != '"'):
                    j += 2 if text[j] == '"' else 1
                put(text[i : j + 1], spaces)
                i = j + 1
                continue
            m = re.match(r"#[A-Za-z0-9/]+[!?]?", text[i:])
            if m:
                put(m[0], spaces)
                i += len(m[0])
                continue
            m = _NUMBER.match(text, i)
            if m:
                put(m[0], spaces, number_to_text(float(m[0])))
                i = m.end()
                continue
            m = _WORD.match(text, i)
            if m and text[m.end() : m.end() + 1] == "(":
                parts = _FUNCTION.fullmatch(m[0])
                assert parts is not None
                name = m[0][: parts.start(2)] + parts[2].upper()
                put(m[0], spaces, name)
                i = m.end()
                continue
            if m and m[0].upper() in ("TRUE", "FALSE"):
                put(m[0], spaces, m[0].upper())
                i = m.end()
                continue
            if ch != "'" and m is None:
                put(ch, spaces)
                i += 1
                continue
            word, i = _quoted(text, i) if ch == "'" else self._longest(text, i)
            bracket = re.match(r" *\[ *", text[i:])
            if bracket is None:
                found = self._named(word)
                if found is None:
                    raise UnsupportedError(f"a calculated item naming {word!r}, no one item's name")
                item(found, spaces)
                continue
            i += len(bracket[0])
            field = self._fields.get(word.lower())
            if text[i : i + 1] == "'":
                inside, i = _quoted(text, i)
                close = text.find("]", i)
                position = None
            else:
                close = text.find("]", i)
                inside = text[i:close].strip()
                position = re.fullmatch(r"([+-]?)\d+", inside)
            i = close + 1
            if field is None or close < 0:
                raise UnsupportedError(f"a calculated item naming {word!r}, no field")
            if position is not None:
                item(Ref(field, position=int(inside), relative=bool(position[1])), spaces)
                continue
            name_found = self._items.get(field, {}).get(inside.lower())
            if name_found is None:
                raise UnsupportedError(f"a calculated item naming {inside!r}, no item of {field!r}")
            item(Ref(field, name=name_found), spaces)
        return "".join(out), refs, "".join(kept).strip(" ")

    def _longest(self, text: str, i: int) -> tuple[str, int]:
        """The bare name at ``i``: a field's or an item's, spaces and all, else its first word."""
        known = [*self._fields, *(low for names in self._items.values() for low in names)]
        rest = text[i:].lower()
        best = 0
        for name in known:
            after = rest[len(name) : len(name) + 1]
            words = all(_WORD.fullmatch(w) for w in name.split(" "))
            if words and rest.startswith(name) and not re.match(r"[\w.?\\]", after):
                best = max(best, len(name))
        m = _WORD.match(text, i)
        assert m is not None
        end = i + best if best else m.end()
        return text[i:end], end

    def _named(self, name: str) -> Ref | None:
        """The item a name alone stands for: the one item any field has of that name.

        Excel does not open a file where it is a field's name too, or two fields' items'.
        """
        low = name.lower()
        found = [Ref(f, name=names[low]) for f, names in self._items.items() if low in names]
        return found[0] if len(found) == 1 and low not in self._fields else None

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
        cells, names = exact(bound)
        got = parsed.evaluate(cells, names=names, now=self.now)
        if isinstance(got, bool):
            return 1.0 if got else 0.0
        if isinstance(got, ErrorValue):
            return got
        if isinstance(got, str):
            return ErrorValue.VALUE
        if isinstance(got, tuple):
            raise UnsupportedError(f"a pivot's calculated item {name!r} giving an array")
        return 0.0 if got is None else float(got)
