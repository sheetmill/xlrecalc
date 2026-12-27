"""Write ``src/xlrecalc/_letters.py``: how each platform folds and orders the letters captured.

    uv run python tools/letter_tables.py

From the captures ``collate_chars``, ``collate_latin``, ``collate_pairs``, ``collate_signs``,
``case_equal``, ``case_maps``, ``fold_functions`` and ``fold_more``, for Excel for Mac and Excel for
Windows apart:

- the fold: every character ``=`` takes as another, or as a longer spelling, with one text for each
  set of equals (``A`` and ``a``; ``ß`` and ``ss``; on Windows ``æ`` and ``ae``);
- the primaries: the order of characters that differ whatever follows them, each a string of its
  forms in their order (``a``, then ``á``, ``à``...), which count only between texts otherwise
  equal. The marks, digits and ASCII letters are in the order ``collate_chars`` holds. The letters
  beyond ASCII are in ``SORT``'s order (``collate_latin``), and two next to each other are forms of
  one primary unless the first sorts before the second whatever follows (``collate_pairs``);
- the spellings: a letter that sorts as two with a mark of its own (on the Mac ``æ``, after ``ae``).

``SORT`` keeps equal texts in their input order, so its order of two equal letters tells nothing;
the fold makes them one before the order is read. A capture's text is data here: no letter is
placed by its name or its Unicode properties, except that a letter whose decomposition begins with
a letter of two (``ǽ``) is left to that decomposition.
"""

from __future__ import annotations

import ast
import unicodedata
from collections.abc import Iterator
from functools import cmp_to_key
from pathlib import Path

ROOT = Path(__file__).parents[1]
CAPTURES = ROOT / "tests" / "captures"
MODULE = ROOT / "src" / "xlrecalc" / "_letters.py"

FORMS = {"mac": {}, "windows": {"a": "\xaa", "o": "\xba", "2": "\u01bb", "5": "\u01bd"}}
"""Characters placed by ``collate_chars`` and ``collate_pairs`` as a form of another."""
CLICKS = {"mac": {}, "windows": {"\u01c3": "\xbf", "\u01c0\u01c1\u01c2": "\xbb"}}
"""The clicks that sort among the signs, each after the sign it follows (``collate_pairs``)."""
AMONG_LETTERS = {"\u2116": "n", "\u2120": "s", "\u2122": "t"}
"""Signs that sort among the letters where a platform gives them a place of their own: after the
forms of the letter they begin with, which ``collate_signs`` allows and does not decide."""
APOSTROPHE = "\u02bc"
"""What ``ŉ`` begins with on the Mac, where ``ŉ`` equals it and ``n``; placed where ``ŉ`` sorts."""

APART = "\u0345\u0130"
"""Kept by ``=``'s folding and the order, though they equal another text: the iota below, which
``ᾲ`` keeps where it equals its decomposition, and ``İ``, whose equal ``i`` and a dot above are
composed to it instead, since it has its place among the forms of ``i``."""
EQUALITIES = {
    "collate_chars": ("eq",),
    "case_equal": ("eq",),
    "collate_pairs": ("lower", "fold", "next_eq", "spelled_eq"),
    "fold_functions": ("eq", "iota"),
    "collate_signs": ("equal",),
    "fold_more": ("eq",),
}
"""The rows ``{1}={2}`` that tell what one character equals, by suite and group."""


def _rows(platform: str, suite: str) -> Iterator[tuple[str, tuple[str, ...], object]]:
    folder = CAPTURES if platform == "mac" else CAPTURES / platform
    for line in (folder / f"{suite}.tsv").read_text(encoding="utf-8").splitlines():
        if not line.startswith("#"):
            _, group, _, _, inputs, _, value = line.split("\t")
            known = value if value.startswith("#") else ast.literal_eval(value)  # an error's text
            yield group, ast.literal_eval(inputs), known


def folds(platform: str) -> tuple[dict[str, str], dict[str, str]]:
    """Each character ``=`` takes as another, with the one its equals share; and each of those that
    equals a longer text, with that text."""
    equal = [(chr(n), chr(n + 32)) for n in range(ord("A"), ord("Z") + 1)]
    longer: list[tuple[str, str]] = []
    ignored = Signs(platform).ignored
    for suite, groups in EQUALITIES.items():
        for group, inputs, value in _rows(platform, suite):
            if suite == "collate_signs" and group == "facts" and int(value) & 1:  # type: ignore[call-overload]
                group, value = "equal", inputs[0] not in ignored
            if group in groups and value is True and inputs[0] != inputs[1]:
                a, b = inputs
                if len(a) == 1:
                    (equal if len(b) == 1 else longer).append((a, b))
    parent: dict[str, str] = {}

    def root(ch: str) -> str:
        while parent.get(ch, ch) != ch:
            ch = parent[ch]
        return ch

    for a, b in equal:
        parent[root(a)] = root(b)
    sets: dict[str, set[str]] = {}
    for ch in {c for pair in equal for c in pair}:
        sets.setdefault(root(ch), set()).add(ch)
    out: dict[str, str] = {}
    for members in sets.values():  # the one shared: what Python folds the others to, or the first
        shared = min({m.casefold() for m in members} & members or members)
        out.update((m, shared) for m in members if m != shared)

    def fold(text: str) -> str:
        return unicodedata.normalize(
            "NFC", "".join(c if c in APART else out.get(c, c) for c in text)
        )

    spelled: dict[str, str] = {}
    for a, b in longer:  # leaving out what composing the text makes equal
        if a not in APART and fold(b) != fold(unicodedata.normalize("NFC", a)):
            spelled[out.get(a, a)] = fold(b)
    return dict(sorted(out.items())), dict(sorted(spelled.items()))


def spellings(platform: str) -> dict[str, str]:
    """Letters that sort as a longer spelling with a mark of their own, without equalling it."""
    seen: dict[tuple[str, ...], list[object]] = {}
    for group, inputs, value in _rows(platform, "collate_pairs"):
        if group.startswith("spelled"):
            seen.setdefault(inputs, []).append(value)
    return {
        a: b
        for (a, b), values in seen.items()
        if values == [False, True, True]
        and len(b) == 2
        and "'" not in b
        and unicodedata.normalize("NFD", a) == a
        and (a, b) not in {("ǆ", "dz")}  # ``ǆ`` equals ``dž``
    }


class Signs:
    """Where a platform puts the characters of ``collate_chars`` and ``collate_signs``.

    ``ignored``: equal to nothing beside a letter; ``passed``: counting only between texts
    otherwise equal, in order; ``primaries``: each a string of its forms, the letters' among them
    by the ASCII letter or digit alone.
    """

    def __init__(self, platform: str) -> None:
        facts: dict[tuple[str, str], int] = {}
        for group, given, value in _rows(platform, "collate_signs"):
            if group == "facts":
                a, b = given
                v = int(value)  # type: ignore[call-overload]
                facts[a, b] = v
                facts[b, a] = (v & 1) | (0 if v & 3 else 2) | (v & 4) << 1 | (v & 8) >> 1
        less = {g: v for t, g, v in _rows(platform, "collate_chars") if t == "lt"}
        same = {g for t, g, v in _rows(platform, "collate_chars") if t == "eq" and v is True}

        def compare(a: str, b: str) -> int:
            if a == b or (a, b) in same or (b, a) in same:
                return 0
            if (a, b) in facts:
                return 0 if facts[a, b] & 1 else -1 if facts[a, b] & 2 else 1
            return -1 if less[a, b] else 1

        inside = {}
        for group, given, value in _rows(platform, "collate_signs"):
            if group == "inside" and given[1] == "ab":
                inside[given[0]] = value
        signs = list(dict.fromkeys(a for a, _ in facts))
        self.ignored = "".join(sorted(c for c in inside if inside[c] == 1.0))
        # Passed over: before "aab" it is as if absent, though the text is not equal without it.
        after_aab = {
            given[0]: value
            for group, given, value in _rows(platform, "collate_signs")
            if group == "inside" and given[1] == "acb"
        }
        passed = [c for c in inside if inside[c] == 0.0 and after_aab[c] == 2.0]
        old = {c for pair in less for c in pair}
        chars = [c for c in dict.fromkeys([*signs, *old]) if c not in self.ignored]
        if platform == "windows":
            passed += ["'", "-"]
        self.passed = "".join(sorted(passed, key=cmp_to_key(compare)))
        both = [
            c for c in chars if c not in passed and (c in signs or not c.isalpha() or c == "\u00b5")
        ]
        letters = {c for c in both if c.isalpha() and c.isascii()}
        ranked = [
            c for c in both if not c.isalpha() or c in letters or c in inside or c == "\u00b5"
        ]
        ranked = sorted(ranked, key=lambda c: not c.isascii())  # of equals, ASCII's first
        ranked = sorted(ranked, key=cmp_to_key(compare))
        self.primaries: list[str] = []
        for before, ch in zip([None, *ranked], ranked, strict=False):
            if before is not None and compare(before, ch) == 0:
                continue  # equal: the fold makes it the other
            v = None if before is None else facts.get((before, ch))
            if before is None or v is None or v & 4:
                self.primaries.append(ch)
            else:
                self.primaries[-1] += ch


def primaries(
    platform: str, characters: dict[str, str], longer: dict[str, str], spelled: dict[str, str]
) -> list[str]:
    """The platform's primaries in order, each its forms in order."""
    own = {i: v for g, i, v in _rows(platform, "collate_pairs") if g == "next_own"}
    # The pairs were made of LOWER's letters.
    lower = {i[0]: v for g, i, v in _rows(platform, "case_maps") if g == "lower"}

    def folded(ch: str) -> str:
        one = ch if ch in APART else characters.get(ch, ch)
        return longer.get(one, one)

    order = [str(v) for g, _, v in _rows(platform, "collate_latin") if g == "sort"]
    signs = Signs(platform)
    kept = [  # each sign no other stands for; the ASCII letters are placed below
        "".join(c for c in p if folded(c) == c and not (c.isascii() and c.isalpha()))
        for p in signs.primaries
    ]
    out = [p for p in kept if p and p not in AMONG_LETTERS]
    for clicks, after in CLICKS[platform].items():
        at = next(i for i, p in enumerate(out) if after in p) + 1
        out[at:at] = clicks
    apart = True
    placed: set[str] = set("".join(out) + "".join(FORMS[platform].values()))
    before = None
    for ch in order:
        low = str(lower.get(ch, ch))
        if before is not None and before != low:
            apart = apart or own.get((before, low), before.isascii() and low.isascii()) is True
        before = low
        text = folded(ch)
        if platform == "mac" and text == APOSTROPHE + "n":
            text = APOSTROPHE
        first = unicodedata.normalize("NFD", text)[0]
        if len(text) > 1 or text in placed or text in spelled:
            continue
        if text != first and (first in spelled or len(folded(first)) > 1):
            continue  # ``ǽ``: its decomposition places it
        placed.add(text)
        if apart:
            out.append(text)
        else:
            out[-1] += text
        apart = False
    for base, forms in FORMS[platform].items():
        at = next(i for i, p in enumerate(out) if p[0] == base)
        out[at] = out[at][0] + forms + out[at][1:]
    for sign, letter in AMONG_LETTERS.items():
        if sign in signs.primaries and folded(sign) == sign:
            nearest = chr(ord(letter) + 1)
            out.insert(next(i for i, p in enumerate(out) if p[0] == nearest), sign)
    return out


def source() -> str:
    """The module's text."""
    lines = [
        '"""How each platform folds and orders the letters captured: generated, do not edit.',
        "",
        "Written by ``tools/letter_tables.py`` from the captures ``collate_chars``,",
        "``collate_latin``, ``collate_pairs``, ``collate_signs``, ``case_equal``, ``case_maps``,",
        "``fold_functions`` and ``fold_more``.",
        "``*_CHARACTERS``: each character ``=`` takes as another, and the one all its equals",
        "share. ``*_LONGER``: those that equal a longer text, and it. ``*_SPELLED``: letters",
        "that sort as a longer spelling with a mark of their own. ``*_ORDER``: the characters",
        "that differ whatever follows them, in order, each with its other forms after it.",
        "``*_IGNORED``: characters ``=`` takes no notice of; ``*_PASSED``: those that count only",
        "between texts otherwise equal, in order (``collate_signs``). ``APART``: characters the",
        "order keeps from their equals.",
        '"""',
        "",
        f"APART = {_quoted(APART)}",
    ]
    for platform in ("mac", "windows"):
        name = platform.upper()
        characters, longer = folds(platform)
        spelled = spellings(platform)
        order = primaries(platform, characters, longer, spelled)
        lines.append(f"{name}_CHARACTERS: dict[int, str] = {{")
        lines += [f"    0x{ord(a):X}: {_quoted(b)}," for a, b in characters.items()]
        lines.append("}")
        for kind, table in (("LONGER", longer), ("SPELLED", spelled)):
            if table:
                lines.append(f"{name}_{kind}: dict[str, str] = {{")
                lines += [f"    {_quoted(a)}: {_quoted(b)}," for a, b in table.items()]
                lines.append("}")
            else:
                lines.append(f"{name}_{kind}: dict[str, str] = {{}}")
        signs = Signs(platform)
        lines.append(f"{name}_IGNORED = {_quoted(signs.ignored)}")
        lines.append(f"{name}_PASSED = {_quoted(signs.passed)}")
        lines.append(f"{name}_ORDER = (")
        lines += [f"    {_quoted(p)}," for p in order]
        lines.append(")")
    return "\n".join([*lines, ""])


def _quoted(text: str) -> str:
    """The text as an ASCII literal, quoted as the formatter quotes it."""
    inner = ascii(text)[1:-1].replace("\\'", "'")
    return f"'{inner}'" if '"' in text else f'"{inner}"'


if __name__ == "__main__":
    MODULE.write_text(source(), encoding="utf-8")
    print(MODULE)
