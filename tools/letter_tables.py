"""Write ``src/xlrecalc/_letters.py``: how each platform folds and orders the letters captured.

    uv run python tools/letter_tables.py

From the captures ``collate_latin``, ``collate_pairs``, ``case_equal`` and ``case_maps``, for Excel
for Mac and Excel for Windows apart:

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
from pathlib import Path

ROOT = Path(__file__).parents[1]
CAPTURES = ROOT / "tests" / "captures"
MODULE = ROOT / "src" / "xlrecalc" / "_letters.py"

MARKS = {
    "mac": " _-,;:!¡?¿.'\"«»()[]{}§¶@*/\\&#%`^+<=>|~$",
    "windows": ' !"#$%&()*,./:;?@[\\]^_`{|}~¡¿\u01c3+<=>«»\u01c0\u01c1\u01c2§µ¶',
}
"""The order of the marks (capture ``collate_chars``; the clicks, ``collate_pairs``). Windows' ``'``
and ``-`` are not in it: they count only between texts otherwise equal."""
FORMS = {"mac": {}, "windows": {"a": "ª", "o": "º", "2": "\u01bb", "5": "\u01bd"}}
"""Characters placed by ``collate_chars`` and ``collate_pairs`` as a form of another."""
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
    for suite, groups in EQUALITIES.items():
        for group, inputs, value in _rows(platform, suite):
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
    out = [*MARKS[platform], *"0123456789"]
    apart = True
    placed: set[str] = set("".join(FORMS[platform].values())) | set(MARKS[platform])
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
    return out


def _strings(items: list[str], indent: str = "    ", width: int = 96) -> list[str]:
    """Literals of the joined items, no line past ``width``."""
    lines, line = [], ""
    for item in items:
        text = ascii(item)[1:-1] if "'" not in item else item
        text = text.replace('"', '\\"')
        if len(indent) + 2 + len(line) + len(text) > width:
            lines.append(f'{indent}"{line}"')
            line = ""
        line += text
    return [*lines, f'{indent}"{line}"']


def source() -> str:
    """The module's text."""
    lines = [
        '"""How each platform folds and orders the letters captured: generated, do not edit.',
        "",
        "Written by ``tools/letter_tables.py`` from the captures ``collate_latin``,",
        "``collate_pairs``, ``case_equal``, ``case_maps``, ``collate_chars``, ``fold_functions``.",
        "``*_CHARACTERS``: each character ``=`` takes as another, and the one all its equals",
        "share. ``*_LONGER``: those that equal a longer text, and it. ``*_SPELLED``: letters",
        "that sort as a longer spelling with a mark of their own. ``*_ORDER``: the characters",
        "that differ whatever follows them, in order, each with its other forms after it.",
        "``APART``: characters the order keeps from their equals.",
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
