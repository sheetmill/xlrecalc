r"""Excel's regular expressions (PCRE2, Unicode properties on) as Python ``re`` patterns.

Excel's ``REGEXTEST``, ``REGEXEXTRACT``, ``REGEXREPLACE`` and the lookups' match mode 3 take
PCRE2 patterns with Unicode classes (capture ``regex_family``: ``\d`` matches ``٣``, ``\w``
``é``, ``\s`` a no-break space), which Python's ``re`` gives for ``str`` patterns. ``translate``
rewrites the PCRE2 syntax ``re`` spells differently and refuses, with ``UnsupportedError``, what it
has no faithful rewriting for; ``compile_pattern`` caches the result. The translation reads the
pattern once, left to right, with no recursion.
"""

from __future__ import annotations

import functools
import re

__all__ = ["InvalidError", "UnsupportedError", "compile_pattern", "translate"]


class UnsupportedError(Exception):
    """A PCRE2 construct with no faithful ``re`` rewriting; the message names it."""


class InvalidError(Exception):
    """A pattern PCRE2 rejects (Excel's ``#VALUE!``)."""


_HSPACE = "\\t \\xa0\\u1680\\u180e\\u2000-\\u200a\\u202f\\u205f\\u3000"
_VSPACE = "\\n\\x0b\\f\\r\\x85\\u2028\\u2029"
# Escapes whose meaning differs: (outside a class, inside a class); None inside means refused.
_ESCAPES: dict[str, tuple[str, str | None]] = {
    "h": (f"[{_HSPACE}]", _HSPACE),
    "H": (f"[^{_HSPACE}]", None),
    "v": (f"[{_VSPACE}]", _VSPACE),
    "V": (f"[^{_VSPACE}]", None),
    "R": (f"(?:\\r\\n|[{_VSPACE}])", None),
    "N": ("[^\\n]", None),
    "z": ("\\Z", None),
    "Z": ("(?=\\n?\\Z)", None),
    "e": ("\\x1b", "\\x1b"),
}
_REFUSED_ESCAPES = {
    "K": "\\K (reset of the match start)",
    "G": "\\G (the previous match's end)",
    "X": "\\X (an extended grapheme cluster)",
    "p": "\\p{...} (a Unicode property)",
    "P": "\\P{...} (a Unicode property)",
    "C": "\\C (one code unit)",
    "g": "\\g (a group by number or name)",
}
# POSIX classes PCRE2 takes as Unicode classes (PCRE2_UCP), as their ``re`` content.
_POSIX = {
    "alpha": "^\\W\\d_",
    "digit": "\\d",
    "alnum": "^\\W_",
    "space": "\\s",
    "word": "\\w",
    "xdigit": "0-9A-Fa-f",
}
_NAME = re.compile(r"[A-Za-z_][A-Za-z0-9_]*")


def _escape_char(code: int) -> str:
    return f"\\U{code:08x}"


def translate(pattern: str) -> str:
    r"""The ``re`` pattern for a PCRE2 pattern, or ``UnsupportedError``/``InvalidError``.

    Rewritten: ``\h \H \v \V \R \N \z \Z \e``, ``\Q...\E``, ``\x{...}``,
    ``\o{...}``, ``\cX``, POSIX classes, ``(?<name>``, ``(?'name'``, ``\k<name>``,
    ``\k'name'``, ``\k{name}``, and a leading ``(*UCP)``. Refused: the escapes of
    ``_REFUSED_ESCAPES``, branch reset ``(?|``, recursion and subroutine calls, other verbs,
    callouts, and ``(?^`` flags.
    """
    out: list[str] = []
    i, n = 0, len(pattern)
    in_class = False
    class_start = 0
    while pattern.startswith("(*UCP)", i):
        i += 6
    if pattern.startswith("(*", i):
        raise UnsupportedError("a (*VERB) at the pattern's start")
    while i < n:
        ch = pattern[i]
        if ch == "\\":
            if i + 1 >= n:
                raise InvalidError("a trailing backslash")
            e = pattern[i + 1]
            if e == "Q":
                end = pattern.find("\\E", i + 2)
                literal = pattern[i + 2 :] if end < 0 else pattern[i + 2 : end]
                out.append(re.escape(literal))
                i = n if end < 0 else end + 2
                continue
            if e == "E":
                i += 2
                continue
            if e in _REFUSED_ESCAPES:
                raise UnsupportedError(_REFUSED_ESCAPES[e])
            if e in _ESCAPES:
                outside, inside = _ESCAPES[e]
                if in_class:
                    if inside is None:
                        raise UnsupportedError(f"\\{e} inside a character class")
                    out.append(inside)
                else:
                    out.append(outside)
                i += 2
                continue
            if e in "xo" and i + 2 < n and pattern[i + 2] == "{":
                end = pattern.find("}", i + 3)
                if end < 0:
                    raise InvalidError(f"\\{e}{{ without its end")
                digits = pattern[i + 3 : end]
                try:
                    code = int(digits, 16 if e == "x" else 8)
                except ValueError:
                    raise InvalidError(f"\\{e}{{{digits}}}") from None
                if code > 0x10FFFF:
                    raise InvalidError("a code point past U+10FFFF")
                out.append(_escape_char(code))
                i = end + 1
                continue
            if e == "x":  # PCRE2 takes up to two hex digits, re exactly two
                end = i + 2
                while end < min(n, i + 4) and pattern[end] in "0123456789abcdefABCDEF":
                    end += 1
                if end == i + 2:  # capture regex_family: \x and \xZ are #VALUE!
                    raise InvalidError("\\x without a hex digit")
                out.append(_escape_char(int(pattern[i + 2 : end], 16)))
                i = end
                continue
            if e == "c":
                if i + 2 >= n:
                    raise InvalidError("\\c at the end")
                out.append(_escape_char(ord(pattern[i + 2].upper()) ^ 0x40))
                i += 3
                continue
            if e == "k" and i + 2 < n and pattern[i + 2] in "<'{":
                close = {"<": ">", "'": "'", "{": "}"}[pattern[i + 2]]
                end = pattern.find(close, i + 3)
                name = pattern[i + 3 : end] if end > 0 else ""
                if not _NAME.fullmatch(name):
                    raise InvalidError("a back reference without a name")
                out.append(f"(?P={name})")
                i = end + 1
                continue
            out.append(pattern[i : i + 2])
            i += 2
            continue
        if in_class:
            if ch == "[" and pattern.startswith("[:", i):
                end = pattern.find(":]", i + 2)
                if end > 0:
                    name = pattern[i + 2 : end]
                    negated = name.startswith("^")
                    content = _POSIX.get(name.removeprefix("^"))
                    if content is None or negated:
                        raise UnsupportedError(f"the POSIX class [:{name}:]")
                    if content.startswith("^"):
                        if out[-1] != "[" or i != class_start + 1:
                            raise UnsupportedError(f"[:{name}:] beside other class members")
                        out[-1] = "[^"
                        out.append(content[1:])
                        i = end + 2
                        if not pattern.startswith("]", i):
                            raise UnsupportedError(f"[:{name}:] beside other class members")
                        continue
                    out.append(content)
                    i = end + 2
                    continue
            if ch == "]" and i > class_start + 1 + (pattern[class_start + 1] == "^"):
                in_class = False
            out.append(ch)
            i += 1
            continue
        if ch == "[":
            in_class, class_start = True, i
            out.append(ch)
            i += 1
            if pattern.startswith("^", i):
                out.append("^")
                i += 1
            if pattern.startswith("]", i):  # a leading ] is a member
                out.append("\\]")
                i += 1
            continue
        if ch == "(" and pattern.startswith("(?", i):
            rest = pattern[i + 2 : i + 3]
            if pattern.startswith("(?<", i) and pattern[i + 3 : i + 4] not in ("=", "!"):
                end = pattern.find(">", i + 3)
                name = pattern[i + 3 : end] if end > 0 else ""
                if not _NAME.fullmatch(name):
                    raise InvalidError("a group name")
                out.append(f"(?P<{name}>")
                i = end + 1
                continue
            if rest == "'":
                end = pattern.find("'", i + 3)
                name = pattern[i + 3 : end] if end > 0 else ""
                if not _NAME.fullmatch(name):
                    raise InvalidError("a group name")
                out.append(f"(?P<{name}>")
                i = end + 1
                continue
            if rest == "|":
                raise UnsupportedError("a branch reset (?|...)")
            if (
                rest == "R"
                or rest.isdigit()
                or (rest in ("+", "-") and pattern[i + 3 : i + 4].isdigit())
                or rest == "&"
            ):
                raise UnsupportedError("recursion or a subroutine call")
            if rest == "^":
                raise UnsupportedError("(?^ flags")
            if rest == "C":
                raise UnsupportedError("a callout")
            if pattern.startswith("(?P>", i):
                raise UnsupportedError("a subroutine call")
        if ch == "(" and pattern.startswith("(*", i):
            raise UnsupportedError("a (*VERB)")
        out.append(ch)
        i += 1
    return "".join(out)


@functools.lru_cache(maxsize=1024)
def compile_pattern(pattern: str, ignore_case: bool) -> re.Pattern[str]:
    """The compiled pattern, or ``UnsupportedError`` or ``InvalidError`` (cached).

    Flags at the pattern's start that turn one off, ``(?-i)``, apply to all of it, as a group
    around the rest does in ``re``; flags set anywhere else are reported, since ``re`` takes
    them only at the start and PCRE2 to the end of their group.
    """
    if _nesting(pattern) > _MAX_NESTING:
        raise InvalidError("parentheses are too deeply nested")
    text = translate(pattern)
    lead = _LEADING_FLAGS.match(text)
    if lead and "-" in lead[1]:
        text = f"(?{lead[1]}:{text[lead.end() :]})"
    try:
        return re.compile(text, re.IGNORECASE if ignore_case else 0)
    except re.error as error:
        if "look-behind requires fixed-width" in str(error):
            raise UnsupportedError("a look-behind of varying length") from None
        if "global flags not at the start" in str(error):
            raise UnsupportedError("flags set inside the pattern") from None
        raise InvalidError(str(error)) from None


_MAX_NESTING = 250
"""PCRE2's limit on nested parentheses: 251 is ``#VALUE!`` in Excel (capture ``regex_limit``)."""


def _nesting(pattern: str) -> int:
    r"""The deepest nesting of parentheses, outside escapes, ``\Q...\E`` and character classes."""
    depth = deepest = 0
    i, n, in_class = 0, len(pattern), False
    while i < n:
        ch = pattern[i]
        if ch == "\\":
            if pattern.startswith("Q", i + 1):
                end = pattern.find("\\E", i + 2)
                i = n if end < 0 else end + 2
                continue
            i += 2
            continue
        if in_class:
            in_class = ch != "]"
        elif ch == "[":
            in_class = True
            i += 1 if pattern[i + 1 : i + 2] != "]" else 2  # a ] first is a member
            if pattern.startswith("^]", i):
                i += 2
            continue
        elif ch == "(":
            depth += 1
            deepest = max(deepest, depth)
        elif ch == ")":
            depth = max(depth - 1, 0)
        i += 1
    return deepest


_LEADING_FLAGS = re.compile(r"\(\?([a-zA-Z]*-[a-zA-Z]+|[a-zA-Z]+)\)")
