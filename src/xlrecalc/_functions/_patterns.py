"""REGEXTEST, REGEXEXTRACT and REGEXREPLACE (capture ``regex_family``).

Patterns are PCRE2's, translated by :mod:`xlrecalc._regex`; a construct it does not translate is
reported (``Context.unsupported``), an invalid pattern is ``#VALUE!``. A number or logical given
as text is its text, as ``&`` writes it.
"""

from __future__ import annotations

import math
import re
from typing import Any

from xlrecalc._arrays import NotImplementedFormError
from xlrecalc._coerce import Context, to_number
from xlrecalc._formula import MISSING
from xlrecalc._functions._registry import function
from xlrecalc._regex import InvalidError, UnsupportedError, compile_pattern
from xlrecalc._regex_screen import passes
from xlrecalc._values import BLANK, ErrorValue

NA, VALUE = ErrorValue.NA, ErrorValue.VALUE
T = "text"


def _small(v: Any, ctx: Context, top: int) -> int | ErrorValue:
    """A mode or case argument, truncated, 0 to ``top``; empty is 0, else ``#VALUE!``."""
    if v is MISSING or v is BLANK:
        return 0
    x = to_number(v, ctx)
    if isinstance(x, ErrorValue):
        return x
    k = math.trunc(x)
    return k if 0 <= k <= top else VALUE


def _pattern(pattern: str, case: Any, ctx: Context) -> re.Pattern[str] | ErrorValue:
    ignore = _small(case, ctx, 1)
    if isinstance(ignore, ErrorValue):
        return ignore
    try:
        return compile_pattern(pattern, bool(ignore))
    except InvalidError:
        return VALUE
    except UnsupportedError as why:
        return ctx.unsupported(f"the regular expression construct {why}")  # type: ignore[attr-defined, no-any-return]


REGEX_LIMIT = "a regular expression whose estimated worst case passes Excel's match limit"


def screened(compiled: re.Pattern[str], text: str) -> None:
    """Refuse a search whose estimated worst case passes Excel's limit (``_regex_screen``).

    The cell is reported and keeps its value: Excel gives ``#VALUE!`` past its limit, and the
    estimate is not its step count, so neither ``#VALUE!`` nor a value is given here.
    """
    if not passes(compiled, len(text)):
        raise NotImplementedFormError(REGEX_LIMIT)


def compiled_key(key: str, ctx: Context) -> re.Pattern[str] | ErrorValue:
    """A lookup's key in match mode 3 as its pattern, case sensitive (``XLOOKUP``, ``XMATCH``)."""
    return _pattern(key, 0.0, ctx)


_REGEX_NOTE = (
    "reported, not computed: a PCRE2 construct re has no faithful rewriting for (\\K, \\p{...}, "
    "\\X, branch reset, recursion, a look-behind of varying length, flags inside the pattern), and "
    "a search whose estimated worst case passes Excel's match limit"
)


@function(
    "_xlfn.REGEXTEST", T, T, "raw", min_args=2, category=T, status="partial", note=_REGEX_NOTE
)
def REGEXTEST(ctx: Context, text: str, pattern: str, case: Any = MISSING) -> Any:
    """Whether the pattern matches somewhere in the text; ``case`` 1 ignores case."""
    compiled = _pattern(pattern, case, ctx)
    if isinstance(compiled, ErrorValue):
        return compiled
    screened(compiled, text)
    return compiled.search(text) is not None


@function(
    "_xlfn.REGEXEXTRACT",
    T,
    T,
    "raw",
    "raw",
    min_args=2,
    category=T,
    status="partial",
    note=_REGEX_NOTE,
)
def REGEXEXTRACT(
    ctx: Context, text: str, pattern: str, mode: Any = MISSING, case: Any = MISSING
) -> Any:
    """The first match (mode 0), every match as a row (1), or the first match's groups (2).

    No match is ``#N/A``; in mode 2 a pattern without groups is ``#VALUE!`` and a group that
    took no part is ``#N/A``.
    """
    how = _small(mode, ctx, 2)
    if isinstance(how, ErrorValue):
        return how
    compiled = _pattern(pattern, case, ctx)
    if isinstance(compiled, ErrorValue):
        return compiled
    if how == 2 and compiled.groups == 0:
        return VALUE
    screened(compiled, text)
    if how == 1:
        found = [m.group(0) for m in compiled.finditer(text)]
        return (tuple(found),) if found else NA
    m = compiled.search(text)
    if m is None:
        return NA
    if how == 0:
        return m.group(0)
    return (tuple(NA if g is None else g for g in m.groups()),)


_C_ESCAPES = {"a": "\a", "e": "\x1b", "f": "\f", "n": "\n", "r": "\r", "t": "\t"}
_REFERENCE = re.compile(r"\$(\d+)|\$\{([^}]*)\}|\\(\d)|\$(.?)|\\(.?)", re.DOTALL)


def _expand(replacement: str, compiled: re.Pattern[str], ctx: Context) -> Any:
    r"""The replacement's parts, or ``#VALUE!``, or the reported construct.

    ``$n``, ``${n}`` and ``\n`` are group n, ``${name}`` a named group, ``$0`` and ``$&`` the
    match, ``$_`` the whole text, ``$$`` and ``\$`` a dollar, ``\n``, ``\t``, ``\a`` and the
    other C escapes their characters; a group the pattern lacks, a lone ``$``, ``$+`` and a ``$``
    before a letter are ``#VALUE!`` (capture ``regex_family``). Another backslash escape is
    reported (PCRE2 gives ``\u`` and ``\l`` meanings of their own).
    """
    parts: list[Any] = []  # str, int (a group), a name, or None for the whole text
    at = 0
    for ref in _REFERENCE.finditer(replacement):
        parts.append(replacement[at : ref.start()])
        at = ref.end()
        number, name, back, after_dollar, after_slash = ref.groups()
        if number is not None or back is not None:
            k = int(number if number is not None else back)
            if k > compiled.groups:
                return VALUE
            parts.append(k)
        elif name is not None and name.isdigit():
            if int(name) > compiled.groups:
                return VALUE
            parts.append(int(name))
        elif name is not None:
            if name not in compiled.groupindex:
                return VALUE
            parts.append(("name", name))
        elif after_dollar is not None:
            if after_dollar == "$":
                parts.append("$")
            elif after_dollar == "&":
                parts.append(0)
            elif after_dollar == "_":
                parts.append(None)
            else:  # a lone $, $+, a $ before a letter (capture regex_family: $B is #VALUE!)
                return VALUE
        elif after_slash == "$":
            parts.append("$")
        elif after_slash in _C_ESCAPES:
            parts.append(_C_ESCAPES[after_slash])
        else:
            return ctx.unsupported(f"the replacement \\{after_slash}")  # type: ignore[attr-defined]
    parts.append(replacement[at:])
    return parts


@function(
    "_xlfn.REGEXREPLACE",
    T,
    T,
    T,
    "raw",
    "raw",
    min_args=3,
    category=T,
    status="partial",
    note=_REGEX_NOTE,
)
def REGEXREPLACE(
    ctx: Context,
    text: str,
    pattern: str,
    replacement: str,
    occurrence: Any = MISSING,
    case: Any = MISSING,
) -> Any:
    """The text with every match replaced (occurrence 0), or the n-th, or n-th from the end."""
    if occurrence is MISSING or occurrence is BLANK:
        nth = 0
    else:
        x = to_number(occurrence, ctx)
        if isinstance(x, ErrorValue):
            return x
        nth = math.trunc(x)
    compiled = _pattern(pattern, case, ctx)
    if isinstance(compiled, ErrorValue):
        return compiled
    parts = _expand(replacement, compiled, ctx)
    if not isinstance(parts, list):
        return parts
    screened(compiled, text)

    def fill(m: re.Match[str]) -> str:
        out = []
        for p in parts:
            if isinstance(p, str):
                out.append(p)
            elif p is None:
                out.append(text)
            elif isinstance(p, tuple):
                out.append(m.group(p[1]) or "")
            else:
                out.append(m.group(p) or "")
        return "".join(out)

    if nth == 0:
        return compiled.sub(fill, text)
    matches = list(compiled.finditer(text))
    k = nth - 1 if nth > 0 else len(matches) + nth
    if not 0 <= k < len(matches):
        return text
    m = matches[k]
    return text[: m.start()] + fill(m) + text[m.end() :]
