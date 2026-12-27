"""How Excel compares values: operators, exact lookups and criteria (ARCHITECTURE.md §4.2-4.4).

Values of different kinds are never compared with Python's ``==``: every function here
dispatches on the kind first, so the text ``"#N/A"`` and the error ``#N/A`` stay apart, as an
``ErrorValue`` never equals text either (§4.2). Captured in ``tests/captures/compare.tsv``:

- operators order numbers < text < logicals; text compares without case (``"straße"="STRASSE"``),
  marks before digits before letters, in the platform's order of text (captures ``collate_latin``,
  ``collate_pairs``, ``collate_texts`` and those before them, on the Mac and on Windows); a blank is
  0, ``""`` or FALSE by what it meets; an error operand gives that error;
- with ``comparison_rounding``, numbers that agree to 15 significant digits are equal, for the
  operators and for criteria; exact lookups (``MATCH``, ``VLOOKUP``) compare exactly;
- ``MATCH``'s and ``VLOOKUP``'s scan and every pattern take text character for character (``"ß"``
  does not find ``"ss"``), while a criterion, ``SWITCH``, ``UNIQUE`` and ``XMATCH`` take it as ``=``
  does (``COUNTIF(r,"ß")`` counts ``"ss"``; captures ``collate_functions``, ``fold_functions``);
- a lookup never matches a blank cell; ``""`` matches an empty text;
- a criterion's text that is one of the seven legacy codes (``"#NULL!"`` to ``"#N/A"``, in any
  case: ``"#n/a"``) matches that error, never the text; the text of a newer code (``"#CALC!"``,
  ``"#SPILL!"``, ...) matches nothing, neither the text nor (shown for ``#CALC!``) the error, and
  ``"#EXTERNAL!"`` is text (capture ``error_text``); a criterion that is an error matches the
  cells holding the usual pair of its text only (capture ``error_pairs``); ``"="`` matches blank
  cells only, ``"<>"`` every cell that is not blank, ``""`` blank cells and empty texts;
- a criterion equal to a number also matches a text cell whose ``VALUE`` is that number, while
  ``"<>3"`` matches every cell but the number (capture ``criteria``, rows ``number_text``).
"""

from __future__ import annotations

import datetime as dt
import functools
import math
import re
from collections.abc import Callable, Mapping, Sequence
from decimal import ROUND_HALF_DOWN, Decimal
from typing import Any, Final, Literal
from unicodedata import combining, normalize

from xlrecalc import _casemaps, _letters
from xlrecalc._numtext import text_to_number
from xlrecalc._platform import DEFAULT_PLATFORM
from xlrecalc._quirks import Quirks
from xlrecalc._regional import EN_US, Region
from xlrecalc._values import BLANK, LEGACY, USUAL, ErrorValue, Value

__all__ = [
    "compare",
    "criterion",
    "lookup_equal",
    "lookup_key",
    "numbers_equal",
    "switch_equal",
    "wildcard",
]

Op = Literal["=", "<>", "<", ">", "<=", ">="]
_NAMED_BY_TEXT: Final = frozenset(LEGACY)
"""A criterion's text that is an error: the seven legacy codes (capture ``error_text``)."""
_MATCHES_NOTHING: Final = frozenset(USUAL) - _NAMED_BY_TEXT
"""A criterion's text that matches nothing, neither the text nor (shown for ``#CALC!`` only, the
one newer error a capture's cell holds) the error: the newer codes (capture ``error_text``).
``"#EXTERNAL!"`` is text."""
NOTHING: Final = object()


def numbers_equal(a: float, b: float, quirks: Quirks = Quirks.EXCEL) -> bool:
    """Whether two numbers are equal under ``comparison_rounding``."""
    if a == b:
        return True
    if not quirks.comparison_rounding or a == 0 or b == 0:
        return False
    if abs(a - b) > _APART * max(abs(a), abs(b)):  # too far apart to share 15 digits
        return False
    return _fifteen(a) == _fifteen(b)


def fifteen_digits(x: float) -> object:
    """A key two numbers share exactly when ``numbers_equal`` takes them as equal."""
    if x == 0 or not math.isfinite(x):
        return x + 0.0  # -0.0 is 0.0
    return _fifteen(x)


_APART: Final = 2e-14
"""Two numbers that round to one 15-digit decimal ``D`` lie within half a unit of its 15th digit
each, ``10 ** (exponent - 14) / 2``, at most ``|x| * 1e-14 / 2``: so they differ by at most
``max(|a|, |b|) * 1e-14``. A pair further apart than twice that is not equal, without the decimal
rounding (``_fifteen``)."""


def _fifteen(x: float) -> Decimal:
    d = Decimal(x)
    return d.quantize(Decimal(1).scaleb(d.adjusted() - 14), rounding=ROUND_HALF_DOWN)


def _rank(v: Value) -> int:
    if isinstance(v, bool):
        return 2
    if isinstance(v, str):
        return 1
    return 0


def _resolve_blank(v: Value, other: Value) -> Value:
    if v is not BLANK:
        return v
    if isinstance(other, bool):
        return False
    if isinstance(other, str):
        return ""
    return 0.0


# The order of text, one shape for both platforms (tables: ``_letters``, from the captures
# ``collate_chars``, ``collate_latin``, ``collate_pairs`` and ``case_equal``). A text is folded to
# what ``=`` takes it as; then its letters' primaries decide, and their marks only between texts
# otherwise equal (``e`` < ``é`` < ``f``), the first letter whose marks differ. On Windows ``'`` and
# ``-`` count after both, the later position first and ``'`` before ``-``. A character the captures
# leave out sorts after all of these, by code point (our choice, CAPTURING.md), and a control
# character before them.

Key = tuple[tuple[int, ...], tuple[tuple[int, int], ...], tuple[tuple[int, int], ...]]
"""Primaries; marks, each its letter's place (negative: an earlier one decides) and rank; ``'`` and
``-``, the same way."""

_UNKNOWN_MARK: Final = 1000
"""The rank of a combining mark no captured form holds: after them all, by code point."""


_IGNORED: Final = "\u00ad"
"""What a text of ignored characters alone folds to: after the empty text, before any other."""


def _folds(
    characters: Mapping[int, str], longer: Mapping[str, str], ignored: str
) -> dict[int, str]:
    """What the order folds each character to: its equals' one, their longer text, or nothing."""
    out = {ord(ch): text for ch, text in longer.items()} | {ord(ch): "" for ch in ignored}
    out.update((n, longer.get(ch, ch)) for n, ch in characters.items())
    return {n: text for n, text in out.items() if chr(n) not in _letters.APART}


_MAC_FOLD: Final = _folds(_letters.MAC_CHARACTERS, _letters.MAC_LONGER, _letters.MAC_IGNORED)
_WINDOWS_FOLD: Final = _folds(
    _letters.WINDOWS_CHARACTERS, _letters.WINDOWS_LONGER, _letters.WINDOWS_IGNORED
)


def folding(table: Mapping[int, str]) -> Callable[[str], str]:
    """The text ``=`` takes a text as: one for all its equals, composed where Unicode composes."""

    def fold(text: str) -> str:
        if text.isascii():
            return text.lower()
        folded = normalize("NFC", normalize("NFC", text).translate(table)) or _IGNORED
        return folded.replace("i\u0307", "\u0130") if "\u0307" in folded else folded

    return fold


def collation(
    order: Sequence[str],
    spelled: Mapping[str, str],
    folds: Mapping[int, str],
    passed_over: str = "",
) -> Callable[[str], Key]:
    """The sort key of folded text, from a platform's primaries, each a string of its forms.

    ``spelled``: letters that sort as two, with a mark of their own. ``folds``: the platform's
    folding, for the letters a character is composed of. ``passed_over``: the characters that count
    only between texts otherwise equal, in their order.
    """
    letters: dict[str, tuple[int, int]] = {}
    for weight, forms in enumerate(order, 1):
        letters.update((ch, (weight, rank)) for rank, ch in enumerate(forms))
    beyond = len(order) + 1
    plain = {chr(n): n - 0x20 for n in range(0x20)}
    plain.update((ch, weight) for ch, (weight, _) in letters.items() if ch.isascii())
    plain.setdefault("\x7f", beyond + 0x7F)
    later = {ch: i for i, ch in enumerate(passed_over)}

    def key(text: str) -> Key:
        special: list[tuple[int, int]] = []
        if later:
            special = [(-i, later[ch]) for i, ch in enumerate(text) if ch in later]
            if special:
                text = "".join([ch for ch in text if ch not in later])
        if text.isascii():
            return tuple([plain[ch] for ch in text]), (), tuple(special)
        bases: list[int] = []
        marks: list[tuple[int, int]] = []

        def put(ch: str) -> None:
            known = letters.get(ch)
            if known is not None:
                bases.append(known[0])
                if known[1]:
                    marks.append((1 - len(bases), known[1]))
            elif ch in spelled:
                put(spelled[ch][0])
                marks.append((1 - len(bases), _UNKNOWN_MARK))
                put(spelled[ch][1])
            elif combining(ch):
                marks.append((1 - len(bases), _UNKNOWN_MARK + ord(ch)))
            else:
                parts = normalize("NFD", ch)
                if parts != ch:
                    for part in parts.translate(folds):  # ``ǽ``, where ``æ`` folds to ``ae``
                        put(part)
                else:
                    code = ord(ch)
                    bases.append(code - 0x20 if code < 0x20 else beyond + code)

        for ch in text:
            put(ch)
        return tuple(bases), tuple(marks), tuple(special)

    return key


def characters(text: str, platform: str) -> str:
    """The text with each character as the one ``=`` takes it as, and no longer spelling.

    What ``MATCH`` and ``VLOOKUP``, a pattern and ``SEARCH`` compare: ``"ß"`` is ``"ẞ"`` and not
    ``"ss"``, ``"é"`` typed as two characters is not ``"é"`` (capture ``fold_functions``). As many
    characters as the text has.
    """
    return text.lower() if text.isascii() else text.translate(_CHARACTERS[platform])


@functools.lru_cache(maxsize=4096)
def spellings(character: str, platform: str) -> frozenset[str]:
    """Every character that ``characters`` turns into ``character``, itself among them.

    ``character`` is a result of ``characters``, not any character.
    """
    codes = [code for code, given in _CHARACTERS[platform].items() if given == character]
    found = {character, character.upper(), *map(chr, codes)}
    return frozenset(c for c in found if characters(c, platform) == character)


def upper(text: str) -> str:
    """``UPPER``, which tells a pivot table's items apart on Windows (``pivot_same_items``)."""
    return text.upper() if text.isascii() else text.translate(_casemaps.UPPER)


_INNER_SIGMA: Final = re.compile("\u03a3(?![ !\"#$%&'+,\\-./:;<=>?@[\\\\\\]_{|}\\t\\r\\n]|\\Z)")
"""A capital sigma that ends no word: Excel takes a word to end with the text or before one of these
characters, and no other sign or space (capture ``final_sigma``)."""


def lower(text: str) -> str:
    """``LOWER``, which ``TEXTBEFORE``, ``TEXTAFTER`` and ``TEXTSPLIT`` compare by without case.

    One character for one, but for a sigma: ``\u03c2`` where it ends a word, else ``\u03c3``
    (captures ``case_maps``, ``fold_more``, ``final_sigma``).
    """
    if text.isascii():
        return text.lower()
    if "\u03a3" in text:
        text = inner_sigmas(text)
    return text.translate(_casemaps.LOWER)


def inner_sigmas(text: str) -> str:
    """The text with each capital sigma that ends no word in lower case."""
    return _INNER_SIGMA.sub("\u03c3", text)


_CHARACTERS: dict[str, dict[int, str]] = {
    "mac": _letters.MAC_CHARACTERS,
    "windows": _letters.WINDOWS_CHARACTERS,
}

FOLDINGS: dict[str, Callable[[str], str]] = {
    "mac": folding(_MAC_FOLD),
    "windows": folding(_WINDOWS_FOLD),
}
"""The one place text is folded for ``=`` and the order of text, by platform."""

COLLATIONS: dict[str, Callable[[str], Key]] = {
    "mac": collation(
        _letters.MAC_ORDER, _letters.MAC_SPELLED, _MAC_FOLD, _IGNORED + _letters.MAC_PASSED
    ),
    "windows": collation(
        _letters.WINDOWS_ORDER,
        _letters.WINDOWS_SPELLED,
        _WINDOWS_FOLD,
        _IGNORED + _letters.WINDOWS_PASSED,
    ),
}
"""The one place the order of text is chosen, by platform; every comparison of text reads it."""


def _with_letter(order: Sequence[str], letter: str, base: str) -> tuple[str, ...]:
    """A platform's primaries with a marked form of ``base`` as a letter of its own after it."""
    at = next(k for k, forms in enumerate(order) if forms.startswith(base))
    return (*order[:at], order[at].replace(letter, ""), letter, *order[at + 1 :])


_BY_LANGUAGE: dict[str, tuple[str, str]] = {"es": ("\u00f1", "n")}
"""The letters a language adds to a platform's order, each after its base (captures
``spanish_order``, ``mexican_order``, ``argentine_order``)."""

for _language, (_letter, _base) in _BY_LANGUAGE.items():
    for _platform, _order, _spelled, _fold, _passed in (
        ("mac", _letters.MAC_ORDER, _letters.MAC_SPELLED, _MAC_FOLD, _letters.MAC_PASSED),
        (
            "windows",
            _letters.WINDOWS_ORDER,
            _letters.WINDOWS_SPELLED,
            _WINDOWS_FOLD,
            _letters.WINDOWS_PASSED,
        ),
    ):
        _name = f"{_platform} {_language}"
        COLLATIONS[_name] = collation(
            _with_letter(_order, _letter, _base), _spelled, _fold, _IGNORED + _passed
        )
        FOLDINGS[_name] = FOLDINGS[_platform]
        _CHARACTERS[_name] = _CHARACTERS[_platform]


def text_order(platform: str, region: str | None) -> str:
    """The order of text for a region on a platform, as a name: ``"windows"``, ``"windows es"``.

    The region's language decides it; a language with no order of its own here has the platform's
    name alone. The functions of this module that take a ``platform`` take this name for it.
    """
    language = (region or "").partition("-")[0].lower()
    return f"{platform} {language}" if language in _BY_LANGUAGE else platform


def text_key(text: str, platform: str) -> Key:
    """A text's place in the platform's order; two texts have one key exactly when ``=``."""
    return COLLATIONS[platform](FOLDINGS[platform](text))


def same_text(a: str, b: str, platform: str) -> bool:
    """Whether ``=`` takes two texts as equal."""
    if a.isascii() and b.isascii():
        return a.lower() == b.lower()
    return a == b or text_key(a, platform) == text_key(b, platform)


def compare(
    a: Value, b: Value, op: Op, quirks: Quirks = Quirks.EXCEL, platform: str = DEFAULT_PLATFORM
) -> bool | ErrorValue:
    """``a op b`` as Excel's comparison operators compute it, in the platform's order of text."""
    if isinstance(a, ErrorValue):
        return a
    if isinstance(b, ErrorValue):
        return b
    a, b = _resolve_blank(a, b), _resolve_blank(b, a)
    if a is BLANK:  # both blank
        a = b = 0.0
    ra, rb = _rank(a), _rank(b)
    if ra != rb:
        order = -1 if ra < rb else 1
    elif ra == 1:
        x, y = str(a), str(b)
        plain = x.isascii() and y.isascii()
        if plain:  # the common case, without the platform's folding
            x, y = x.lower(), y.lower()
        else:
            fold = FOLDINGS[platform]
            x, y = fold(x), fold(y)
        if x == y:
            order = 0
        elif plain and x.isalnum() and y.isalnum():
            order = 1 if x > y else -1  # digits before letters, as the code points are
        else:
            key = COLLATIONS[platform]
            kx, ky = key(x), key(y)
            order = 0 if kx == ky else (1 if kx > ky else -1)
    elif ra == 2:
        order = int(bool(a)) - int(bool(b))
    else:
        p, q = float(a), float(b)  # type: ignore[arg-type]
        order = 0 if numbers_equal(p, q, quirks) else (1 if p > q else -1)
    return {
        "=": order == 0,
        "<>": order != 0,
        "<": order < 0,
        ">": order > 0,
        "<=": order <= 0,
        ">=": order >= 0,
    }[op]


def lookup_equal(lookup: Value, cell: Value, platform: str = DEFAULT_PLATFORM) -> bool:
    """Whether an exact lookup (``MATCH`` type 0, ``VLOOKUP`` FALSE) matches a cell.

    Text is compared character for character (``characters``), without ``=``'s spellings:
    ``MATCH("ß",r,0)`` passes over ``"ss"`` (captures ``collate_functions``, ``fold_functions``);
    ``XMATCH`` and ``XLOOKUP`` take text as ``=`` does. The caller has already returned an error
    lookup value as the result.
    """
    if cell is BLANK or isinstance(cell, ErrorValue):
        return False
    if isinstance(lookup, bool) or isinstance(cell, bool):
        return isinstance(lookup, bool) and isinstance(cell, bool) and lookup == cell
    if isinstance(lookup, str) or isinstance(cell, str):
        return (
            isinstance(lookup, str)
            and isinstance(cell, str)
            and characters(lookup, platform) == characters(cell, platform)
        )
    return float(lookup) == float(cell)  # type: ignore[arg-type]


def switch_equal(a: Value, b: Value, platform: str = DEFAULT_PLATFORM) -> bool:
    """``SWITCH``'s test: a blank is 0, no text meets a number, and text is as ``=`` has it."""
    a = 0.0 if a is BLANK else a
    b = 0.0 if b is BLANK else b
    if isinstance(a, bool) or isinstance(b, bool):
        return isinstance(a, bool) and isinstance(b, bool) and a == b
    if isinstance(a, str) or isinstance(b, str):
        return isinstance(a, str) and isinstance(b, str) and same_text(a, b, platform)
    return a == b


def lookup_key(value: Value, platform: str = DEFAULT_PLATFORM) -> tuple[str, object]:
    """A dictionary key for exact-lookup caches, equal exactly when ``lookup_equal`` matches.

    The kind comes first, so the text ``"#N/A"`` and the error ``#N/A`` are different keys, as are
    1 and TRUE. Blanks and errors get keys of their own, though a lookup never matches them. An
    error's key is its text, as ``UNIQUE`` keeps one error of each text (capture
    ``error_pairs``); the lookups follow the same rule by analogy, not by a capture.
    """
    if isinstance(value, ErrorValue):
        return ("error", value.text)
    if isinstance(value, bool):
        return ("logical", value)
    if isinstance(value, str):
        return ("text", characters(value, platform))
    if isinstance(value, float):
        return ("number", value)
    return ("blank", None)


_WILD = re.compile(r"[*?~]")
_CRITERION = re.compile(r"(<=|>=|<>|=|<|>)?(.*)", re.S)


def criterion(
    value: Value,
    quirks: Quirks = Quirks.EXCEL,
    platform: str = DEFAULT_PLATFORM,
    *,
    date1904: bool = False,
    today: dt.date | None = None,
    region: Region = EN_US,
) -> Callable[[Value], bool]:
    """The test a ``COUNTIF``-family criterion applies to each cell, in the platform's order.

    A criterion equal to a number (``3``, a cell holding 3, ``"3"``, ``"=3"``, ``"3.0"``) also
    matches a text cell whose ``VALUE`` is that number (``" 3"``, ``"03"``, ``"3E0"``, ``"$3"``,
    ``"300%"``, ``"1/3/1900"``), while ``"<>3"`` matches every cell but the number, every text
    included (capture ``criteria``, rows ``number_text``). ``date1904`` and ``today`` read dates
    in the criterion and in such texts, as ``VALUE`` does. The database functions' conditions
    follow the same rule (capture ``database_family``).
    """
    if isinstance(value, ErrorValue):  # the usual pair of its text (capture error_pairs)
        usual = ErrorValue(value.text)
        return lambda cell: isinstance(cell, ErrorValue) and cell == usual
    if value is BLANK:  # a blank cell as the criterion is 0 (capture criteria)
        value = 0.0
    if not isinstance(value, str):
        test = _equal_to(value, quirks, platform)
        if isinstance(value, float) and not isinstance(value, bool):
            return _or_text_number(test, value, quirks, date1904, today, region)
        return test
    m = _CRITERION.fullmatch(value)
    assert m is not None
    op, operand = m[1], m[2]
    if op is None and operand == "":
        return lambda cell: cell is BLANK or cell == ""
    if op == "=" and operand == "":
        return lambda cell: cell is BLANK
    if op == "<>" and operand == "":
        return lambda cell: cell is not BLANK
    target = criterion_value(operand, quirks, date1904, today, region)
    if target is NOTHING:
        if op in (None, "="):
            return lambda cell: False
        if op == "<>":
            return lambda cell: True
        target = ErrorValue(operand.upper())  # an order against a newer error: not captured
        return _ordered(target, op, quirks, platform)
    test = _equal_to(target, quirks, platform)
    number_test = test
    if isinstance(target, float):
        test = _or_text_number(number_test, target, quirks, date1904, today, region)

    if op in (None, "="):
        return test
    if op == "<>":  # "<>3" counts the text "3" (capture criteria)
        return lambda cell: not number_test(cell)
    return _ordered(target, op, quirks, platform)


def _or_text_number(
    number_test: Callable[[Value], bool],
    target: float,
    quirks: Quirks,
    date1904: bool,
    today: dt.date | None,
    region: Region,
) -> Callable[[Value], bool]:
    """``number_test``, or a text cell whose ``VALUE`` equals ``target`` (capture ``criteria``)."""
    seen: dict[str, bool] = {}

    def test(cell: Value) -> bool:
        if not isinstance(cell, str):
            return number_test(cell)
        found = seen.get(cell)
        if found is None:
            number = text_to_number(cell, quirks, date1904=date1904, today=today, region=region)
            found = number is not None and numbers_equal(number, target, quirks)
            if len(seen) < 4096:
                seen[cell] = found
        return found

    return test


def criterion_value(
    operand: str,
    quirks: Quirks,
    date1904: bool = False,
    today: dt.date | None = None,
    region: Region = EN_US,
) -> Any:
    """The value a criterion's operand stands for; ``NOTHING`` for a newer error's text."""
    upper = operand.upper()
    if upper in _NAMED_BY_TEXT:
        return ErrorValue(upper)
    if upper in _MATCHES_NOTHING:
        return NOTHING
    if operand.upper() in ("TRUE", "FALSE"):
        return operand.upper() == "TRUE"
    number = text_to_number(
        operand, quirks, date1904=date1904, today=today, euro=False, region=region
    )
    return operand if number is None else number


def _equal_to(target: Value, quirks: Quirks, platform: str) -> Callable[[Value], bool]:
    if isinstance(target, ErrorValue):
        return lambda cell: isinstance(cell, ErrorValue) and cell == target
    if isinstance(target, bool):
        return lambda cell: isinstance(cell, bool) and cell == target
    if isinstance(target, str):
        if not _WILD.search(target):  # equality as ``=`` has it: ``"ß"`` counts ``"ss"``
            return _text_equal_to(target, platform)
        matches = wildcard(target, platform)
        return lambda cell: isinstance(cell, str) and matches(cell)
    number = float(target)  # type: ignore[arg-type]
    return lambda cell: (
        isinstance(cell, float)
        and not isinstance(cell, bool)
        and numbers_equal(cell, number, quirks)
    )


def _text_equal_to(target: str, platform: str) -> Callable[[Value], bool]:
    """``cell = target`` for text, as ``compare`` has it, with the target folded once."""
    fold, collate = FOLDINGS[platform], COLLATIONS[platform]
    folded = fold(target)
    ascii_target = folded.isascii()
    key = collate(folded)

    def test(cell: Value) -> bool:
        if not isinstance(cell, str):
            return False
        if cell.isascii():
            if ascii_target:  # ASCII keys are equal only when the texts are
                return cell.lower() == folded
            return collate(cell.lower()) == key
        text = fold(cell)
        return text == folded or collate(text) == key

    return test


def _ordered(target: Value, op: str, quirks: Quirks, platform: str) -> Callable[[Value], bool]:
    def test(cell: Value) -> bool:
        if isinstance(cell, ErrorValue) or cell is BLANK or _rank(cell) != _rank(target):
            return False
        result = compare(cell, target, op, quirks, platform)  # type: ignore[arg-type]
        return result is True

    return test


def utf16_units(text: str) -> str:
    """The text with each character outside the first plane as its two surrogates.

    Excel's text is UTF-16, and a wildcard's ``?`` matches one unit of it, so such a character
    takes ``??`` (capture text_family): patterns and texts are matched in this form.
    """
    if text.isascii() or max(text) <= "\uffff":
        return text
    raw = text.encode("utf-16-le")
    return "".join(chr(raw[i] | raw[i + 1] << 8) for i in range(0, len(raw), 2))


def utf16_length(text: str) -> int:
    """The text's length in UTF-16 units: a character outside the first plane counts two.

    Excel's limit of a text, 32,767, counts these units (capture text_family).
    """
    if text.isascii():
        return len(text)
    return len(text) + sum(1 for ch in text if ch > "\uffff")


MAX_TEXT: Final = 32767
"""The longest text, in UTF-16 units."""


def cut(text: str) -> str:
    """A text joined by ``&`` or ``CONCATENATE``, which keep what a text holds (``long_texts``).

    A character outside the first plane may lose its second half, as in Excel.
    """
    if len(text) <= MAX_TEXT // 2 or utf16_length(text) <= MAX_TEXT:
        return text
    raw = text[:MAX_TEXT].encode("utf-16-le", "surrogatepass")[: 2 * MAX_TEXT]
    return raw.decode("utf-16-le", "surrogatepass")


def wildcard(text: str, platform: str = DEFAULT_PLATFORM) -> Callable[[str], bool]:
    """Whether a whole text matches a pattern, without case (capture ``fold_functions``)."""
    regex = pattern(text, platform)
    match = regex.fullmatch
    plain = re.compile(regex.pattern, re.IGNORECASE | re.S | re.ASCII).fullmatch

    def matches(cell: str) -> bool:
        if cell.isascii():  # the common case, without a copy of the text
            return plain(cell) is not None
        return match(characters(utf16_units(cell), platform)) is not None

    return matches


def pattern(text: str, platform: str) -> re.Pattern[str]:
    """``*`` any run, ``?`` one UTF-16 unit, ``~`` escapes.

    Match it to a text as ``utf16_units`` and then ``characters`` give it.
    """
    text = characters(utf16_units(text), platform)
    out, i = [], 0
    while i < len(text):
        ch = text[i]
        if ch == "~" and i + 1 < len(text) and text[i + 1] in "*?~":
            out.append(re.escape(text[i + 1]))
            i += 2
            continue
        out.append(".*" if ch == "*" else "." if ch == "?" else re.escape(ch))
        i += 1
    return re.compile("".join(out), re.S)
