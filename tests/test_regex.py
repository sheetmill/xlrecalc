"""PCRE2 patterns as ``re`` patterns (``xlrecalc._regex``); Excel's values: ``regex_family``."""

from __future__ import annotations

import pytest

from xlrecalc._regex import InvalidError, UnsupportedError, compile_pattern, translate


@pytest.mark.parametrize(
    ("pattern", "text", "found"),
    [
        (r"a\hb", "a\tb", "a\tb"),
        (r"a\vb", "a\nb", "a\nb"),
        (r"a\Rb", "a\r\nb", "a\r\nb"),
        (r"\N", "\na", "a"),
        (r"abc\z", "abc\n", None),
        (r"abc\Z", "abc\n", "abc"),
        (r"\Q.*\E", "a.*", ".*"),
        (r"\x{62}", "abc", "b"),
        (r"\x6", "a\x06", "\x06"),
        (r"\o{143}", "abc", "c"),
        (r"[[:digit:]]+", "a12", "12"),
        (r"[[:alpha:]]", "1é", "é"),
        (r"(?<n>a)\k<n>", "aa", "aa"),
        (r"(?'n'a)\k'n'", "aa", "aa"),
        (r"(*UCP)\w", "é", "é"),
        (r"(?-i)A", "aA", "A"),
        (r"[]a]", "]", "]"),
    ],
)
def test_a_translated_pattern_finds_what_pcre2_finds(pattern, text, found):
    m = compile_pattern(pattern, False).search(text)
    assert (m.group(0) if m else None) == found


@pytest.mark.parametrize(
    "pattern",
    [r"a\Kb", r"\p{L}", r"\X", r"(?|(a)|(b))", r"(?R)", r"(?1)", r"(?&n)", r"(?<=a|bc)x",
     r"a(?i)b", r"[\R]", r"(*CR)a", r"[[:upper:]]"],
)  # fmt: skip
def test_what_has_no_faithful_rewriting_is_refused(pattern):
    with pytest.raises(UnsupportedError):
        compile_pattern(pattern, False)


@pytest.mark.parametrize("pattern", ["(", "[a", "*a", "a{2,1}", "\\", r"\k<1>"])
def test_an_invalid_pattern_is_invalid(pattern):
    with pytest.raises(InvalidError):
        compile_pattern(pattern, False)


def test_flags_turned_off_mid_name_are_not_a_subroutine_call():
    assert translate("(?-i)x") == "(?-i)x"
