"""Which equality of text each kind of comparison uses (captures ``collate_functions``,
``fold_functions``).

The operators' ``=`` folds ``ß`` to ``ss``; a criterion's equality and a binary search follow it,
and so do ``XMATCH`` and ``XLOOKUP``; ``MATCH``'s and ``VLOOKUP``'s scan takes character for
character, and a binary search finds the first of equal entries.
"""

from xlrecalc import evaluate
from xlrecalc._compare import compare, criterion, lookup_equal, lookup_key


def test_operators_fold_sharp_s():
    assert compare("ß", "ss", "=", platform="mac") is True
    assert compare("ae", "æ", "=", platform="mac") is False


def test_criterion_equality_is_the_operators():
    assert criterion("ß", platform="mac")("ss")
    assert criterion("ss", platform="mac")("ß")
    assert criterion("SS", platform="mac")("ß")
    assert not criterion("ae", platform="mac")("æ")
    assert not criterion("<>ß", platform="mac")("ss")


def test_exact_match_takes_character_for_character():
    assert lookup_equal("A", "a")
    assert not lookup_equal("ß", "ss")
    assert lookup_key("ß") != lookup_key("ss")
    assert lookup_key("ABC") == lookup_key("abc")
    assert evaluate('MATCH("ß",{"ss";"ß"},0)', platform="mac") == 2.0
    assert evaluate('MATCH("ß",{"ss";"ẞ"},0)') == 2.0
    assert evaluate('MATCH("é",{"e\u0301";"É"},0)') == 2.0


def test_xmatch_and_xlookup_take_text_as_the_operators_do():
    for platform in ("mac", "windows"):
        assert evaluate('_xlfn.XLOOKUP("ß",{"ss";"ß"},{1;2})', platform=platform) == 1.0
        assert evaluate('_xlfn.XMATCH("é",{"e\u0301";"É"})', platform=platform) == 1.0
    assert evaluate('_xlfn.XMATCH("æ",{"ae"})', platform="windows") == 1.0


def test_letters_beyond_latin_1_sort_beside_their_base():
    words = '{"z";"łódź";"lody";"lodz";"Ładny"}'
    for platform in ("mac", "windows"):
        got = [
            evaluate(f"INDEX(_xlfn._xlws.SORT({words}),{k})", platform=platform)
            for k in range(1, 6)
        ]
        assert got == ["Ładny", "lody", "lodz", "łódź", "z"]


def test_textbefore_and_textsplit_ignore_case_as_lower_does():
    assert evaluate('_xlfn.TEXTBEFORE("ßaXb","x",1,1)') == "ßa"
    assert evaluate('_xlfn.TEXTBEFORE("aİb","i",1,1)') == "a"
    assert evaluate('COLUMNS(_xlfn.TEXTSPLIT("a\u017fb","s",,,1))') == 1.0


# SORT of the table of capture collate_functions, as Excel gave it
SORTED = (
    "-a", "a", "A", "a b", "a_b", "a-b", "a10", "a9", "aa", "ab", "ae", "æ", "b", "co-op", "co'op",
    "coop", "naive", "naïve", "oe", "œ", "resume", "résumé", "ss", "ß",
)  # fmt: skip


def _xmatch(key: str, words: tuple[str, ...], search: int) -> object:
    array = ";".join(f'"{w}"' for w in words)
    return evaluate(f'_xlfn.XMATCH("{key}",{{{array}}},0,{search})', platform="mac")


def test_binary_search_finds_the_first_equal_entry():
    # Excel's values (capture collate_functions); the bisection reaches "A" and "ß" first
    assert _xmatch("a", SORTED, 2) == 2.0
    assert _xmatch("A", SORTED, 2) == 2.0
    assert _xmatch("ss", SORTED, 2) == 23.0
    assert _xmatch("ß", SORTED, 2) == 23.0
    assert _xmatch("a", SORTED[::-1], -2) == 22.0  # our choice: the first in the file's order
