"""Each platform's folding and order of letters (``_letters``, by ``tools/letter_tables.py``)."""

from __future__ import annotations

import pytest
from tools import letter_tables

from xlrecalc import _letters
from xlrecalc._compare import FOLDINGS, characters, compare, text_key

PLATFORMS = ("mac", "windows")


def test_the_module_is_what_the_captures_give() -> None:
    assert letter_tables.MODULE.read_text(encoding="utf-8") == letter_tables.source()


@pytest.mark.parametrize("platform", PLATFORMS)
def test_folding_twice_is_folding_once(platform: str) -> None:
    table = getattr(_letters, f"{platform.upper()}_CHARACTERS")
    for ch in [chr(n) for n in table] + list(table.values()):
        once = FOLDINGS[platform](ch)
        assert FOLDINGS[platform](once) == once, ascii(ch)
        assert characters(characters(ch, platform), platform) == characters(ch, platform)


@pytest.mark.parametrize("platform", PLATFORMS)
def test_composed_and_decomposed_letters_are_equal(platform: str) -> None:
    for a, b in (("é", "e\u0301"), ("ǰ", "J\u030c"), ("ấ", "a\u0302\u0301"), ("İ", "i\u0307")):
        assert compare(a, b, "=", platform=platform) is True


@pytest.mark.parametrize("platform", PLATFORMS)
def test_an_accent_counts_by_its_place(platform: str) -> None:
    words = ["eb", "éá", "éa", "eá", "ea"]
    assert sorted(words, key=lambda w: text_key(w, platform)) == words[::-1]


def test_every_ascii_character_has_a_key_among_the_others() -> None:
    for platform in PLATFORMS:
        for n in range(128):
            mixed = text_key(chr(n) + "é", platform)
            assert mixed[0][:-1] == text_key(chr(n), platform)[0], n
