"""The regular-expression screen (``xlrecalc._regex_screen``) against patterns that backtrack.

Each adversarial pattern must be reported at a length where its search would run long, and every
search the screen lets through must finish quickly. Those searches run in a child process under
the memory watchdog (``tests/watchdog.py``), never in this one: a screen that let a backtracking
search through would hang there and be killed, not hang the suite.
"""

from __future__ import annotations

import re
import time

from tests.watchdog import bounded
from xlrecalc._regex import compile_pattern
from xlrecalc._regex_screen import LIMIT, screen

# (pattern, the repeated unit, what ends the text): the text is the unit n times, then the end
ADVERSARIAL = [
    (r"(a+)+$", "a", "b"),
    (r"^(a+)+$", "a", "b"),
    (r"(a|a)*$", "a", "b"),
    (r"(a|aa)+$", "a", "b"),
    (r"(.*a){20}", "a", ""),
    (r"(a|ab)*c", "ab", ""),
    (r"(\w|\d\d)+$", "1", "!"),  # (\w|\d) is one character class to re: it cannot backtrack
    (r"(\d+|\w)+$", "1", "!"),
    (r"(a|b|ab)*c", "ab", ""),
    (r"(a+?)+?$", "a", "b"),
    (r"(a*?)*?b", "a", ""),
    (r"((a+)+)+$", "a", "b"),
    (r"(x+x+)+y", "x", ""),
    (r"(a*)*b", "a", ""),
    (r"(\d+)*$", "1", "x"),
    (r"([a-z]+)*\d", "a", ""),
    (r"^(\w+\s?)*$", "word ", "!"),
    (r"^(([a-z])+.)+[A-Z]([a-z])+$", "a", "!"),
    (r"(\s*,\s*)*x", " ,", ""),
    (r"(.*){1,20}x", "a", ""),
    (r"^(a?){25}a{25}$", "a", ""),
    (r"(a|a?)+$", "a", "b"),
    (r"(?:a|ab?)+c", "a", ""),  # (?:a|[ab]) is one character class to re
    (r"(a+)\1+$", "a", "b"),
    (r"^a*a*a*a*a*$", "a", "b"),
    (r".*.*.*=.*", "a", ""),
    (r"\s+$", " ", "x"),
    (r"(\d)(?=(\d{3})+$)", "1", "x"),
    # against the refinements: a delimiter the body can also match, two varying parts between
    # delimiters, a bounded quantifier inside an unbounded one or another bounded one, and
    # bounded quantifiers wide enough to act as unbounded ones
    (r"([a-z.]+\.)+$", "a.", "!"),
    (r"(a+a+\.)+$", "aaaa.", "!"),
    (r"(\d{1,3}\d{1,3}\.)+$", "1111.", "!"),
    (r"(\d{1,3})+$", "1", "x"),
    (r"(\d{1,3}){1,30}$", "1", "x"),
    (r"a{0,30000}a{0,30000}b", "a", ""),
    (r"(\w+\s?)+\.$", "word ", "!"),
]

# What the refinements let through, with the texts that make them work hardest: each is run over
# every length the screen passes, in the child, and must finish quickly
REFINED = [
    (r"^-?\d{1,3}(,\d{3})*(\.\d+)?$", "111,", "x"),
    (r"[\w.+-]+@[\w-]+(\.[\w-]+)+", "a.", "@"),
    (r"^([a-z0-9-]+\.)+[a-z]{2,}$", "ab.", "!"),
    (r"(\.[a-z]+)+\.$", ".a", "!"),
    (r"\w+\s?\.", "a", " "),
    (r"^\d{1,3}(,\d{3})*$", "123,", "x"),
]


POLYNOMIAL = {r"\s+$", r"(\d)(?=(\d{3})+$)"}
"""Patterns that backtrack polynomially, not exponentially: long only over long texts."""


def _text(unit: str, end: str, n: int) -> str:
    return unit * n + end


def test_every_adversarial_pattern_is_reported_where_it_would_run_long() -> None:
    """No search runs here: the screen alone is asked."""
    missed = []
    for pattern, unit, end in ADVERSARIAL:
        compiled = compile_pattern(pattern, False)
        s = screen(compiled.pattern, compiled.flags)
        lengths = (1000, 32767 // len(unit)) if pattern in POLYNOMIAL else (40, 100, 1000)
        lengths = (*lengths, 32767 // len(unit))
        missed += [(pattern, n, s) for n in lengths if s.passes(len(_text(unit, end, n)))]
    assert not missed, missed


def _searches_passed() -> list[tuple[str, int, float]]:
    """Every adversarial search the screen lets through, run, with its time (in a child).

    The time is the thread's CPU time, not the wall clock: under parallel load (``-n auto``) a
    search waits for a core, and the wall clock counts the wait, which says nothing about the
    search. Load moves CPU time far less, so the bound can stay tight.
    """
    out = []
    for pattern, unit, end in ADVERSARIAL + REFINED:
        compiled = compile_pattern(pattern, False)
        s = screen(compiled.pattern, compiled.flags)
        for n in [*range(1, 41), 100, 1000, 32767 // len(unit)]:
            text = _text(unit, end, n)
            if s.passes(len(text)):
                start = time.thread_time()
                compiled.search(text)
                out.append((pattern, n, time.thread_time() - start))
    return out


@bounded(seconds=120)
def test_what_the_screen_lets_through_finishes_quickly() -> None:
    ran = _searches_passed()
    assert ran  # short texts pass: the screen does not refuse everything
    slow = [(p, n, round(t, 3)) for p, n, t in ran if t > 0.5]
    assert not slow, slow


def test_the_limit_is_excels() -> None:
    assert LIMIT == 1_000_000


def test_common_patterns_pass_on_short_texts() -> None:
    """Ordinary patterns over texts of 50 characters are never reported."""
    for pattern in (
        r"^[\w.+-]+@[\w-]+\.[\w.-]+$",
        r"[\w.+-]+@[\w-]+(\.[\w-]+)+",
        r"^\d{4}-\d{2}-\d{2}$",
        r"^\(?\d{3}\)?[-. ]?\d{3}[-. ]?\d{4}$",
        r"^\s+|\s+$",
        r"[^,]+",
        r"-?\d+(\.\d+)?",
        r"^(.*?),\s*(.*)$",
        r"\b\w+\b",
    ):
        compiled = compile_pattern(pattern, False)
        assert screen(compiled.pattern, compiled.flags).passes(50), pattern


def test_a_pattern_the_parser_cannot_read_is_reported() -> None:
    assert not screen("(", 0).passes(1)


def test_the_tail_rule() -> None:
    """A quantifier with nothing after it that can fail backtracks over nothing."""
    for pattern, deg in ((r"\d+", 0), (r"\d+%", 1), (r"\s+$", 1), (r".*x.*y", 2)):
        compiled = re.compile(pattern)
        assert screen(compiled.pattern, compiled.flags).deg == deg, pattern
