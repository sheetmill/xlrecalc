"""A formula moved from one cell to another, as Excel fills it, on the raw text.

Relative parts of references shift, absolute parts stay; strings, quoted sheet names and
bracketed parts (structured references, book indexes) are left as they are. Shared formulas'
members, conditional formats' cells and the structural edits all move formulas this way.
"""

from __future__ import annotations

import re

from xlrecalc._grammar._tokens import column_number

__all__ = ["MAX_COL", "MAX_ROW", "SCAN", "translate"]

MAX_COL = 16384
MAX_ROW = 1048576
SCAN = re.compile(
    r"""
      (?P<skip>"(?:[^"]|"")*" | '(?:[^']|'')*'!? | \[[^\]]*\] )
    | (?<![\w.$])(?P<cell>(?P<ca>\$?)(?P<col>[A-Za-z]{1,3})(?P<ra>\$?)(?P<row>\d+))(?![\w.(\[!])
    | (?<![\w.$])(?P<cols>(?P<c1a>\$?)(?P<c1>[A-Za-z]{1,3}):(?P<c2a>\$?)(?P<c2>[A-Za-z]{1,3}))
      (?![\w.(\[])
    | (?<![\w.$:])(?P<rows>(?P<r1a>\$?)(?P<r1>\d+):(?P<r2a>\$?)(?P<r2>\d+))(?![\w.])
    """,
    re.VERBOSE,
)


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


_REF_RANGE = re.compile(r"#REF!:\$?[A-Za-z]{1,3}\$?\d+|\$?[A-Za-z]{1,3}\$?\d+:#REF!|#REF!:#REF!")


def translate(
    text: str, row: int, col: int, to_row: int, to_col: int, *, wrap: bool = False
) -> str:
    """A formula (file form) in the 0-based cell (row, col), moved to (to_row, to_col).

    Relative parts of references shift with the move, absolute parts stay; a reference moved
    off the sheet becomes ``#REF!``, as when Excel fills a formula. This gives the dependent
    cells of a shared formula their own text. With ``wrap``, a reference moved off one edge
    comes back from the other (a conditional format's stop, capture ``cf_cfvo``).
    """
    dr, dc = to_row - row, to_col - col

    def shift(value: int, absolute: str, delta: int, limit: int) -> int | None:
        moved = value if absolute else value + delta
        if wrap:
            return (moved - 1) % limit + 1
        return moved if 1 <= moved <= limit else None

    def rewrite(m: re.Match[str]) -> str:
        if m["skip"] is not None:
            return m["skip"]
        if m["cell"] is not None:
            c, r = column_number(m["col"]), int(m["row"])
            if c > MAX_COL or not 1 <= r <= MAX_ROW:
                return m["cell"]
            c2, r2 = shift(c, m["ca"], dc, MAX_COL), shift(r, m["ra"], dr, MAX_ROW)
            if c2 is None or r2 is None:
                return "#REF!"
            return f"{m['ca']}{_letters(c2)}{m['ra']}{r2}"
        if m["cols"] is not None:
            a, b = column_number(m["c1"]), column_number(m["c2"])
            if max(a, b) > MAX_COL:
                return m["cols"]
            a2, b2 = shift(a, m["c1a"], dc, MAX_COL), shift(b, m["c2a"], dc, MAX_COL)
            if a2 is None or b2 is None:
                return "#REF!"
            return f"{m['c1a']}{_letters(a2)}:{m['c2a']}{_letters(b2)}"
        a, b = int(m["r1"]), int(m["r2"])
        if not (1 <= a <= MAX_ROW and 1 <= b <= MAX_ROW):
            return m["rows"]
        a2, b2 = shift(a, m["r1a"], dr, MAX_ROW), shift(b, m["r2a"], dr, MAX_ROW)
        if a2 is None or b2 is None:
            return "#REF!"
        return f"{m['r1a']}{a2}:{m['r2a']}{b2}"

    return _REF_RANGE.sub("#REF!", SCAN.sub(rewrite, text))
