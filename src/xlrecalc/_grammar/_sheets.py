"""A sheet name as a reference writes it."""

from __future__ import annotations

import re

# A sheet name needs no quotes when it is a word (letters, digits and underscores, not starting
# with a digit) that cannot be read as a cell reference. Excel quotes some names this leaves
# out (it keeps 'v1.2'!E5 quoted: capture formula_bar), and quoting a name that needs none is
# harmless, so a name with any other character is quoted.
_PLAIN = re.compile(r"[^\W\d]\w*")
_A1_LIKE = re.compile(r"[A-Za-z]{1,3}\d+")
_R1C1_LIKE = re.compile(r"[Rr]\d*([Cc]\d*)?|[Cc]\d*")


def sheet_prefix(sheet: str) -> str:
    """A sheet name as a reference writes it, quoted when needed: ``'Sheet 1'!``."""
    if (
        _PLAIN.fullmatch(sheet)
        and not _A1_LIKE.fullmatch(sheet)
        and not _R1C1_LIKE.fullmatch(sheet)
    ):
        return sheet + "!"
    return "'" + sheet.replace("'", "''") + "'!"
