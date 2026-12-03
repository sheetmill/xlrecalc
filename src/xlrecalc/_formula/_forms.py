"""The file-form printer with the engine's names and number text (ARCHITECTURE.md §5.2).

The grammar's printer (``_fileform.file_form``) takes both as inputs, so that it imports
nothing of the engine; this module passes the registry's function names and the engine's text of
a number.
"""

from __future__ import annotations

from xlrecalc._grammar._fileform import _bare, display_form
from xlrecalc._grammar._fileform import file_form as _file_form
from xlrecalc._grammar._prefixes import PREFIXES
from xlrecalc._numtext import number_to_text, text_to_number

__all__ = ["display_form", "file_form"]

_KNOWN: set[str] = set()


def _known() -> set[str]:
    """The function names written in upper case: those the package knows, by bare name."""
    if not _KNOWN:
        from xlrecalc._functions import REGISTRY  # the registry imports this package

        _KNOWN.update(PREFIXES)
        _KNOWN.update(_bare(name).upper() for name in REGISTRY)
    return _KNOWN


def _number(text: str) -> str:
    value = text_to_number(text)
    return text if value is None else number_to_text(value)


def file_form(text: str, dynamic: bool = False) -> str:
    """The text Excel writes into a file for a formula typed as ``text`` (with or without ``=``).

    ``dynamic`` prints it for a dynamic-array formula. See ``_fileform.file_form``.
    """
    return _file_form(text, dynamic, known=_known(), number=_number)
