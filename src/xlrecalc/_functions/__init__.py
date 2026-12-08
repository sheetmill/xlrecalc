"""The worksheet functions (ARCHITECTURE.md §8). Importing this package registers them all."""

import re
from collections import ChainMap
from collections.abc import Callable, Iterator, Mapping
from typing import Any

from xlrecalc._functions import (
    _bessel,
    _bonds,
    _complex,
    _continuous,
    _convert,
    _database,
    _datetime,
    _distributions,
    _dynamic,
    _engineering,
    _filterxml,
    _financial,
    _groupby,
    _lambda,
    _logical,
    _lookup,
    _makers,
    _math,
    _patterns,
    _pivotdata,
    _reference,
    _regression,
    _reshape,
    _statistical,
    _text,
)
from xlrecalc._functions._registry import REGISTRY, SPECS, Spec, function
from xlrecalc._grammar._prefixes import PREFIXES
from xlrecalc._values import ErrorValue

__all__ = [
    "BARE_NAMES", "REGISTRY", "SPECS", "BookCalls", "Spec", "function", "registry_for",
]  # fmt: skip

del (
    _bessel,
    _bonds,
    _complex,
    _continuous,
    _convert,
    _database,
    _datetime,
    _distributions,
    _dynamic,
    _engineering,
    _filterxml,
    _financial,
    _groupby,
    _lambda,
    _logical,
    _lookup,
    _makers,
    _math,
    _patterns,
    _pivotdata,
    _reference,
    _regression,
    _reshape,
    _statistical,
    _text,
)


def _unknown_name(ctx: Any, *args: Any) -> ErrorValue:
    """A call of a name the platform's Excel does not know: ``#NAME?``, whatever its arguments."""
    return ErrorValue.NAME


# The names each platform's Excel does not know, in the file forms captured (function_names,
# encodeurl, bonds_more, mac_gaps): they compile to #NAME?. Excel for Windows knows ENCODEURL and
# FILTERXML only with _xlfn. (FILTERXML is computed, capture filterxml_family). EUROCONVERT is
# #NAME? in either form on both: Excel for Windows computes it only with its Euro Currency Tools
# add-in loaded, and a file then holds the call as one to the add-in's workbook, [1]!EUROCONVERT.
_UNKNOWN: dict[str, tuple[str, ...]] = {
    "mac": (
        "ENCODEURL",
        "_XLFN.ENCODEURL",
        "FILTERXML",
        "_XLFN.FILTERXML",
        "EUROCONVERT",
        "_XLFN.EUROCONVERT",
    ),
    "windows": ("ENCODEURL", "FILTERXML", "EUROCONVERT", "_XLFN.EUROCONVERT"),
}
# The names Excel writes with a file prefix (_xlfn.XLOOKUP), found without it in a file another
# program wrote: Excel shows #NAME? for each on both platforms (capture bare_names). SORT and FILTER
# without theirs make Excel refuse the file (the formula is refused instead), and LET without its
# prefix was not captured. In a file Excel saved, such a name is a macro's or an add-in's function,
# which Excel computed: it is not one of these (registry_for(platform, bare=False)).
BARE_NAMES: frozenset[str] = frozenset(PREFIXES) - {"SORT", "FILTER", "LET"}
_REGISTRIES: dict[tuple[str, bool], Mapping[str, Callable[..., Any]]] = {}


def registry_for(platform: str, bare: bool = True) -> Mapping[str, Callable[..., Any]]:
    """The functions a formula compiles against: ``REGISTRY`` and the platform's unknown names.

    With ``bare``, the names of ``BARE_NAMES`` are among the unknown ones (``#NAME?``): a file
    another program wrote. Without, as in a file Excel saved, they are not in the registry at all.
    """
    found = _REGISTRIES.get((platform, bare))
    if found is None:
        names = (*_UNKNOWN[platform], *sorted(BARE_NAMES)) if bare else _UNKNOWN[platform]
        unknown = dict.fromkeys(names, _unknown_name)
        found = _REGISTRIES[platform, bare] = ChainMap(unknown, REGISTRY)  # REGISTRY as it grows
    return found


_BOOK_CALL = re.compile(r"\[\d+\]!(.+)")
ADDIN_FUNCTIONS = frozenset({"EUROCONVERT"})
"""Functions of Excel's own add-ins, computed when a file calls them in the add-in's workbook
(``[1]!EUROCONVERT``): the Euro Currency Tools add-in's (captures windows/euroconvert_typed)."""


class BookCalls(Mapping[str, Callable[..., Any]]):
    """A registry that also answers a call into another workbook (``[1]!NAME``).

    A file holds an add-in's call so: ``[n]!EUROCONVERT`` is the add-in's ``EUROCONVERT``, and
    ``[n]!NAME`` a custom function of that name (``Functions.custom``); any other is left to the
    base, which has none, so it is reported. The link's target is not read: the name decides.
    """

    def __init__(self, base: Mapping[str, Callable[..., Any]], custom: frozenset[str]) -> None:
        self.base, self.custom = base, custom

    def __getitem__(self, key: str) -> Callable[..., Any]:
        found = _BOOK_CALL.fullmatch(key)
        if found is not None:
            name = found[1].upper()
            if name in ADDIN_FUNCTIONS:
                return REGISTRY[name]
            if name in self.custom:
                return self.base[name]
        return self.base[key]

    def __iter__(self) -> Iterator[str]:
        return iter(self.base)

    def __len__(self) -> int:
        return len(self.base)
