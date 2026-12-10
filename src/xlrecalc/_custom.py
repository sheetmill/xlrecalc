"""Overrides of built-in functions and custom functions (``Functions``; ARCHITECTURE.md §8.5).

A ``Functions`` object belongs to the workbooks and formulas it is given to, never to the
process: each engine compiles against ``ChainMap(its layer, the platform's names, REGISTRY)``,
copied when the engine is made, so a later change to the object reaches no engine already made.

An override replaces one of Excel's functions. It is called where the built-in's own code would be,
after the registry's wrapper has checked the argument count, converted each argument by its kind
and applied one-value arguments element by element, with the arguments in public form:
``float``, ``str``, ``bool``, ``ErrorValue``, ``None`` for a blank, ``OMITTED`` for an argument not
given, rows of those for an array, a ``Reference`` (whose ``values()`` reads it) where the function
takes a reference, a callable for a function value. A function Excel has and the package does not
compute takes every argument that way, as given. Its result is converted back (an ``int`` is a
``float``, rows are an array, ``None`` a blank); a value of any other type is ``#VALUE!``. It may
return ``BUILTIN`` to have the call computed as without it, or raise ``UnsupportedError`` to decline
it: the cell is then reported and keeps its value, as for a function the package does not compute.

A custom function supplies a name the formula's text gives that is none of Excel's: a bare name (a
workbook's VBA function), ``_xll.NAME`` (an XLL add-in's), ``_xludf.NAME`` or ``[n]!NAME`` (an add-
in workbook's, through an external link); Excel's own names are refused, so one never shadows a
built-in. It receives every argument evaluated, a reference to one cell as its value and to a range
as rows of values (as VBA's ``Range.Value``), and is never applied element by element. It may raise
``UnsupportedError`` to decline a call too.
"""

from __future__ import annotations

import math
from collections import ChainMap
from collections.abc import Callable, Iterator, Mapping, Sequence
from contextlib import contextmanager
from dataclasses import dataclass
from typing import Any, Protocol

from xlrecalc._arrays import NotImplementedFormError, Padded, to_array
from xlrecalc._formula import MISSING
from xlrecalc._functions._excel_names import EXCEL_NAMES
from xlrecalc._grammar._prefixes import PREFIXES
from xlrecalc._values import BLANK, Areas, ErrorValue, Lambda, Ref

__all__ = ["BUILTIN", "OMITTED", "CompiledPattern", "Functions", "Match", "RegexEngine"]

VALUE, NAME, NUM = ErrorValue.VALUE, ErrorValue.NAME, ErrorValue.NUM


class _Marker:
    __slots__ = ("_name",)

    def __init__(self, name: str) -> None:
        self._name = name

    def __repr__(self) -> str:
        return f"xlrecalc.{self._name}"


OMITTED: Any = _Marker("OMITTED")
"""What a function of the caller's receives for an argument left empty (``MYFUNC(1,,2)``'s second).

An override receives it where Excel's function tells an empty argument from a value
(``FIXED(2.5,)``); where Excel reads one as 0, the override receives 0 (``ROUND(2.5,)``). An
argument left off the end (``FIXED(2.5)``) is not passed at all: give the function's parameter a
default."""

BUILTIN: Any = _Marker("BUILTIN")
"""Returned by an override: compute this call as the package does without the override."""


class Match(Protocol):
    """A match, as ``re.Match`` gives one: its span and its groups' text."""

    def start(self) -> int: ...

    def end(self) -> int: ...

    def group(self, index: int | str, /) -> str | None:
        """Group ``index`` (0 the whole match, or a name), ``None`` when it took no part."""


class CompiledPattern(Protocol):
    """A compiled pattern, as ``re.Pattern`` is one."""

    @property
    def groups(self) -> int:
        """The number of capturing groups."""

    @property
    def groupindex(self) -> Mapping[str, int]:
        """The named groups' numbers."""

    def search(self, text: str, pos: int = 0, /) -> Match | None:
        """The first match at or after ``pos``."""

    def finditer(self, text: str, /) -> Iterator[Match]:
        """Every match, left to right, as PCRE2 finds them (an empty match included)."""


class RegexEngine(Protocol):
    """The engine compiling the regular-expression functions' patterns (``Functions(regex=)``).

    It serves ``REGEXTEST``, ``REGEXEXTRACT``, ``REGEXREPLACE`` and the lookups' match mode 3;
    Excel's patterns are PCRE2's. ``compile`` raises ``ValueError`` for a pattern the engine
    finds invalid (``#VALUE!``, as in Excel) and ``UnsupportedError`` for one it cannot run (the
    cell is reported); a search may raise either too (past a match limit, Excel gives
    ``#VALUE!``). The package's own engine, used without one, is Python's ``re`` after a
    translation of PCRE2's syntax, with an estimate of Excel's match limit (ARCHITECTURE.md
    §8.2).
    """

    def compile(self, pattern: str, *, case_sensitive: bool) -> CompiledPattern: ...


# Compiled specially (§5.4), so no override can replace them.
_NOT_OVERRIDABLE = frozenset(
    {"IF", "IFERROR", "IFNA", "IFS", "SWITCH", "CHOOSE", "LET", "LAMBDA", "ISOMITTED"}
)
# The functions that need something outside the workbook: computed only through an override.
PROVIDERS = frozenset(
    {
        "WEBSERVICE", "TRANSLATE", "STOCKHISTORY", "RTD", "IMAGE", "CALL", "REGISTER.ID",
        "CUBEVALUE", "CUBEMEMBER", "CUBESET", "CUBESETCOUNT", "CUBERANKEDMEMBER",
        "CUBEMEMBERPROPERTY", "CUBEKPIMEMBER",
    }
)  # fmt: skip


@dataclass(frozen=True, slots=True)
class _Entry:
    fn: Callable[..., Any]
    volatile: bool | None


def _file_name(name: str) -> str:
    """A function's name as the registry holds it: upper case, with its file prefix."""
    upper = name.upper()
    return (PREFIXES.get(upper, "") + upper).upper()


class Functions:
    """Overrides of Excel's functions and custom functions, for the workbooks and formulas given it.

    ``functions=`` on ``load``, ``Loader``, ``recalculate``, ``evaluate``, ``Formula.parse`` and
    ``ConditionalFormula``'s constructors takes one; each takes a copy, so registering later changes
    nothing already loaded or parsed: they belong to a workbook or a formula, never to the process,
    as functions made with ``sqlite3``'s ``create_function`` belong to a connection.

    **What a function receives.** Numbers as ``float``, texts as ``str``, logicals as ``bool``,
    errors as :class:`ErrorValue`, a blank as ``None``, an argument left empty as
    :data:`OMITTED`, an array as a tuple of rows. A custom function (:meth:`custom`) receives a
    reference to one cell as the cell's value and one to a range as rows of values, and is
    called once a call. An override (:meth:`override`) receives what Excel's own function
    works on: arguments already converted (``"2"`` as 2.0 where Excel takes a number), a
    :class:`Reference`, read with :meth:`Reference.values`, where the function takes a
    reference, a callable where it takes a ``LAMBDA``; given an array for a one-value argument
    it is called for each element, and an error among such arguments is the result without a
    call. An override of a function xlrecalc does not compute (``WEBSERVICE``) receives every
    argument as the formula gives it.

    **What it returns.** A number, ``str``, ``bool``, :class:`ErrorValue`, ``None`` for a blank,
    or rows of those (equally long sequences) for an array; anything else is ``#VALUE!``. An
    override may return :data:`BUILTIN` to have the call computed as without it. Either may raise
    :class:`UnsupportedError` to decline a call: the cell keeps the value the file holds and the
    report names it, as for a function xlrecalc does not compute; ``evaluate`` raises it. Any
    other exception is the cell's ``#VALUE!`` in a workbook and an entry of
    ``Report.exceptions``; ``evaluate`` raises it too.

    Args:
        regex: The regular-expression engine (a ``RegexEngine``) of ``REGEXTEST``,
            ``REGEXEXTRACT``, ``REGEXREPLACE`` and the lookups' match mode 3, unless one of them is
            overridden; by default the package's own translation to Python's ``re``.
    """

    def __init__(self, *, regex: Any = None) -> None:
        self.regex = regex
        self._overrides: dict[str, _Entry] = {}
        self._custom: dict[str, _Entry] = {}

    def override(
        self, name: str, fn: Callable[..., Any], *, volatile: bool | None = None
    ) -> Functions:
        """Replace one of Excel's functions, by the name the formula bar shows (``"STDEV.S"``).

        Args:
            name: The function's name, in any case, without a file prefix.
            fn: Called with the arguments as the class's description says; returns a value,
                rows of values, or ``BUILTIN``, or raises ``UnsupportedError`` to decline.
            volatile: Whether cells calling it are evaluated at every recalculation; ``None``
                keeps the built-in's (``RAND`` volatile, ``WEBSERVICE`` not). It changes no
                opening rule: ``recalc_on_load`` still decides what loading evaluates.

        Returns:
            This object, so registrations chain.

        Raises:
            ValueError: ``name`` is not one of Excel's functions, or is one compiled specially
                (``IF``, ``IFERROR``, ``IFNA``, ``IFS``, ``SWITCH``, ``CHOOSE``, ``LET``,
                ``LAMBDA``, ``ISOMITTED``).
        """
        upper = name.upper()
        if upper not in EXCEL_NAMES:
            raise ValueError(f"not one of Excel's functions: {name!r}")
        if upper in _NOT_OVERRIDABLE:
            raise ValueError(f"{upper} is compiled specially: it cannot be overridden")
        if not callable(fn):
            raise ValueError(f"not callable: {fn!r}")
        self._overrides[_file_name(upper)] = _Entry(fn, volatile)
        return self

    def custom(self, name: str, fn: Callable[..., Any], *, volatile: bool = False) -> Functions:
        """Supply a function the formula's text names that is none of Excel's.

        It serves the bare name, ``_xll.NAME``, ``_xludf.NAME`` and ``[n]!NAME`` (a call into an
        add-in's workbook, through the file's external link ``n``). A workbook's own ``LAMBDA``
        name of the same name wins over it, as in Excel.

        Args:
            name: The name, as the formula bar shows it, in any case.
            fn: Called with every argument evaluated (a range as rows of values, ``OMITTED`` for
                one left empty); returns a value or rows of values, or raises
                ``UnsupportedError`` to decline the call.
            volatile: Whether cells calling it are evaluated at every recalculation.

        Returns:
            This object, so registrations chain.

        Raises:
            ValueError: ``name`` is one of Excel's functions (override it instead), or not a name.
        """
        upper = name.upper()
        for prefix in ("_XLL.", "_XLUDF."):
            upper = upper.removeprefix(prefix)
        if not upper or not (upper[0].isalpha() or upper[0] in "_\\") or "(" in upper:
            raise ValueError(f"not a function name: {name!r}")
        if upper in EXCEL_NAMES or upper in PREFIXES:
            raise ValueError(f"{upper} is one of Excel's functions: override it instead")
        if not callable(fn):
            raise ValueError(f"not callable: {fn!r}")
        self._custom[upper] = _Entry(fn, volatile)
        return self

    def copy(self) -> Functions:
        """A copy, which later registrations on this object do not change."""
        other = Functions(regex=self.regex)
        other._overrides = dict(self._overrides)
        other._custom = dict(self._custom)
        return other

    @property
    def custom_names(self) -> frozenset[str]:
        """The custom functions' names, upper case."""
        return frozenset(self._custom)

    @property
    def overridden(self) -> frozenset[str]:
        """The overridden functions' names as the registry holds them (``_XLFN.STDEV.S``)."""
        return frozenset(self._overrides)

    def volatility(self) -> tuple[frozenset[str], frozenset[str]]:
        """(registry names made volatile, registry names made not volatile)."""
        from xlrecalc._functions import SPECS

        on, off = set(), set()
        for key, entry in self._overrides.items():
            if entry.volatile is None:
                continue
            spec = SPECS.get(key)
            was = spec.volatile if spec is not None else False
            if entry.volatile and not was:
                on.add(key)
            elif was and not entry.volatile:
                off.add(key)
        for key, entry in self._custom.items():
            if entry.volatile:
                on |= {key, "_XLL." + key, "_XLUDF." + key}
        return frozenset(on), frozenset(off)

    def layer(self, base: Mapping[str, Callable[..., Any]]) -> Mapping[str, Callable[..., Any]]:
        """The registry an engine compiles against: these functions over ``base``."""
        top: dict[str, Callable[..., Any]] = {}
        for key, entry in self._overrides.items():
            top[key] = _override(key, entry.fn, base.get(key))
        for key, entry in self._custom.items():
            call = _custom(key, entry.fn)
            for form in (key, "_XLL." + key, "_XLUDF." + key):
                top.setdefault(form, call)
        return ChainMap(top, base)  # type: ignore[arg-type]


# Between internal and public values ------------------------------------------------------------


def to_public(value: Any, ctx: Any, *, references: bool = True) -> Any:
    """An argument as an override or a custom function receives it."""
    if value is MISSING:
        return OMITTED
    if value is BLANK or value is None:
        return None
    if isinstance(value, Ref):
        if not references:  # a custom function: one cell as its value, a range as rows
            rows = _rows(to_array(value))
            return rows[0][0] if value.is_cell() else rows
        return _reference(value, ctx)
    if isinstance(value, Areas):
        if not references:
            raise NotImplementedFormError("a reference of several areas given to a custom function")
        return tuple(_reference(r, ctx) for r in value.refs)
    if type(value) is Padded:
        value = value.dense(getattr(ctx, "max_array_cells", None))
    if type(value) is tuple:
        return _rows(value)
    if type(value) is Lambda:
        return lambda *args: _call_value(value, args, ctx)
    return value


def _call_value(fn: Lambda, args: tuple[Any, ...], ctx: Any) -> Any:
    """A function value called by the caller's function: public arguments in, a public value out."""
    given = tuple(MISSING if a is OMITTED else from_public(a) for a in args)
    return to_public(ctx.ops.helper_call(fn, given), ctx, references=False)


def _rows(array: Any) -> tuple[tuple[Any, ...], ...]:
    return tuple(tuple(None if v is BLANK else v for v in row) for row in array)


def _reference(ref: Ref, ctx: Any) -> Any:
    from xlrecalc._evaluate import OWN_SHEET, Reference

    sheets = getattr(ctx, "sheets", None)
    name = sheets[ref.sheet].name if sheets is not None and ref.sheet is not None else None
    if name == OWN_SHEET:  # ``evaluate`` without ``sheet=``: the formula's own, unnamed
        name = None
    return Reference(
        name, ref.r1 + 1, ref.c1 + 1, ref.r2 + 1, ref.c2 + 1, _read=lambda: _rows(to_array(ref))
    )


def from_public(value: Any) -> Any:
    """A function's result as the engine holds it: ``#VALUE!`` for a type no cell holds."""
    if value is None:
        return BLANK
    if isinstance(value, bool | str | ErrorValue):
        return value
    if isinstance(value, int | float):
        x = float(value)
        return x if math.isfinite(x) else NUM
    if (
        isinstance(value, Sequence)
        and value
        and all(isinstance(row, Sequence) and not isinstance(row, str) for row in value)
    ):
        width = len(value[0])
        if width == 0 or any(len(row) != width for row in value):
            return VALUE
        out = []
        for row in value:
            line = []
            for v in row:
                x = from_public(v)
                if type(x) is tuple:
                    return VALUE
                line.append(x)
            out.append(tuple(line))
        return tuple(out)
    return VALUE


# The registry entries ---------------------------------------------------------------------------


def _label(key: str) -> str:
    for prefix in ("_XLFN._XLWS.", "_XLFN."):
        key = key.removeprefix(prefix)
    return key


@contextmanager
def _declining(label: str) -> Iterator[None]:
    """A caller's function that raises ``UnsupportedError`` declines the call, under ``label``."""
    from xlrecalc._evaluate import UnsupportedError

    try:
        yield
    except UnsupportedError as exc:
        raise NotImplementedFormError(label) from exc


def _override(key: str, fn: Callable[..., Any], builtin: Any) -> Callable[..., Any]:
    """A registry entry calling ``fn`` where the built-in's core would be called."""
    label = _label(key)
    core = getattr(builtin, "core", None)
    rewrap = getattr(builtin, "rewrap", None)
    unknown = builtin is not None and core is None  # the platform's #NAME? (ENCODEURL on the Mac)

    def fallback(ctx: Any, args: tuple[Any, ...]) -> Any:
        if unknown:
            return NAME
        if core is None:
            raise NotImplementedFormError(label)
        return core(ctx, *args)

    def body(ctx: Any, *args: Any) -> Any:
        with _declining(f"{label} declined by its override"):
            result = fn(*(to_public(a, ctx) for a in args))
        if result is BUILTIN:
            return fallback(ctx, args)
        return from_public(result)

    if rewrap is not None and core is not None:
        return rewrap(body)  # type: ignore[no-any-return]
    return _plain(body)


def _custom(key: str, fn: Callable[..., Any]) -> Callable[..., Any]:
    def body(ctx: Any, *args: Any) -> Any:
        given = [to_public(a, ctx, references=False) for a in args]
        with _declining(f"{_label(key)} declined by its custom function"):
            return from_public(fn(*given))

    return _plain(body)


def _plain(body: Callable[..., Any]) -> Callable[..., Any]:
    """A registry entry taking every argument as given (``raw``), any number of them."""

    def call(ctx: Any, *args: Any) -> Any:
        return body(ctx, *args)

    call.kinds = ("raw",)  # type: ignore[attr-defined]
    call.cycle = 1  # type: ignore[attr-defined]
    call.min_args, call.max_args = 0, None  # type: ignore[attr-defined]
    call.padded = call.elementwise = call.legacy_single = False  # type: ignore[attr-defined]
    return call
