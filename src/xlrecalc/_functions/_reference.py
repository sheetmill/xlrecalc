"""References made during evaluation: OFFSET, INDIRECT, CELL (ARCHITECTURE.md §6.3).

All three are volatile, as in Excel: evaluated again after any change. ``OFFSET`` and
``INDIRECT`` return references the engine checks as they are read (``Engine.dynamic_ref``), so a
formula reading a cell not evaluated yet waits for it, and one reading itself is circular.
Behavior from capture ``dynrefs``.
"""

from __future__ import annotations

import math
import posixpath
import re
from collections.abc import Callable
from typing import Any

from xlrecalc._arrays import NotImplementedFormError, check_area
from xlrecalc._cellinfo import format_info, prefix
from xlrecalc._coerce import Context, to_number, to_text
from xlrecalc._formula import MISSING, FormulaSyntaxError, Kind, TokenizeError, parse, tokenize
from xlrecalc._formula._at import Workbook, at_edits
from xlrecalc._formula._codegen import CELL_FORMATTING, sheet_text
from xlrecalc._formula._tables import display as table_display
from xlrecalc._formula._template import cell_axes, line_axes
from xlrecalc._functions._registry import function
from xlrecalc._grammar._fileform import display_form, regional_form
from xlrecalc._grammar._sheets import sheet_prefix
from xlrecalc._numtext import literal_number, wide_text
from xlrecalc._report import column_letters
from xlrecalc._store import MAX_COL, MAX_ROW
from xlrecalc._values import BLANK, ErrorValue, Ref

REF, VALUE = ErrorValue.REF, ErrorValue.VALUE
L = "lookup and reference"
VALUE = ErrorValue.VALUE
INFO = "information"
_FORMULATEXT = (
    "a legacy formula whose @ the captures do not decide (a shape its arguments leave open, a "
    "name scoped to a sheet, a LET name taken as a value, a branch of IFS or SWITCH, a table's "
    "column of one data row) is reported"
)


def _size(arg: Any, default: int, ctx: Context) -> int | ErrorValue:
    if arg is MISSING or arg is None:
        return default
    n = to_number(arg, ctx)
    return n if isinstance(n, ErrorValue) else math.trunc(n)


def _span(start: int, size: int) -> tuple[int, int]:
    """A size from a start: a negative size extends up or left (``OFFSET(Z5,0,0,-2)`` is Z4:Z5)."""
    return (start, start + size - 1) if size > 0 else (start + size + 1, start)


@function(
    "OFFSET",
    "raw",
    "number",
    "number",
    "raw",
    "raw",
    min_args=3,
    volatile=True,
    reference=True,
    category=L,
)
def OFFSET(
    ctx: Any, ref: Any, rows: float, cols: float, height: Any = MISSING, width: Any = MISSING
) -> Any:
    """The reference ``rows`` down and ``cols`` right of ``ref``, ``height`` by ``width``.

    The offsets are truncated; an omitted size is the reference's; a size of 0, or a result off
    the sheet, is ``#REF!``.
    """
    if isinstance(ref, ErrorValue):
        return ref
    if not isinstance(ref, Ref):
        return VALUE
    h = _size(height, ref.rows, ctx)
    if isinstance(h, ErrorValue):
        return h
    w = _size(width, ref.columns, ctx)
    if isinstance(w, ErrorValue):
        return w
    if h == 0 or w == 0:
        return REF
    r1, r2 = _span(ref.r1 + math.trunc(rows), h)
    c1, c2 = _span(ref.c1 + math.trunc(cols), w)
    if r1 < 0 or c1 < 0 or r2 > MAX_ROW or c2 > MAX_COL:
        return REF
    return ctx.dynamic_ref(ref.sheet, r1, c1, r2, c2)


_R1C1_PART = r"R(\[-?\d+\]|\d+)?C(\[-?\d+\]|\d+)?"
_R1C1 = re.compile(rf"(?:('(?:[^']|'')+'|[^'!\[\]]+)!)?{_R1C1_PART}(?::{_R1C1_PART})?", re.I)


def _r1c1_axis(part: str | None, base: int) -> int:
    if not part:
        return base
    if part.startswith("["):
        return base + int(part[1:-1])
    return int(part) - 1


_DIGIT_SHEET = re.compile(r"([0-9][^\s'!\[\]:*?/\\]*)!(.+)")
"""A sheet's name beginning with a digit, unquoted, which INDIRECT's text takes (a formula does
not); one holding a space is not taken (capture ``lookup_kinds``)."""


def _parse(text: str, a1: bool, row: int, col: int) -> tuple[str | None, tuple[int, ...]] | str:
    """A reference's text as (sheet name or None, (r1, c1, r2, c2)), or a name to look up."""
    if not a1:
        m = _R1C1.fullmatch(text)
        if m is None:
            return ""
        sheet = m[1]
        if sheet is not None and sheet.startswith("'"):
            sheet = sheet[1:-1].replace("''", "'")
        r1, c1 = _r1c1_axis(m[2], row), _r1c1_axis(m[3], col)
        r2, c2 = (_r1c1_axis(m[4], row), _r1c1_axis(m[5], col)) if m[0].count(":") else (r1, c1)
        return sheet, (r1, c1, r2, c2)
    sheet = None
    digit = _DIGIT_SHEET.fullmatch(text)  # 1月!A1: taken unquoted (capture lookup_kinds)
    if digit is not None:
        sheet, text = digit[1], digit[2]
    try:
        tokens = [t for t in tokenize(text) if t.kind is not Kind.END]
    except TokenizeError:
        return ""
    if tokens and tokens[0].kind is Kind.PREFIX and sheet is None:
        if tokens[0].text[:-1].upper() in ("TRUE", "FALSE"):  # TRUE!A1 is #REF! unquoted
            return ""
        if "[" in tokens[0].text or ":" in tokens[0].text[:-1].strip("'"):
            return ""  # another workbook, or several sheets
        sheet = sheet_text(tokens[0])
        tokens = tokens[1:]
    kinds = [t.kind for t in tokens]
    if kinds == [Kind.CELL]:
        r, c = cell_axes(tokens[0].text, 0, 0)
        return sheet, (r.value, c.value, r.value, c.value)
    if kinds == [Kind.CELL, Kind.OPERATOR, Kind.CELL] and tokens[1].text == ":":
        top, left = cell_axes(tokens[0].text, 0, 0)
        bottom, right = cell_axes(tokens[2].text, 0, 0)
        return sheet, (top.value, left.value, bottom.value, right.value)
    if kinds in ([Kind.COLUMNS], [Kind.ROWS]):
        first, second = line_axes(tokens[0], 0, 0)
        if kinds == [Kind.COLUMNS]:
            return sheet, (0, first.value, MAX_ROW, second.value)
        return sheet, (first.value, 0, second.value, MAX_COL)
    if kinds == [Kind.NAME] and sheet is None:
        return tokens[0].text
    return ""


@function(
    "INDIRECT",
    "text",
    "logical",
    min_args=1,
    volatile=True,
    reference=True,
    category=L,
    makes_array=True,
)
def INDIRECT(ctx: Any, text: str, a1: bool = True) -> Any:
    """The reference a text names.

    A1 (``"Sheet2!A1"``), R1C1 with ``a1`` false, a name, or a structured reference to a table
    (``"Sales[Amount]"``). A leading space, another workbook, or text that is no reference gives
    ``#REF!``.
    """
    if not text or text[0].isspace():
        return REF
    if a1 and "[" in text:  # a structured reference, as a formula would read it
        return ctx.structured_text(text.rstrip(" "))
    parsed = _parse(text.rstrip(" "), a1, ctx.row, ctx.col)
    if isinstance(parsed, str):
        if not parsed:
            return REF
        definition = ctx.name_text(parsed)  # a name defined as a reference: "S!$Z$2"
        if definition is None:
            return REF
        parsed = _parse(definition.lstrip("="), True, 0, 0)
        if isinstance(parsed, str):
            return REF
    sheet_name, (r1, c1, r2, c2) = parsed
    sheet = ctx.sheet if sheet_name is None else ctx.sheet_index(sheet_name)
    if sheet is None:
        return REF
    r1, r2 = min(r1, r2), max(r1, r2)
    c1, c2 = min(c1, c2), max(c1, c2)
    if r1 < 0 or c1 < 0 or r2 > MAX_ROW or c2 > MAX_COL:
        return REF
    return ctx.dynamic_ref(sheet, r1, c1, r2, c2)


def _book_prefix(ctx: Any, sheet: int) -> str:
    """A sheet as ``CELL`` names it: ``[book.xlsx]Sheet2!``, quoted when the sheet needs it."""
    name = ctx.sheets[sheet].name
    if ctx.path is None:
        return sheet_prefix(name)
    book = f"[{posixpath.basename(ctx.path)}]{name}"
    # After the book name only characters call for quotes: [b.xlsx]S1 (capture cell_noref),
    # '[b.xlsx]My Sheet' (capture dynrefs).
    if re.search(r"[^\w.]", name):
        return "'" + book.replace("'", "''") + "'!"
    return book + "!"


@function(
    "CELL",
    "text",
    "raw",
    min_args=1,
    volatile=True,
    status="partial",
    note="the formatting kinds where the captures do not decide (a format with a locale tag, "
    "a formula's prefix, a width under a Normal font xlformat does not measure) are reported",
    category=INFO,
)
def CELL(ctx: Any, info: str, ref: Any = MISSING) -> Any:
    """Information about a reference's top-left cell.

    The kinds ``row``, ``col``, ``address``, ``contents``, ``type`` and ``filename``; without
    a reference, the active cell of the sheet the workbook opens on, from any sheet, as Excel
    takes it when it recalculates a file it opens (capture ``cell_noref``). The kinds that
    read the cell's formatting (``format``, ``width``, ``prefix``, ``protect``, ``color``,
    ``parentheses``) read the file's styles (capture ``cell_format``, ``_cellinfo``); an unknown
    kind is ``#VALUE!``.
    """
    kind = info.lower()
    if ref is MISSING or ref is None:  # the active sheet's active cell (capture cell_noref)
        sheet, row, col = ctx.active
        ctx.need(sheet)  # read by no name: a lazy load's sheet is loaded here
        ref = Ref(ctx.cells, sheet, row, col, row, col)
    if isinstance(ref, ErrorValue):
        return ref
    if not isinstance(ref, Ref):
        return VALUE
    if kind == "row":
        return float(ref.r1 + 1)
    if kind == "col":
        return float(ref.c1 + 1)
    if kind == "address":
        address = f"${column_letters(ref.c1 + 1)}${ref.r1 + 1}"
        return address if ref.sheet == ctx.sheet else _book_prefix(ctx, ref.sheet) + address
    if kind in ("contents", "type"):
        v = ref.value(0, 0)
        if kind == "contents":
            return 0.0 if v is BLANK else v
        return "b" if v is BLANK else "l" if isinstance(v, str) else "v"
    if kind == "filename":
        if ctx.path is None:
            return ""
        folder, book = posixpath.split(ctx.path)
        return f"{folder}/[{book}]{ctx.sheets[ref.sheet].name}"
    if kind in CELL_FORMATTING:
        return _formatting(ctx, kind, ref)
    return VALUE


# INFO's answers that come from the platform (capture info_types): the Excel each preset is, on
# the machine the capture ran on. INFO is volatile: Excel marks every INFO cell ca="1".
INFO_PRESETS: dict[str, dict[str, str]] = {
    "mac": {
        "system": "mac",
        "release": "16.115",
        "osversion": "Macintosh (ARM) Version 26.6.2 (Build 25G83)",
    },
    "windows": {"system": "pcdos", "release": "16.0", "osversion": "Windows (64-bit ARM) NT 10.00"},
}
_CALC_MODES = {"auto": "Automatic"}


@function("INFO", "text", category=INFO, volatile=True)
def INFO_(ctx: Any, type_text: str) -> Any:
    """About the environment (capture ``info_types``), by a type text in any case.

    ``system``, ``release`` and ``osversion`` are the platform's (``INFO_PRESETS``: the Excel the
    preset is, not the machine running this package); ``recalc`` the workbook's calculation mode,
    ``origin`` the top-left cell its active sheet's view shows (``$A:`` and the cell, as Excel
    writes it for Lotus 1-2-3) and ``numfile`` its worksheets, as when it is the only workbook
    open; ``memavail``, ``memused`` and ``totmem`` are ``#N/A``, as Excel no longer computes them.
    ``directory`` (the machine's current folder), a calculation mode other than automatic, a view
    with frozen or split panes, and a formula outside a workbook are reported: ``Functions`` can
    override ``INFO`` and return ``BUILTIN`` for the rest. Any other text is ``#VALUE!``.
    """
    kind = type_text.lower()
    if kind in ("memavail", "memused", "totmem"):
        return ErrorValue.NA
    preset = INFO_PRESETS.get(getattr(ctx, "platform", "windows"), INFO_PRESETS["windows"])
    if kind in preset:
        return preset[kind]
    if kind == "directory":
        raise NotImplementedFormError('INFO("directory"): the machine\'s current folder')
    if kind not in ("recalc", "origin", "numfile"):
        return VALUE
    state = getattr(ctx, "info_state", None)
    if state is None:
        raise NotImplementedFormError(f'INFO("{kind}") outside a workbook')
    mode, origin, worksheets = state
    if kind == "numfile":
        return float(len(ctx.sheets) if worksheets is None else worksheets)
    if kind == "recalc":
        if mode not in _CALC_MODES:
            raise NotImplementedFormError(f'INFO("recalc") in calculation mode {mode}')
        return _CALC_MODES[mode]
    if origin is None:
        raise NotImplementedFormError('INFO("origin") with frozen or split panes')
    return origin


def _formatting(ctx: Any, kind: str, ref: Ref) -> Any:
    """``CELL``'s kinds that read the formatting of the reference's top-left cell.

    Where the file's styles are not at hand (a workbook made through the API, a file closed
    before they were read) or the capture does not decide the case, the cell is reported.
    """
    label = f'CELL("{kind}")'
    style = ctx.style_of(ref.sheet, ref.r1, ref.c1)
    styles = ctx.cell_styles
    if style is None or styles is None:
        return ctx.unsupported(label)
    if kind in ("format", "color", "parentheses"):
        info = format_info(
            styles.number_format(style), styles.builtin_currency(style), ctx.region.currency
        )
        if info is None:
            return ctx.unsupported(label)
        code, color, parenthesis = info
        if kind == "format":
            return code
        return float(color if kind == "color" else parenthesis)
    if kind == "protect":
        return 1.0 if styles.locked(style) else 0.0
    if kind == "prefix":
        v = ref.value(0, 0)
        if ctx.formula_text(ref.sheet, ref.r1, ref.c1) is not None or isinstance(
            v, bool | ErrorValue
        ):  # a formula's text, a logical, an error: not captured
            return ctx.unsupported(label)
        return prefix(styles.horizontal(style)) if isinstance(v, str) else ""
    widths = ctx.sheets[ref.sheet].widths  # "width": {characters, the default width}
    font = styles.normal_font
    width = widths.width(ref.c1, font, styles.platform) if widths and font is not None else None
    if width is None:
        return ctx.unsupported(label)
    return ((width[0], width[1]),)


@function("TRANSPOSE", "matrix", category=L, makes_array=True)
def TRANSPOSE(ctx: Any, a: Any) -> Any:
    """Rows as columns. A range in a legacy formula is intersected first, as in Excel."""
    if not isinstance(a, tuple):
        return a
    return tuple(zip(*a, strict=True))


_ADDRESS_PLAIN = re.compile(r"(?:[^\W\d]|\[)[\w.\[\]]*")
_CELL_LIKE = re.compile(r"(?i)[A-Z]{1,3}\d+|R\d*C\d*|R|C|TRUE|FALSE")


def _address_sheet(name: str) -> str:
    """A sheet as ADDRESS names it: quoted unless plain (``[b]x`` and ``Résumé`` are plain)."""
    if name == "" or (_ADDRESS_PLAIN.fullmatch(name) and not _CELL_LIKE.fullmatch(name)):
        return name + "!"
    return "'" + name.replace("'", "''") + "'!"


@function("ADDRESS", "number", "number", "number", "logical", "text", min_args=2, category=L)
def ADDRESS(
    ctx: Any, row: float, col: float, kind: float = 1.0, a1: bool = True, sheet: Any = MISSING
) -> Any:
    """A cell's address as text: absolute or relative parts, A1 or R1C1 style, a sheet."""
    r, c, k = math.trunc(row), math.trunc(col), math.trunc(kind)
    if not 1 <= k <= 4:
        return VALUE
    abs_row, abs_col = k in (1, 2), k in (1, 3)
    if a1 or abs_row:
        if not 1 <= r <= MAX_ROW + 1:
            return VALUE
    elif not 0 <= r <= MAX_ROW:  # a relative R1C1 row is an offset: 0 is "R"
        return VALUE
    if a1 or abs_col:
        if not 1 <= c <= MAX_COL + 1:
            return VALUE
    elif not 0 <= c <= MAX_COL:
        return VALUE
    if a1:
        text = ("$" if abs_col else "") + column_letters(c) + ("$" if abs_row else "") + str(r)
    else:
        text = (f"R{r}" if abs_row else (f"R[{r}]" if r else "R")) + (
            f"C{c}" if abs_col else (f"C[{c}]" if c else "C")
        )
    if sheet is MISSING:
        return text
    return _address_sheet(sheet) + text


def _each_cell(ref: Any, ctx: Any, read: Callable[[int, int, int], Any]) -> Any:
    """``read`` of each cell of a reference, as an array (capture ``array_refs``)."""
    if not isinstance(ref, Ref):
        return ref if isinstance(ref, ErrorValue) else VALUE
    if ref.is_cell():
        return read(ref.sheet, ref.r1, ref.c1)
    check_area(ref.rows, ref.columns, getattr(ctx, "max_array_cells", None))
    return tuple(
        tuple(read(ref.sheet, r, c) for c in range(ref.c1, ref.c2 + 1))
        for r in range(ref.r1, ref.r2 + 1)
    )


def _formula_shown(ctx: Any, sheet: int, row: int, col: int) -> Any:
    text = ctx.formula_text(sheet, row, col)
    if text is None:
        return ErrorValue.NA
    template = ctx.templates[ctx.sheets[sheet].templates.at(row, col)]
    if template.array_mode or "_XLFN.SINGLE" in template.calls:  # its own marks, if any
        return _in_region(ctx, display_form(_tables_shown(ctx, text, sheet, row, col)))

    def names(name: str) -> Any:
        definition = ctx._name_text(name, sheet)
        try:
            return None if definition is None else parse(definition).root
        except (TokenizeError, FormulaSyntaxError):
            return None

    try:
        edits = at_edits(parse(text).root, Workbook(names, ctx.tables))
    except (TokenizeError, FormulaSyntaxError):
        edits = None
    if edits is None:
        return ctx.unsupported("FORMULATEXT of a legacy formula Excel may show with @")
    for start, end, new in reversed(edits):
        text = text[:start] + new + text[end:]
    return _in_region(ctx, display_form(_tables_shown(ctx, text, sheet, row, col)))


def _in_region(ctx: Any, shown: str) -> str:
    """The formula bar's text, with its ``=`` and the region's separators."""
    r = ctx.region
    return "=" + regional_form(
        shown,
        lambda n: r.written(wide_text(literal_number(n))),
        r.list_separator,
        r.column_separator,
    )


def _tables_shown(ctx: Any, text: str, sheet: int, row: int, col: int) -> str:
    """Structured references as the formula bar shows them (``T[@A]``, ``T``)."""
    if ctx.tables and "[" in text:
        return table_display(text, ctx.table_at(sheet, row, col))
    return text


def _isformula_array(ctx: Any, ref: Any) -> Any:
    return _each_cell(ref, ctx, lambda s, r, c: ctx.formula_text(s, r, c) is not None)


def _formulatext_array(ctx: Any, ref: Any) -> Any:
    return _each_cell(ref, ctx, lambda s, r, c: _formula_shown(ctx, s, r, c))


@function("_xlfn.ISFORMULA", "raw", errors=True, category=INFO, in_array=_isformula_array)
def ISFORMULA(ctx: Any, ref: Any) -> Any:
    """Whether a reference's top-left cell holds a formula."""
    if not isinstance(ref, Ref):
        return ref if isinstance(ref, ErrorValue) else VALUE
    return ctx.formula_text(ref.sheet, ref.r1, ref.c1) is not None


@function(
    "_xlfn.FORMULATEXT",
    "raw",
    errors=True,
    category=INFO,
    status="partial",
    note=_FORMULATEXT,
    in_array=_formulatext_array,
)
def FORMULATEXT(ctx: Any, ref: Any) -> Any:
    """A reference's top-left cell's formula as the formula bar shows it; ``#N/A`` without one."""
    if not isinstance(ref, Ref):
        return ref if isinstance(ref, ErrorValue) else VALUE
    return _formula_shown(ctx, ref.sheet, ref.r1, ref.c1)


@function("_xlfn.SHEET", "raw", min_args=0, errors=True, category=INFO)
def SHEET(ctx: Any, v: Any = MISSING) -> Any:
    """The number of a reference's sheet, or of a sheet named by a text."""
    if v is MISSING:
        return float(ctx.sheet + 1)
    if isinstance(v, Ref):
        return float(v.sheet + 1)
    if isinstance(v, ErrorValue):
        return v
    if isinstance(v, str):
        for i, sheet in enumerate(ctx.sheets):
            if sheet.name.casefold() == v.casefold():
                return float(i + 1)
    return ErrorValue.NA


@function("_xlfn.SHEETS", "raw", min_args=0, errors=True, category=INFO)
def SHEETS(ctx: Any, v: Any = MISSING) -> Any:
    """The number of sheets in the workbook, or in a reference.

    A reference here is on one sheet; a 3-D reference's sheets are counted by the registry
    (``_AREAS``).
    """
    if v is MISSING:
        return float(len(ctx.sheets))
    if isinstance(v, Ref):
        return 1.0
    return v if isinstance(v, ErrorValue) else ErrorValue.NA


@function("AREAS", "raw", errors=True, category=L)
def AREAS(ctx: Any, ref: Any) -> Any:
    """The number of areas in a reference: 1 here, a union's count in ``_UNION_AREAS``."""
    if isinstance(ref, Ref):
        return 1.0
    return ref if isinstance(ref, ErrorValue) else VALUE


@function("HYPERLINK", "value", "value", min_args=1, errors=True, category=L)
def HYPERLINK(ctx: Any, link: Any, name: Any = MISSING) -> Any:
    """The text a link shows: its name, or the link itself. Nothing is followed.

    A link of more than 255 characters is ``#VALUE!``, with or without a name (capture
    ``argument_forms``; counted in characters, not captured past the first plane).
    """
    if isinstance(link, ErrorValue):
        return link
    target = to_text(link, ctx)
    if isinstance(target, ErrorValue):
        return target
    if len(target) > _LINK_LIMIT:
        return ErrorValue.VALUE
    if name is MISSING:
        return target
    return 0.0 if name is BLANK else name


_LINK_LIMIT = 255
