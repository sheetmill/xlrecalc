"""What ``CELL`` reads of a cell's formatting (captures ``cell_format``, ``cell_currency``, others).

Excel for Mac and Excel for Windows give the same values but for widths. ``CELL("format")``
classifies the number format's first section: ``G`` for General, a fraction, text or a date or time
it does not name; ``F`` and the decimals, ``,`` and the decimals where digits are grouped (a
currency symbol as itself changes nothing: ``$#,##0`` is ``,0``), ``C`` and the decimals where the
first section holds the quoted text ``"$"`` or the format is a built-in currency (ids 5 to 8)
(``"$"#,##0.00`` is ``C2``; a quoted ``€``, ``£`` or ``¥``, a ``$`` after a backslash, ``[$$-409]``
or ``"$x"`` is not), ``P`` for a percent, ``S`` for scientific notation; ``D1`` to ``D9`` for dates
and times by the order of their parts; ``H`` for ``;;;``. A color in the negative section appends
``-`` (and ``CELL("color")`` is 1), a parenthesis in the first section ``()`` (and
``CELL("parentheses")`` is 1). ``CELL("prefix")`` is a text's alignment mark, ``CELL("protect")``
whether the cell is locked, ``CELL("width")`` the column's width in whole characters of the
workbook's Normal font, and whether the column has no width of its own.

The width is the Column Width dialog's, as xlformat's column model gives it for the Normal font on
the platform (``xlformat.file_column_metrics``: the file's width snapped to whole pixels on
Windows and whole points on the Mac), rounded half up; a hidden column is 0. Capture
``cell_width``, eight Normal fonts on both platforms, holds it for widths from 0.25 to 255, a
``defaultColWidth`` and a ``baseColWidth``; a font xlformat does not measure is reported.
"""

from __future__ import annotations

import math
import re
from dataclasses import dataclass

import xlformat
import xlio

from xlrecalc._platform import PlatformName

_COLOR = re.compile(r"(?i)(black|blue|cyan|green|magenta|red|white|yellow|color\d+)")
_ELAPSED = re.compile(r"(?i)h+|m+|s+")
_TAGGED_DATES = {
    "[$-409]mmmm d, yyyy": "D2",
    "[$-F800]dddd, mmmm dd, yyyy": "G",
    "[$-F800]dddd, mmmm d, yyyy": "G",
    "[$-F400]h:mm:ss AM/PM": "G",
}
"""Date formats with a locale tag, by their text as captured: the tag's effect has no rule."""
_PREFIXES = {"right": '"', "center": "^", "centerContinuous": "^", "fill": "\\"}
"""A text's ``CELL("prefix")`` by its horizontal alignment; every other alignment is ``'``."""


@dataclass(frozen=True, slots=True)
class _Section:
    plain: str  # the section without quoted text, escapes, padding, fills and brackets
    brackets: tuple[str, ...]  # the bracketed parts' contents: colors, conditions, locales
    parenthesis: bool  # a parenthesis shown as written: plain or escaped, not quoted or padding
    dollar: bool = False  # a quoted "$" or the region's own currency (capture cell_currency)


def _sections(fmt: str, symbol: str = "$") -> list[_Section]:
    out: list[_Section] = []
    plain: list[str] = []
    brackets: list[str] = []
    parenthesis = dollar = False
    i, n = 0, len(fmt)
    while i < n:
        ch = fmt[i]
        if ch == '"':
            end = fmt.find('"', i + 1)
            dollar |= fmt[i + 1 : end] in ("$", symbol)
            i = n if end < 0 else end + 1
            continue
        if ch == "\\":
            parenthesis |= fmt[i + 1 : i + 2] in ("(", ")")
            i += 2
            continue
        if ch in "_*":  # padding the width of the next character; a fill with it
            i += 2
            continue
        if ch == "[":
            end = fmt.find("]", i + 1)
            end = n if end < 0 else end
            brackets.append(fmt[i + 1 : end])
            i = end + 1
            continue
        if ch == ";":
            out.append(_Section("".join(plain), tuple(brackets), parenthesis, dollar))
            plain, brackets, parenthesis, dollar = [], [], False, False
            i += 1
            continue
        parenthesis |= ch in "()"
        plain.append(ch)
        i += 1
    out.append(_Section("".join(plain), tuple(brackets), parenthesis, dollar))
    return out


_CURRENCY_IDS = frozenset(range(5, 9))
"""The built-in currency formats, ``$#,##0_);($#,##0)`` to ``$#,##0.00_);[Red]($#,##0.00)`` in
en-US: ``C`` as a quoted ``"$"`` is, where the same text written as a custom format is not
(capture ``cell_currency``, which openpyxl writes with these ids)."""


def format_info(
    fmt: str, builtin_currency: bool = False, symbol: str = "$"
) -> tuple[str, bool, bool] | None:
    """``CELL("format")``'s code for a number format, its color and parentheses flags.

    ``builtin_currency``: the format is one of the built-in ids 5 to 8, a currency (``C``).
    ``symbol``: the region's currency, which quoted makes one as ``"$"`` does (``german_cells``).

    ``None`` where the capture does not decide: a date format with a locale tag other than the
    captured ones, a first section empty among others, a color and a parenthesis together.
    """
    sections = _sections(fmt, symbol)
    first = sections[0]
    color = len(sections) > 1 and any(_COLOR.fullmatch(b) for b in sections[1].brackets)
    parenthesis = first.parenthesis
    if color and parenthesis:
        return None
    if not first.plain.strip() and not first.brackets:
        if all(not s.plain.strip() and not s.brackets for s in sections) and len(sections) > 1:
            return "H", False, False
        return None
    code = _code(fmt, first)
    if code is None:
        return None
    if builtin_currency and code[0] in ",F":
        code = "C" + code[1:]
    return code + ("-" if color else "") + ("()" if parenthesis else ""), color, parenthesis


def _code(fmt: str, first: _Section) -> str | None:
    text = first.plain
    if "general" in text.lower():
        return "G"
    try:
        is_date = xlformat.NumberFormat.parse(fmt).is_date
    except ValueError:  # a format Excel refuses in a file
        return None
    if is_date:
        if any(b.startswith("$") for b in first.brackets):
            return _TAGGED_DATES.get(fmt)
        if any(_ELAPSED.fullmatch(b) for b in first.brackets):
            return "G"
        return _date_code(text)
    if "@" in text and not any(c in text for c in "0#?"):
        return "G"
    if "/" in text:  # a fraction
        return "G"
    mantissa, _, _ = text.upper().partition("E")
    _, point, decimals = mantissa.partition(".")
    places = sum(c in "0#?" for c in decimals) if point else 0
    if "E" in text.upper() and any(c in text for c in "0#?"):
        return f"S{places}"
    if "%" in text:
        return f"P{places}"
    if first.dollar:
        return f"C{places}"
    whole = mantissa.partition(".")[0]
    grouped = re.search(r"[0#?],+[0#?]", whole) is not None
    return f"{',' if grouped else 'F'}{places}"


def _date_code(text: str) -> str:
    """``D1`` to ``D9`` by the order of the parts, a prefix of it deciding; else ``G``."""
    lower = text.lower()
    lower = lower.replace("am/pm", "\0").replace("a/p", "\0")
    parts: list[str] = []
    for m in re.finditer(r"d+|m+|y+|h+|s+|\0", lower):
        run = m.group()
        parts.append("ap" if run == "\0" else run[0])
    for k, p in enumerate(parts):  # m after an hour or before seconds is minutes
        if p == "m":
            before = next((q for q in reversed(parts[:k]) if q != "ap"), None)
            after = next((q for q in parts[k + 1 :] if q != "ap"), None)
            if before == "h" or after == "s":
                parts[k] = "min"
    ampm = "ap" in parts
    seq = [p for p in parts if p != "ap"]
    head = seq[:3]
    if head[:3] == ["d", "m", "y"]:
        return "D1"
    if head[:2] == ["d", "m"]:
        return "D2"
    if head[:3] == ["m", "d", "y"]:
        return "D4"
    if head[:2] == ["m", "d"]:
        return "D5"
    if head[:2] == ["m", "y"]:
        return "D3"
    if head[:2] == ["h", "min"]:
        if head[2:3] == ["s"]:
            return "D6" if ampm else "D8"
        return "D7" if ampm else "D9"
    return "G"


def prefix(horizontal: str | None) -> str:
    """A text constant's ``CELL("prefix")`` under its horizontal alignment."""
    return _PREFIXES.get(horizontal or "general", "'")


class CellStyles:
    """A workbook's cell formats as ``CELL`` reads them, by style index."""

    __slots__ = ("_currency", "_formats", "_horizontal", "_locked", "normal_font", "platform")

    def __init__(
        self,
        formats: list[str],
        horizontal: list[str | None],
        locked: list[bool],
        normal_font: xlformat.Font | None,
        platform: PlatformName,
        currency: frozenset[int] = frozenset(),
    ) -> None:
        self._currency = currency
        self._formats = formats
        self._horizontal = horizontal
        self._locked = locked
        self.normal_font = normal_font
        """The Normal style's font, whose digit width is a column's unit; ``None`` if unnamed."""
        self.platform = platform

    @classmethod
    def of(
        cls,
        book: xlio.Workbook,
        platform: PlatformName,
        regional_settings: xlformat.RegionalSettings | None,
    ) -> CellStyles:
        formats: list[str] = []
        horizontal: list[str | None] = []
        locked: list[bool] = []
        currency: set[int] = set()
        for k, xf in enumerate(book.styles.cell_formats):
            text = xf.number_format
            if text is None:
                if xf.number_format_id in _CURRENCY_IDS:
                    currency.add(k)
                try:
                    text = xlformat.builtin_format(
                        xf.number_format_id, platform=platform, regional_settings=regional_settings
                    )
                except ValueError:  # an id with no built-in format: Excel shows General
                    text = "General"
            formats.append(text)
            horizontal.append(xf.alignment.horizontal if xf.alignment is not None else None)
            locked.append(xf.protection is None or xf.protection.locked is not False)
        normal = book.styles.cell_style_formats[:1]
        font = normal[0].font if normal else None
        normal_font = (
            xlformat.Font(name=font.name, size=font.size)
            if font is not None and font.name is not None and font.size is not None
            else None
        )
        return cls(formats, horizontal, locked, normal_font, platform, frozenset(currency))

    def number_format(self, style: int) -> str:
        return self._formats[style] if 0 <= style < len(self._formats) else "General"

    def builtin_currency(self, style: int) -> bool:
        """Whether the style's number format is one of the built-in currency formats, 5 to 8."""
        return style in self._currency

    def horizontal(self, style: int) -> str | None:
        return self._horizontal[style] if 0 <= style < len(self._horizontal) else None

    def locked(self, style: int) -> bool:
        return self._locked[style] if 0 <= style < len(self._locked) else True


@dataclass(frozen=True, slots=True)
class ColumnWidths:
    """A sheet's column widths as the file gives them, for ``CELL("width")``."""

    ranges: tuple[tuple[int, int, float, bool], ...]  # (first, last column from 0, width, hidden)
    default: float | None  # defaultColWidth
    base: int  # baseColWidth

    @classmethod
    def of(cls, sheet: xlio.Sheet) -> ColumnWidths:
        ranges = tuple(
            (c.min - 1, c.max - 1, c.width if c.width is not None else 0.0, c.hidden)
            for c in sheet.columns
            if c.width is not None or c.hidden
        )
        fmt = sheet.format
        base = fmt.base_col_width if fmt is not None and fmt.base_col_width is not None else 8
        default = fmt.default_col_width if fmt is not None else None
        return cls(ranges, default, base)

    def width(
        self, col: int, font: xlformat.Font, platform: PlatformName
    ) -> tuple[float, bool] | None:
        """The column's width in whole characters, and whether it has no width of its own.

        ``None`` for a Normal font xlformat does not measure.
        """
        file_width: float | None = None
        for first, last, width, hidden in self.ranges:
            if first <= col <= last:
                if hidden:
                    return 0.0, False
                if width <= 0:
                    return 0.0, False
                file_width = width
                break
        try:
            metrics = xlformat.file_column_metrics(
                file_width,
                base_col_width=self.base,
                default_col_width=self.default,
                normal_font=font,
                platform=platform,
            )
        except (LookupError, ValueError):
            return None
        return float(math.floor(metrics.width + 0.5)), file_width is None
