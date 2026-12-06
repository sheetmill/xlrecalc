"""A sheet's row heights and column widths as one platform's Excel lays them out.

Internal: what :func:`xlrecalc._structure.edit_drawing` places a ``oneCell`` anchor through
(captures ``structure_places``, Mac and Windows). Kept apart from ``xlrecalc._structure``, which
imports only the standard library and the grammar: the sizes come from ``xlformat``, in the
workbook's Normal font, through ``xlformat.SheetGrid``. Excel for Windows lays out in whole pixels
(0.75 points at 96 dpi), Excel for Mac in whole points.
"""

from __future__ import annotations

import re
from typing import Any

import xlformat

from xlrecalc._platform import resolve
from xlrecalc._structure import Sizes

__all__ = ["normal_font", "sheet_sizes"]

_EMU_PER_POINT = 12700
LAST_COLUMN, LAST_ROW = 16384, 1048576
_ATTR = r'\b{}="([^"]*)"'


def _attr(attrs: str, name: str) -> str | None:
    m = re.search(_ATTR.format(name), attrs)
    return m.group(1) if m else None


def normal_font(styles_xml: bytes | None) -> xlformat.Font:
    """The workbook's Normal font from ``xl/styles.xml``; Calibri 11 without one."""
    if not styles_xml:
        return xlformat.Font("Calibri", 11)
    xml = styles_xml.decode("utf-8")
    style = re.search(r'<(?:\w+:)?cellStyle\b[^>]*?\bbuiltinId="0"[^>]*>', xml)
    xf_id = int((_attr(style.group(0), "xfId") if style else None) or 0)
    xfs = re.search(r"<(?:\w+:)?cellStyleXfs\b.*?</(?:\w+:)?cellStyleXfs>", xml, re.S)
    xf = re.findall(r"<(?:\w+:)?xf\b([^>]*)", xfs.group(0)) if xfs else []
    font_id = int((_attr(xf[xf_id], "fontId") if xf_id < len(xf) else None) or 0)
    fonts = re.search(r"<(?:\w+:)?fonts\b.*?</(?:\w+:)?fonts>", xml, re.S)
    found = (
        re.findall(r"<(?:\w+:)?font\b.*?</(?:\w+:)?font>", fonts.group(0), re.S) if fonts else []
    )
    if font_id >= len(found):
        return xlformat.Font("Calibri", 11)
    font = found[font_id]
    name = re.search(r'<(?:\w+:)?name\b[^>]*\bval="([^"]*)"', font)
    size = re.search(r'<(?:\w+:)?sz\b[^>]*\bval="([^"]*)"', font)
    return xlformat.Font(name.group(1) if name else "Calibri", float(size.group(1)) if size else 11)


def sheet_sizes(
    sheet_xml: bytes, styles_xml: bytes | None = None, *, platform: object = None
) -> Sizes:
    """A sheet's row heights and column widths on ``platform``, from its XML and the workbook's.

    As ``xlformat.SheetGrid`` walks them to place a drawing: a column's width and a row's height in
    whole device units (pixels on Windows, points on the Mac), a row's height cut, not rounded, and
    a hidden column or row taking no space.

    Args:
        sheet_xml: The sheet's part, before the edit.
        styles_xml: ``xl/styles.xml``, for the Normal font that sets the column units and the
            default row; ``None`` means Calibri 11.
        platform: ``"windows"`` (the default), ``"mac"`` or an ``xlformat.Platform``.
    """
    name, _ = resolve(platform, None)
    font = normal_font(styles_xml)
    xml = sheet_xml.decode("utf-8")
    fmt = re.search(r"<(?:\w+:)?sheetFormatPr\b([^>]*)>", xml)
    attrs = fmt.group(1) if fmt else ""
    stated_row = _attr(attrs, "defaultRowHeight")
    stated_width = _attr(attrs, "defaultColWidth")
    base = float(_attr(attrs, "baseColWidth") or 8)

    def grid(**lines: Any) -> xlformat.SheetGrid:
        return xlformat.SheetGrid(
            base_col_width=base,
            default_col_width=float(stated_width) if stated_width else None,
            default_row_height=float(stated_row) if stated_row else None,
            normal_font=font,
            platform=name,
            **lines,
        )

    widths: dict[int, float] = {}
    hidden_columns: set[int] = set()
    for m in re.finditer(r"<(?:\w+:)?col\b([^>]*?)/?>", xml):
        lo, hi = int(_attr(m.group(1), "min") or 1), int(_attr(m.group(1), "max") or 0)
        width = _attr(m.group(1), "width")
        hidden = _attr(m.group(1), "hidden") in ("1", "true")
        for c in range(lo, min(hi, LAST_COLUMN) + 1):
            if hidden:
                hidden_columns.add(c)
            elif width is not None:
                widths[c] = float(width)
    heights: dict[int, float] = {}
    hidden_rows: set[int] = set()
    for m in re.finditer(r"<(?:\w+:)?row\b([^>]*)>", xml):
        r = int(_attr(m.group(1), "r") or 0)
        if _attr(m.group(1), "hidden") in ("1", "true"):
            hidden_rows.add(r)
        elif (height := _attr(m.group(1), "ht")) is not None:
            heights[r] = float(height)
    sized = grid(
        column_widths=widths,
        row_heights=heights,
        hidden_columns=hidden_columns,
        hidden_rows=hidden_rows,
    )
    plain = grid()

    def column(g: xlformat.SheetGrid, c: int) -> int:  # 1-based, in EMU
        return round((g.column_left(c + 1) - g.column_left(c)) * _EMU_PER_POINT)

    def row(g: xlformat.SheetGrid, r: int) -> int:
        return round((g.row_top(r + 1) - g.row_top(r)) * _EMU_PER_POINT)

    columns = {c - 1: column(sized, c) for c in {*widths, *hidden_columns} if c < LAST_COLUMN}
    rows = {r - 1: row(sized, r) for r in {*heights, *hidden_rows} if 1 <= r < LAST_ROW}
    return Sizes(rows, columns, row(plain, 1), column(plain, 1), name)
