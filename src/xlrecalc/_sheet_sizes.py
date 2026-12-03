"""A sheet's row heights and column widths as one platform's Excel lays them out.

Internal: what :func:`xlrecalc._structure.edit_drawing` places a ``oneCell`` anchor through
(captures ``structure_places``, Mac and Windows). Kept apart from ``xlrecalc._structure``, which
imports only the standard library and the grammar: the sizes come from ``xlformat``, in the
workbook's Normal font. Excel for Windows lays out in whole pixels (0.75 points at 96 dpi), Excel
for Mac in whole points.
"""

from __future__ import annotations

import math
import re

import xlformat

from xlrecalc._platform import resolve
from xlrecalc._structure import Sizes

__all__ = ["normal_font", "sheet_sizes"]

_EMU_PER_POINT = 12700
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


def _height(points: float, platform: str) -> int:
    """A stored row height as the platform draws it, in EMU.

    Windows: whole pixels; the Mac: whole points, rounded down (captured: 7.5 points drawn as 7).
    """
    if platform == "mac":
        return math.floor(points) * _EMU_PER_POINT
    return round(round(points / 0.75) * 0.75 * _EMU_PER_POINT)


def sheet_sizes(
    sheet_xml: bytes, styles_xml: bytes | None = None, *, platform: object = None
) -> Sizes:
    """A sheet's row heights and column widths on ``platform``, from its XML and the workbook's.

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
    base = float(_attr(attrs, "baseColWidth") or 8)
    default_width = _attr(attrs, "defaultColWidth")

    def width(file_width: float | None) -> int:
        metrics = xlformat.file_column_metrics(
            file_width,
            base_col_width=base,
            default_col_width=float(default_width) if default_width else None,
            normal_font=font,
            platform=name,
        )
        return round(metrics.points * _EMU_PER_POINT)

    stated = _attr(attrs, "defaultRowHeight")
    row_points = float(stated) if stated else xlformat.row_metrics(font, platform=name).height
    rows = {
        int(_attr(m.group(1), "r") or 0) - 1: _height(float(_attr(m.group(1), "ht") or 0), name)
        for m in re.finditer(r"<(?:\w+:)?row\b([^>]*)>", xml)
        if _attr(m.group(1), "ht") is not None
    }
    columns: dict[int, int] = {}
    for m in re.finditer(r"<(?:\w+:)?col\b([^>]*?)/?>", xml):
        stated_width = _attr(m.group(1), "width")
        if stated_width is None:
            continue
        lo, hi = int(_attr(m.group(1), "min") or 1), int(_attr(m.group(1), "max") or 0)
        size = width(float(stated_width))
        for c in range(lo, min(hi, lo + 16384) + 1):
            columns[c - 1] = size
    return Sizes(rows, columns, _height(row_points, name), width(None), name)
