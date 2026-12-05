"""A structural edit applied to a sheet's XML and the workbook's, as Excel applies it.

Internal: the layer under ``xlrecalc.structure`` (capture ``structure_edits``). Each function
takes a part's bytes and returns its new bytes; nothing here opens or writes a package, so the
caller writes the parts through its own part layer. Text outside what an edit changes is kept
byte for byte.

- :func:`refusal`: why Excel would not make an edit on a sheet (an insertion through a legacy
  array or pushing cells off the grid), or why it would silently make none (a deletion through
  part of a legacy array).
- :func:`edit_sheet`: on the edited sheet, whole rows or columns renumbered (rows, cells,
  ``<dimension>``, ``<col>``, merges, hyperlinks' cells, whose ``location`` is never rewritten),
  or cells shifted across a span moved into their new rows, a merge the span cuts unmerged; on
  every sheet, each formula's references moved (``_mover.move``), legacy and dynamic arrays'
  ``ref`` with them, and each shared formula kept shared where its cells still read as the moved
  master read from their new places, re-mastered at its first cell left, the rest written plainly;
  conditional formats and validation, x14 halves included: each cell's rule moved as a cell
  formula, cells inserted inside a range or just past its end given the rule of the cell before
  them, and the rule split into one per group of cells that now read alike, as Excel splits it (a
  rule over more than 4,096 cells is moved by its top-left alone; two rules that became alike are
  not merged, as Excel merges them).
- :func:`edit_workbook`: defined names moved; a renamed sheet's name; a deleted sheet's entry
  removed, its print names with it and its other names made the workbook's.
- :func:`effective_edit`: the edit as Excel makes it on a sheet with tables (every data row
  deleted keeps one; tables and table columns removed; a totals row's insertion growing what
  ends on the last data row), and the cells it then sets, for :func:`edit_sheet`.
- :func:`edit_table`, :func:`edit_drawing`, :func:`edit_comments`, :func:`edit_vml`: the edited
  sheet's table parts, drawing anchors and notes; :func:`edit_threaded_comments`: its threaded
  comments and :func:`edit_pivot_table` its pivot tables' places; :func:`edit_chart`,
  :func:`edit_pivot_cache`: every chart's series and every pivot cache's source;
  :class:`Sizes`: a sheet's row heights and column widths on one platform, by which
  :func:`edit_drawing` places a ``oneCell`` anchor.

Not here (the caller's to do): the parts a deleted sheet or a removed table leaves; pivot
caches' records, which Excel refreshes.
"""

from __future__ import annotations

import re
from collections.abc import Mapping, Sequence
from dataclasses import dataclass, replace

from xlrecalc._grammar._mover import MAX_COL, MAX_ROW, Edit, move, point, span
from xlrecalc._grammar._translate import translate

__all__ = [
    "Edit",
    "Sizes",
    "edit_chart",
    "edit_comments",
    "edit_drawing",
    "edit_pivot_cache",
    "edit_pivot_table",
    "edit_sheet",
    "edit_table",
    "edit_threaded_comments",
    "edit_vml",
    "edit_workbook",
    "effective_edit",
    "refusal",
]

_ROW = re.compile(r"<row\b([^>]*?)(/>|>(.*?)</row>)", re.S)
_CELLS = re.compile(r"<c\b([^>]*?)(/>|>(.*?)</c>)", re.S)
_F = re.compile(r"<f\b([^>]*?)(/>|>(.*?)</f>)", re.S)
_ATTR = r'\b{}="([^"]*)"'
_REF = re.compile(r"([A-Z]{1,3})(\d+)")


def _attr(attrs: str, name: str) -> str | None:
    m = re.search(_ATTR.format(name), attrs)
    return m.group(1) if m else None


def _set_attr(attrs: str, name: str, value: str | None) -> str:
    if value is None:
        return re.sub(r"\s+" + name + r'="[^"]*"', "", attrs)
    if _attr(attrs, name) is None:
        return f'{attrs} {name}="{value}"'
    return re.sub(_ATTR.format(name), f'{name}="{value}"', attrs, count=1)


def _unescape(text: str) -> str:
    return (
        text.replace("&quot;", '"')
        .replace("&apos;", "'")
        .replace("&lt;", "<")
        .replace("&gt;", ">")
        .replace("&amp;", "&")
    )


def _escape(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _col(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


def _pos(ref: str) -> tuple[int, int]:
    m = _REF.fullmatch(ref)
    assert m, ref
    return int(m[2]), _col(m[1])


def _cell_after(edit: Edit, row: int, col: int) -> tuple[int, int] | None:
    """A cell's place after a rows or columns edit of its sheet; ``None`` when deleted.

    Cells shifted across a span move when they lie within it.
    """
    if edit.kind not in ("rows", "columns"):
        return row, col
    rows = edit.kind == "rows"
    if edit.span is not None and not edit.span[0] <= (col if rows else row) <= edit.span[1]:
        return row, col
    if rows:
        r = point(edit.at, edit.count, MAX_ROW, row)
        return None if r is None else (r, col)
    c = point(edit.at, edit.count, MAX_COL, col)
    return None if c is None else (row, c)


def _new_pos(edit: Edit, row: int, col: int, moves: bool) -> tuple[int, int] | None:
    """A cell's place on the edited sheet (``moves``) or another; ``None`` when deleted."""
    return _cell_after(edit, row, col) if moves else (row, col)


def _area(text: str, edit: Edit, sheet: str) -> str | None:
    """A range or cell of this sheet (``B12:C13``) moved; ``None`` when gone."""
    moved = move(text, edit, host=sheet, legacy=False)
    return None if "#REF!" in moved else moved


def refusal(
    edit: Edit, sheet_xml: bytes, tables: Sequence[bytes] = (), pivots: Sequence[bytes] = ()
) -> tuple[str, str] | None:
    """Why Excel makes no such edit on this sheet, as a code and a message; ``None`` if it makes it.

    The code is ``<lines>.<what>``: ``rows``, ``columns``, or ``cells`` for cells shifted across a
    span, then ``pivot_table``, ``table`` (cells shifted through a table), ``auto_filter`` (cells
    shifted through the sheet's auto filter), ``table_header``, ``legacy_array`` or ``off_grid``.

    ``tables`` are the sheet's table parts and ``pivots`` its pivot tables' parts. Captured: an
    insertion through a legacy array (not at its first row or column), through a pivot table, or
    one that pushes a cell with content off the grid is refused; a deletion of part of a legacy
    array, of rows through a pivot table, or of rows through a table's header row but not the
    whole table, is silently not made (Excel for Windows refuses the header's). Not captured: the
    legacy arrays' rule for columns, which follows the rows'; cells shifted through a table,
    refused here.
    """
    if edit.kind not in ("rows", "columns"):
        return None
    rows = edit.kind == "rows"
    lines = "cells" if edit.span is not None else edit.kind
    for part in pivots:
        place = _pivot_place(part)
        if place is None:
            continue
        (r1, c1), (r2, c2) = (_pos(x) for x in place.split(":"))
        lo, hi = (r1, r2) if rows else (c1, c2)
        end = edit.at - edit.count - 1 if edit.count < 0 else edit.at
        through = lo < edit.at <= hi or (edit.count < 0 and edit.at <= hi and lo <= end)
        if through and not (edit.count < 0 and edit.at <= lo and hi <= end):
            return f"{lines}.pivot_table", f"an edit through the pivot table at {place}"
    sheet_text = sheet_xml.decode("utf-8")
    sheet_filter = re.search(r'<autoFilter\b[^>]*?\bref="([^"]*)"', sheet_text)
    if edit.span is not None and sheet_filter is not None and ":" in sheet_filter.group(1):
        (r1, c1), (r2, c2) = (_pos(x) for x in sheet_filter.group(1).split(":"))
        lo, hi = (c1, c2) if rows else (r1, r2)
        if not (edit.span[1] < lo or hi < edit.span[0]) and edit.at <= (r2 if rows else c2):
            # capture structure_sheet: cells shifted down inside the filter, refused
            return (
                f"{lines}.auto_filter",
                f"cells shifted through the auto filter at {sheet_filter.group(1)}",
            )
    for part in tables:
        t = _table(part.decode("utf-8"))
        end = edit.at - edit.count - 1
        if edit.span is not None:
            lo, hi = (t.c1, t.c2) if rows else (t.r1, t.r2)
            if not (edit.span[1] < lo or hi < edit.span[0]) and edit.at <= (t.r2 if rows else t.c2):
                return f"{lines}.table", f"cells shifted through the table {t.name} (not captured)"
        elif rows and edit.count < 0 and t.header and edit.at <= t.r1 <= end:
            if not (edit.at <= t.r1 and t.r2 <= end):
                return (
                    f"{lines}.table_header",
                    f"a deletion through the header row of the table {t.name}",
                )
    xml = sheet_xml.decode("utf-8")
    for m in _F.finditer(xml):
        attrs = m.group(1)
        ref = _attr(attrs, "ref")
        if _attr(attrs, "t") != "array" or ref is None or ":" not in ref:
            continue
        (r1, c1), (r2, c2) = (_pos(x) for x in ref.split(":"))
        a, b = (r1, r2) if rows else (c1, c2)
        lo, hi = (c1, c2) if rows else (r1, r2)
        if edit.span is not None and (edit.span[1] < lo or hi < edit.span[0]):
            continue
        if edit.count > 0 and a < edit.at <= b:
            return f"{lines}.legacy_array", f"an insertion through the legacy array {ref}"
        end = edit.at - edit.count - 1
        if edit.count < 0 and edit.at <= b and a <= end and not (edit.at <= a and b <= end):
            return f"{lines}.legacy_array", f"a deletion through part of the legacy array {ref}"
    if edit.count > 0:
        last = MAX_ROW if rows else MAX_COL
        for m in _CELLS.finditer(xml):
            ref = _attr(m.group(1), "r")
            if ref is None or not (m.group(3) or "").strip():
                continue
            r, c = _pos(ref)
            if edit.span is not None and not edit.span[0] <= (c if rows else r) <= edit.span[1]:
                continue
            if (r if rows else c) > last - edit.count:
                return f"{lines}.off_grid", f"{ref} would leave the grid"
    return None


@dataclass
class _Shared:
    master: tuple[int, int]
    text: str
    members: list[tuple[int, int]]


def _shared_groups(xml: str) -> dict[str, _Shared]:
    groups: dict[str, _Shared] = {}
    for m in _CELLS.finditer(xml):
        body = m.group(3) or ""
        f = _F.search(body)
        if f is None or _attr(f.group(1), "t") != "shared":
            continue
        si = _attr(f.group(1), "si")
        ref = _attr(m.group(1), "r")
        assert si is not None
        assert ref is not None
        pos = _pos(ref)
        if _attr(f.group(1), "ref") is not None:
            groups.setdefault(si, _Shared(pos, "", []))
            groups[si].master, groups[si].text = pos, _unescape(f.group(3) or "")
        groups.setdefault(si, _Shared(pos, "", [])).members.append(pos)
    return groups


def _plan_shared(
    groups: dict[str, _Shared], edit: Edit, sheet: str, renumber: bool
) -> dict[tuple[int, int], str]:
    """Each shared member's new ``<f>`` element, by its old place."""
    out: dict[tuple[int, int], str] = {}
    for si, g in groups.items():
        moved: list[tuple[tuple[int, int], tuple[int, int], str]] = []
        for pos in sorted(g.members):
            new = _new_pos(edit, *pos, renumber)
            if new is None:
                continue
            own = translate(g.text, g.master[0] - 1, g.master[1] - 1, pos[0] - 1, pos[1] - 1)
            moved.append((pos, new, move(own, edit, host=sheet)))
        if not moved:
            continue
        _, m_new, m_text = moved[0]
        shared = [
            (old, new, text)
            for old, new, text in moved
            if translate(m_text, m_new[0] - 1, m_new[1] - 1, new[0] - 1, new[1] - 1) == text
        ]
        rows = [n[0] for _, n, _ in shared]
        cols = [n[1] for _, n, _ in shared]
        first, last = (f"{_letters(f(cols))}{f(rows)}" for f in (min, max)) if shared else ("", "")
        box = first if first == last else f"{first}:{last}"  # one cell: ``G5`` (captured)
        keep = {old for old, _, _ in shared}
        for k, (old, _, text) in enumerate(moved):
            if old not in keep:
                out[old] = f"<f>{_escape(text)}</f>"
            elif k == 0:
                out[old] = f'<f t="shared" ref="{box}" si="{si}">{_escape(text)}</f>'
            else:
                out[old] = f'<f t="shared" si="{si}"/>'
    return out


def _formula(f_attrs: str, f_text: str | None, edit: Edit, sheet: str) -> str | None:
    """A cell's ``<f>`` with its references moved, or ``None`` when unchanged."""
    text = _unescape(f_text or "")
    new_text = move(text, edit, host=sheet) if text else text
    ref = _attr(f_attrs, "ref")
    new_attrs = f_attrs
    if ref is not None:
        new_ref = _area(ref, edit, sheet)
        new_attrs = _set_attr(f_attrs, "ref", new_ref if new_ref is not None else ref)
    if new_text == text and new_attrs == f_attrs:
        return None
    return f"<f{new_attrs}>{_escape(new_text)}</f>" if new_text else f"<f{new_attrs}/>"


def edit_sheet(
    xml_bytes: bytes,
    edit: Edit,
    *,
    sheet: str,
    edited: bool,
    cells: Mapping[str, str | None] | None = None,
) -> bytes:
    """A sheet's XML after ``edit``; ``edited`` when the edit is on this sheet (``sheet``).

    On the edited sheet, cells move (whole rows or columns renumbered, or cells shifted across a
    span), with merges and hyperlinks; on every sheet, formulas move.
    ``cells`` are set afterwards (:func:`effective_edit`'s): a text written, or ``None`` emptied.
    """
    xml = xml_bytes.decode("utf-8")
    moves = edited and edit.kind in ("rows", "columns")
    renumber = moves and edit.span is None
    shared = _plan_shared(_shared_groups(xml), edit, sheet, moves)
    # The cells a cut merge covered, but its first: Excel keeps no record of an empty one
    # (capture structure_rows)
    covered: set[tuple[int, int]] = set()
    if moves:
        for area in re.findall(r'<mergeCell ref="([^"]*)"', xml):
            if ":" in area and _cut(area, edit):
                (r1, c1), (r2, c2) = (_pos(x) for x in area.split(":"))
                covered |= {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
                covered.discard((r1, c1))

    def cell(m: re.Match[str]) -> str:
        attrs, body = m.group(1), m.group(3)
        ref = _attr(attrs, "r")
        assert ref is not None
        old = _pos(ref)
        new = _new_pos(edit, *old, moves)
        if new is None or (old in covered and not _HELD.search(body or "")):
            return ""
        if new != old:
            attrs = _set_attr(attrs, "r", f"{_letters(new[1])}{new[0]}")
        if body is not None:
            f = _F.search(body)
            if f is not None:
                if old in shared:
                    replacement: str | None = shared[old]
                else:
                    replacement = _formula(f.group(1), f.group(3), edit, sheet)
                if replacement is not None:
                    body = body[: f.start()] + replacement + body[f.end() :]
            return f"<c{attrs}>{body}</c>"
        return f"<c{attrs}/>"

    def row(m: re.Match[str]) -> str:
        attrs, body = m.group(1), m.group(3)
        r = int(_attr(attrs, "r") or 0)
        if renumber and edit.kind == "rows":
            new = point(edit.at, edit.count, MAX_ROW, r)
            if new is None:
                return ""
            attrs = _set_attr(attrs, "r", str(new))
        elif renumber:
            attrs = _set_attr(attrs, "spans", None)  # the columns it spans have moved
        if body is None:
            return f"<row{attrs}/>"
        new_body = _CELLS.sub(cell, body)
        if moves and _CELLS.search(body) and not _CELLS.search(new_body) and _plain(attrs):
            return ""  # a row the edit emptied, with nothing else to keep, goes (structure_rows)
        return f"<row{attrs}>{new_body}</row>" if new_body.strip() else f"<row{attrs}/>"

    xml = _ROW.sub(row, xml)
    if moves and not renumber:
        xml = _regather(xml)
    xml = _formats(xml, edit, sheet, moves)
    if cells:
        xml = _set_cells(xml, cells)
    if not moves:
        return xml.encode("utf-8")

    def dimension(m: re.Match[str]) -> str:
        new = _area(m.group(1), edit, sheet)  # not captured: a dimension wholly deleted is kept
        return f'<dimension ref="{new if new is not None else m.group(1)}"'

    def merge(m: re.Match[str]) -> str:
        if _cut(m.group(1), edit):
            return ""  # Excel unmerges a merge the shifted span cuts through (captured)
        new = _area(m.group(1), edit, sheet)
        return "" if new is None else f'<mergeCell ref="{new}"/>'

    if renumber:
        xml = re.sub(r'<dimension ref="([^"]*)"', dimension, xml)
    box = _box(xml)  # after a move, the dimension is the box of the cells left (structure_rows)
    if box is not None:
        xml = re.sub(r'<dimension ref="[^"]*"', f'<dimension ref="{box}"', xml, count=1)
    xml = re.sub(r'<mergeCell ref="([^"]*)"\s*/>', merge, xml)
    xml = re.sub(r"<mergeCells\b[^>]*>\s*</mergeCells>", "", xml)
    xml = re.sub(
        r'(<mergeCells\b[^>]*count=)"\d+"',
        lambda m: f'{m.group(1)}"{len(re.findall(r"<mergeCell ", xml))}"',
        xml,
    )

    def hyperlink(m: re.Match[str]) -> str:
        ref = _attr(m.group(1), "ref")
        new = _area(ref, edit, sheet) if ref else None
        return "" if new is None else f"<hyperlink{_set_attr(m.group(1), 'ref', new)}/>"

    xml = re.sub(r"<hyperlink\b([^>]*?)\s*/>", hyperlink, xml)
    xml = re.sub(r"<hyperlinks>\s*</hyperlinks>", "", xml)
    if renumber:
        xml = _sheet_filter(xml, edit, sheet)
        xml = _breaks(xml, edit)
    if renumber and edit.kind == "columns":

        def col(m: re.Match[str]) -> str:
            lo, hi = int(_attr(m.group(1), "min") or 0), int(_attr(m.group(1), "max") or 0)
            got = span(edit.at, edit.count, MAX_COL, lo, hi)  # not captured: <col> widths
            if got is None:
                return ""
            attrs = _set_attr(_set_attr(m.group(1), "min", str(got[0])), "max", str(got[1]))
            return f"<col{attrs}/>"

        xml = re.sub(r"<col\b([^>]*?)\s*/>", col, xml)
        xml = re.sub(r"<cols>\s*</cols>", "", xml)
    return xml.encode("utf-8")


def _regather(xml: str) -> str:
    """Each cell in the row its reference names, rows in order and cells in column order.

    Cells shifted across a span leave their rows; a row keeps its attributes (height, style)
    where it is, its ``spans`` dropped.
    """
    data = re.search(r"(<sheetData\b[^>]*>)(.*?)(</sheetData>)", xml, re.S)
    if data is None:
        return xml
    rows: dict[int, str] = {}
    held: set[int] = set()  # rows that held cells before the shift
    found: dict[int, list[tuple[int, str]]] = {}
    for m in _ROW.finditer(data.group(2)):
        r = int(_attr(m.group(1), "r") or 0)
        rows[r] = _set_attr(m.group(1), "spans", None)
        for c in _CELLS.finditer(m.group(3) or ""):
            held.add(r)
            cr, cc = _pos(_attr(c.group(1), "r") or "A1")
            found.setdefault(cr, []).append((cc, c.group(0)))
    # A row the shift makes takes the sheet's default descent, ``sheetFormatPr``'s (structure_rows)
    descent = re.search(r'<sheetFormatPr\b[^>]*?\bx14ac:dyDescent="([^"]*)"', xml)
    made = f' x14ac:dyDescent="{descent.group(1)}"' if descent else ""
    out = []
    for r in sorted(rows.keys() | found.keys()):
        attrs = rows.get(r, f' r="{r}"{made}')
        if r in held and r not in found and _plain(attrs):
            continue  # a row the shift emptied, with nothing else to keep, goes
        body = "".join(text for _, text in sorted(found.get(r, [])))
        out.append(f"<row{attrs}>{body}</row>" if body else f"<row{attrs}/>")
    return xml[: data.start(2)] + "".join(out) + xml[data.end(2) :]


_HELD = re.compile(r"<(?:v|f|is)\b")
"""What makes a cell record hold something: a value, a formula or inline text."""


def _sheet_filter(xml: str, edit: Edit, sheet: str) -> str:
    """The sheet's own auto filter after whole rows or columns move (capture ``structure_sheet``).

    Its range moves as a reference (rows inserted inside grow it, just past its end not); a
    filtered column's ``colId``, its place in the range, follows the columns inserted or deleted
    before it in the range, and a deleted filtered column's ``filterColumn`` goes.
    """
    found = re.search(r'<autoFilter\b[^>]*?\bref="([^"]*)"[^>]*?(/>|>.*?</autoFilter>)', xml, re.S)
    if found is None or ":" not in found.group(1):
        return xml
    whole = found.group(0)
    new = _area(found.group(1), edit, sheet)
    if new is None:
        return xml[: found.start()] + xml[found.end() :]  # not captured: the filter wholly deleted
    text = whole.replace(f'ref="{found.group(1)}"', f'ref="{new}"', 1)
    if edit.kind == "columns":
        first = _pos(found.group(1).split(":")[0])[1]

        def column(m: re.Match[str]) -> str:
            col = point(edit.at, edit.count, MAX_COL, first + int(_attr(m.group(1), "colId") or 0))
            start = _pos(new.split(":")[0])[1]
            if col is None:
                return ""
            return m.group(0).replace(
                f'colId="{_attr(m.group(1), "colId")}"', f'colId="{col - start}"', 1
            )

        text = re.sub(r"<filterColumn\b([^>]*?)(/>|>.*?</filterColumn>)", column, text, flags=re.S)
    return xml[: found.start()] + text + xml[found.end() :]


def _breaks(xml: str, edit: Edit) -> str:
    """Page breaks after whole rows or columns move (capture ``structure_sheet``).

    A break's ``id`` is the line it falls before, counted from 0: it moves with the lines before
    it, and goes with a deleted line it falls before.
    """
    tag = "rowBreaks" if edit.kind == "rows" else "colBreaks"
    block = re.search(rf"<{tag}\b([^>]*)>(.*?)</{tag}>", xml, re.S)
    if block is None:
        return xml
    last = MAX_ROW if edit.kind == "rows" else MAX_COL
    kept = []
    for b in re.finditer(r"<brk\b([^>]*?)/>", block.group(2)):
        line = point(edit.at, edit.count, last, int(_attr(b.group(1), "id") or 0) + 1)
        if line is not None:
            kept.append(f"<brk{_set_attr(b.group(1), 'id', str(line - 1))}/>")
    if not kept:
        return xml[: block.start()] + xml[block.end() :]
    attrs = block.group(1)
    for name in ("count", "manualBreakCount"):
        if _attr(attrs, name) is not None:
            attrs = _set_attr(attrs, name, str(len(kept)))
    return xml[: block.start()] + f"<{tag}{attrs}>{''.join(kept)}</{tag}>" + xml[block.end() :]


def _plain(attrs: str) -> bool:
    """Whether a row's attributes hold nothing but its number, spans and descent."""
    rest = re.sub(r'\s(?:r|spans|x14ac:dyDescent)="[^"]*"', "", attrs)
    return not rest.strip()


def _box(xml: str) -> str | None:
    """The box around every cell of a sheet's XML, as ``<dimension>`` gives it; ``None`` if none."""
    places = [_pos(r) for r in re.findall(r'<c\b[^>]*?\br="([A-Z]+\d+)"', xml)]
    if not places:
        return None
    r1, c1 = min(p[0] for p in places), min(p[1] for p in places)
    r2, c2 = max(p[0] for p in places), max(p[1] for p in places)
    first, last = f"{_letters(c1)}{r1}", f"{_letters(c2)}{r2}"
    return first if first == last else f"{first}:{last}"


def _cut(area: str, edit: Edit) -> bool:
    """Whether cells shifted across a span cut through ``area`` (Excel then unmerges it).

    It lies partly inside the span on the other axis and at or past the shifted cells (captured).
    """
    if edit.span is None or edit.kind not in ("rows", "columns"):
        return False
    ends = [_pos(x) for x in area.split(":")]
    rows = edit.kind == "rows"
    lines = [r if rows else c for r, c in ends]
    across = [c if rows else r for r, c in ends]
    lo, hi = min(across), max(across)
    inside = edit.span[0] <= lo and hi <= edit.span[1]
    meets = not (hi < edit.span[0] or edit.span[1] < lo)
    return meets and not inside and max(lines) >= edit.at


def _format_area(text: str, edit: Edit, sheet: str) -> str | None:
    """A conditional format's or validation's range moved; ``None`` when wholly deleted.

    As a reference, but an insertion just past its end grows it (captured on rows and columns).
    """
    if edit.kind in ("rows", "columns") and edit.count > 0 and edit.span is None:
        cells = text.split(":")
        rows = edit.kind == "rows"
        ends = [_pos(c) for c in cells]
        last = max(e[0] if rows else e[1] for e in ends)
        if last + 1 == edit.at:
            first = min(e[0] if rows else e[1] for e in ends)
            lo = min(e[1] if rows else e[0] for e in ends)
            hi = max(e[1] if rows else e[0] for e in ends)
            grown = last + edit.count
            if rows:
                return f"{_letters(lo)}{first}:{_letters(hi)}{grown}"
            return f"{_letters(first)}{lo}:{_letters(grown)}{hi}"
    return _area(text, edit, sheet)


def _sqref(value: str, edit: Edit, sheet: str, moves: bool) -> str:
    """A space-separated list of ranges, each moved; ranges wholly deleted dropped."""
    if not moves:
        return value
    kept = [a for a in (_format_area(r, edit, sheet) for r in value.split()) if a is not None]
    return " ".join(kept)


def _top_left(sqref: str) -> tuple[int, int]:
    """The cell a rule's relative references are measured from: its first range's top-left."""
    first = sqref.split()[0].split(":")
    ends = [_pos(c) for c in first]
    return min(e[0] for e in ends), min(e[1] for e in ends)


def _rule_formulas(body: str, old: str, new: str, edit: Edit, sheet: str) -> str:
    """A rule's formulas, its range moved from ``old`` to ``new``.

    Relative parts are measured from the range's top-left, which may move; absolute parts move as
    references do on the edit's axis.
    """
    (r0, c0), (r1, c1) = _top_left(old), _top_left(new)

    def formula(m: re.Match[str]) -> str:
        text = _unescape(m.group(3))
        shifted = translate(text, r0 - 1, c0 - 1, r1 - 1, c1 - 1)
        moved = move(shifted, edit, host=sheet, legacy=False, absolute_only=True)
        return m.group(0) if moved == text else f"{m.group(1)}{_escape(moved)}{m.group(4)}"

    return re.sub(r"(<(formula\d?|xm:f)>)(.*?)(</\2>)", formula, body, flags=re.S)


_REGROUP_CAP = 4096  # cells; a larger rule takes the top-left path (not captured)
_FORMULA = r"(<(formula\d?|xm:f)>)(.*?)(</\2>)"


def _cells_of(sqref: str) -> list[tuple[int, int]]:
    out: list[tuple[int, int]] = []
    for area in sqref.split():
        ends = [_pos(c) for c in area.split(":")]
        r0, r1 = min(e[0] for e in ends), max(e[0] for e in ends)
        c0, c1 = min(e[1] for e in ends), max(e[1] for e in ends)
        out += [(r, c) for c in range(c0, c1 + 1) for r in range(r0, r1 + 1)]
    return out


def _rectangles(cells: set[tuple[int, int]]) -> str:
    """Cells as ranges: row runs per column, adjacent columns with the same runs joined."""
    runs: dict[int, list[tuple[int, int]]] = {}
    for c in sorted({c for _, c in cells}):
        rows = sorted(r for r, cc in cells if cc == c)
        spans: list[tuple[int, int]] = []
        for r in rows:
            if spans and spans[-1][1] == r - 1:
                spans[-1] = (spans[-1][0], r)
            else:
                spans.append((r, r))
        runs[c] = spans
    areas: list[tuple[int, int, int, int]] = []  # c0, c1, r0, r1
    for c, spans in runs.items():
        for r0, r1 in spans:
            joined = next((a for a in areas if a[1] == c - 1 and (a[2], a[3]) == (r0, r1)), None)
            if joined:
                areas[areas.index(joined)] = (joined[0], c, r0, r1)
            else:
                areas.append((c, c, r0, r1))

    def name(a: tuple[int, int, int, int]) -> str:
        first, last = f"{_letters(a[0])}{a[2]}", f"{_letters(a[1])}{a[3]}"
        return first if first == last else f"{first}:{last}"

    return " ".join(name(a) for a in sorted(areas))


def _regroup(
    old: str, formulas: list[str], edit: Edit, sheet: str, moves: bool
) -> list[tuple[str, list[str]]] | None:
    """A rule's cells after the edit, grouped by what their formulas read, as Excel splits a rule.

    Each group: its ranges, and its formulas measured from its top-left. ``None`` past the cap.
    """
    cells = _cells_of(old)
    if len(cells) > _REGROUP_CAP:
        return None
    r0, c0 = _top_left(old)
    placed: dict[tuple[int, int], tuple[str, ...]] = {}
    for r, c in cells:
        new = _cell_after(edit, r, c) if moves else (r, c)
        if new is None:
            continue
        own = [translate(f, r0 - 1, c0 - 1, r - 1, c - 1) for f in formulas]
        moved = [move(f, edit, host=sheet, legacy=False) for f in own]
        placed[new] = tuple(translate(f, new[0] - 1, new[1] - 1, 0, 0) for f in moved)
    if moves and edit.count > 0 and edit.kind in ("rows", "columns"):
        rows = edit.kind == "rows"
        # inserted lines inside a range or just past its end take the rule (captured), each
        # cell as the one before it on the edit's axis
        for area in old.split():
            ends = [_pos(x) for x in area.split(":")]
            first = min(e[0] if rows else e[1] for e in ends)
            last = max(e[0] if rows else e[1] for e in ends)
            if not first < edit.at <= last + 1:
                continue
            lo = min(e[1] if rows else e[0] for e in ends)
            hi = max(e[1] if rows else e[0] for e in ends)
            for k in range(lo, hi + 1):
                if edit.span is not None and not edit.span[0] <= k <= edit.span[1]:
                    continue  # cells shifted across a span grow only what lies within it
                before = (edit.at - 1, k) if rows else (k, edit.at - 1)
                for n in range(edit.count):
                    grown = (edit.at + n, k) if rows else (k, edit.at + n)
                    if before in placed:
                        placed[grown] = placed[before]
    groups: dict[tuple[str, ...], set[tuple[int, int]]] = {}
    for pos, key in placed.items():
        groups.setdefault(key, set()).add(pos)
    out = []
    for key, members in groups.items():
        top = min(r for r, _ in members), min(c for _, c in members)
        out.append(
            (_rectangles(members), [translate(f, 0, 0, top[0] - 1, top[1] - 1) for f in key])
        )
    return out


def _formats(xml: str, edit: Edit, sheet: str, moves: bool) -> str:
    """Conditional formats and validation, their x14 halves included: ranges and formulas."""

    def rewritten(whole: str, old: str, sqref_text: str) -> str:
        formulas = [_unescape(m.group(3)) for m in re.finditer(_FORMULA, whole, re.S)]
        regrouped = _regroup(old, formulas, edit, sheet, moves)
        groups: list[tuple[str, list[str] | None]]
        if regrouped is None:
            new = _sqref(old, edit, sheet, moves)
            if not new:
                return ""
            groups = [(new, None)]
        else:
            groups = list(regrouped)
        out = []
        for ranges, fs in groups:
            piece = whole.replace(sqref_text.format(old), sqref_text.format(ranges), 1)
            if fs is None:
                piece = _rule_formulas(piece, old, ranges, edit, sheet)
            else:
                it = iter(fs)
                piece = re.sub(
                    _FORMULA,
                    lambda m: f"{m.group(1)}{_escape(next(it))}{m.group(4)}",  # noqa: B023
                    piece,
                    flags=re.S,
                )
            out.append(piece)
        return "".join(out)

    def plain(m: re.Match[str]) -> str:
        old = _attr(m.group(2), "sqref") or ""
        return rewritten(m.group(0), old, 'sqref="{}"')

    xml = re.sub(
        r"<(conditionalFormatting|dataValidation)\b([^>]*)>(.*?)</\1>", plain, xml, flags=re.S
    )

    def x14(m: re.Match[str]) -> str:
        return rewritten(m.group(0), m.group(2), "<xm:sqref>{}</xm:sqref>")

    xml = re.sub(
        r"<x14:(conditionalFormatting|dataValidation)\b[^>]*>.*?<xm:sqref>([^<]*)</xm:sqref>"
        r".*?</x14:\1>",
        x14,
        xml,
        flags=re.S,
    )
    xml = re.sub(r'<dataValidations count="\d+"\s*>\s*</dataValidations>', "", xml)
    return xml


def edit_workbook(xml_bytes: bytes, edit: Edit) -> bytes:
    """``workbook.xml`` after ``edit``: defined names moved, a sheet renamed or removed."""
    xml = xml_bytes.decode("utf-8")
    sheets = [_unescape(n) for n in re.findall(r'<sheet\b[^>]*?\bname="([^"]*)"', xml)]
    gone = (
        next((k for k, s in enumerate(sheets) if s.casefold() == edit.sheet.casefold()), None)
        if edit.kind == "delete_sheet"
        else None
    )

    def name(m: re.Match[str]) -> str:
        attrs, text = m.group(1), _unescape(m.group(2))
        local = _attr(attrs, "localSheetId")
        if gone is not None and local is not None:
            k = int(local)
            if k == gone:
                if (_attr(attrs, "name") or "").startswith("_xlnm."):
                    return ""
                attrs = _set_attr(attrs, "localSheetId", None)
            elif k > gone:
                attrs = _set_attr(attrs, "localSheetId", str(k - 1))
        new = move(text, edit, host=None, in_name=True)
        return f"<definedName{attrs}>{_escape(new)}</definedName>"

    xml = re.sub(r"<definedName\b([^>]*)>(.*?)</definedName>", name, xml, flags=re.S)
    if edit.kind == "rename":
        xml = re.sub(
            r'(<sheet\b[^>]*?\bname=)"([^"]*)"',
            lambda m: (
                f'{m.group(1)}"{_escape(edit.name).replace(chr(34), "&quot;")}"'
                if _unescape(m.group(2)).casefold() == edit.sheet.casefold()
                else m.group(0)
            ),
            xml,
        )
    if gone is not None:
        k = iter(range(len(sheets)))
        xml = re.sub(r"<sheet\b[^>]*/>", lambda m: "" if next(k) == gone else m.group(0), xml)
    return xml.encode("utf-8")


def _set_cells(xml: str, cells: Mapping[str, str | None]) -> str:
    """Cells emptied or given a text.

    ``None`` empties a cell (value, formula and type gone, style kept); a text is written inline,
    a new cell taking the style of the cell before it in its row.
    """
    todo = dict(cells)

    def cell(m: re.Match[str]) -> str:
        ref = _attr(m.group(1), "r")
        if ref not in todo:
            return m.group(0)
        text = todo.pop(ref)
        attrs = _set_attr(m.group(1), "t", None)
        if text is None:
            return f"<c{attrs}/>"
        return f"<c{_set_attr(attrs, 't', 'inlineStr')}><is><t>{_escape(text)}</t></is></c>"

    xml = _CELLS.sub(cell, xml)
    for ref, text in sorted(todo.items(), key=lambda kv: _pos(kv[0])):
        if text is None:
            continue
        r, c = _pos(ref)
        new = f'<c r="{ref}" t="inlineStr"><is><t>{_escape(text)}</t></is></c>'
        row = re.search(rf'<row\b[^>]*?\br="{r}"[^>]*?(/>|>(.*?)</row>)', xml, re.S)
        if row is None:
            later = next(
                (m for m in _ROW.finditer(xml) if int(_attr(m.group(1), "r") or 0) > r), None
            )
            at = later.start() if later else xml.index("</sheetData>")
            xml = f'{xml[:at]}<row r="{r}">{new}</row>{xml[at:]}'
            continue
        body = row.group(2) or ""
        before = [m for m in _CELLS.finditer(body) if _pos(_attr(m.group(1), "r") or "A1")[1] < c]
        style = _attr(before[-1].group(1), "s") if before else None
        if style is not None:
            new = new.replace("<c ", f'<c s="{style}" ', 1)
        at = before[-1].end() if before else 0
        if row.group(1) == "/>":
            whole = row.group(0)[:-2] + f">{new}</row>"
        else:
            start = row.start(2)
            xml = xml[: start + at] + new + xml[start + at :]
            continue
        xml = xml[: row.start()] + whole + xml[row.end() :]
    return xml


# Tables, as captured (structure_edits, structure_objects)


@dataclass
class _Table:
    name: str
    r1: int
    c1: int
    r2: int
    c2: int
    header: int  # header rows: 1, or 0 without one
    totals: int  # totals rows
    columns: list[str]


def _table(xml: str) -> _Table:
    m = re.search(r"<(?:\w+:)?table\b([^>]*)>", xml)
    assert m, "not a table part"
    attrs = m.group(1)
    (r1, c1), (r2, c2) = (_pos(x) for x in (_attr(attrs, "ref") or "").split(":"))
    names = re.findall(r'<(?:\w+:)?tableColumn\b[^>]*?\sname="([^"]*)"', xml)
    return _Table(
        _unescape(_attr(attrs, "displayName") or ""),
        r1,
        c1,
        r2,
        c2,
        int(_attr(attrs, "headerRowCount") or 1),
        int(_attr(attrs, "totalsRowCount") or 0),
        [_unescape(n) for n in names],
    )


def _new_names(t: _Table, count: int) -> list[str]:
    """The names of ``count`` table columns inserted into ``t``.

    ``Column1``, ``Column2``... past those taken (captured: ``Column1`` for one; the numbering past
    it is not captured).
    """
    taken = {n.casefold() for n in t.columns}
    out: list[str] = []
    k = 1
    while len(out) < count:
        if f"column{k}" not in taken:
            out.append(f"Column{k}")
        k += 1
    return out


def effective_edit(edit: Edit, tables: Sequence[bytes]) -> tuple[Edit, dict[str, str | None]]:
    """The edit as Excel makes it on a sheet with these table parts, and the cells it then sets.

    ``tables`` are the edited sheet's table parts (a deleted sheet's, for ``delete_sheet``).
    Captured: deleting every data row of a table keeps its first row, emptied, and deletes the
    rest; a table every row or column of which is deleted, or that is on a deleted sheet, is
    removed (the edit's ``tables``); a deleted column of a table removes that table column (the
    edit's ``columns``); a column inserted inside a table adds a table column named
    ``Column1``, its name written into the header cell; rows inserted at a table's totals row grow
    the ranges ending on its last data row within its columns (the edit's ``grows``). Not
    captured: a deletion of every data row that takes the totals row with it, or that empties two
    tables at once (the first is kept).

    Returns:
        The edit for the mover and :func:`edit_sheet`, and the cells to set after it (cell to
        text, or ``None`` to empty).
    """
    cells: dict[str, str | None] = {}
    gone = set(edit.tables)
    columns = set(edit.columns)
    made = edit
    whole = edit.kind in ("rows", "columns") and edit.span is None
    for part in tables:
        t = _table(part.decode("utf-8"))
        if edit.kind == "delete_sheet":
            gone.add(t.name)
            continue
        if not whole:
            continue
        rows = edit.kind == "rows"
        lo, hi = (t.r1, t.r2) if rows else (t.c1, t.c2)
        end = edit.at - edit.count - 1
        if edit.count < 0 and edit.at <= lo and hi <= end:
            gone.add(t.name)
        elif edit.count < 0 and rows:
            first, last = t.r1 + t.header, t.r2 - t.totals
            if made is edit and first <= last and edit.at == first and end >= last:
                made = replace(edit, at=edit.at + 1, count=edit.count + 1)
                cells.update({f"{_letters(c)}{first}": None for c in range(t.c1, t.c2 + 1)})
        elif edit.count < 0:
            columns.update(
                (t.name, n) for k, n in enumerate(t.columns) if edit.at <= t.c1 + k <= end
            )
        elif rows and t.totals and edit.at == t.r2 - t.totals + 1 and made.grows is None:
            made = replace(made, grows=(t.c1, t.c2))
        elif not rows and t.c1 < edit.at <= t.c2 and t.header:
            for k, name in enumerate(_new_names(t, edit.count)):
                cells[f"{_letters(edit.at + k)}{t.r1}"] = name
    return replace(made, tables=frozenset(gone), columns=frozenset(columns)), cells


def edit_table(xml_bytes: bytes, edit: Edit) -> bytes | None:
    """A table part of the edited sheet after ``edit`` (:func:`effective_edit`'s).

    ``None`` when the edit removes the table: its part, relationship and ``tablePart`` go with it.

    Captured: the range moves as a reference (it grows with rows inserted inside it or at its
    totals row, not past its end); the autoFilter spans the header and data rows; a deleted totals
    row leaves none; deleted columns' table columns go and inserted ones are added. Nothing in a
    table part names its sheet, so a rename leaves it as it is.
    """
    xml = xml_bytes.decode("utf-8")
    t = _table(xml)
    if t.name.casefold() in {n.casefold() for n in edit.tables}:
        return None
    if edit.kind not in ("rows", "columns") or edit.span is not None:
        return xml_bytes
    rows = edit.kind == "rows"
    ref = _area(f"{_letters(t.c1)}{t.r1}:{_letters(t.c2)}{t.r2}", edit, edit.sheet)
    if ref is None:
        return None
    (r1, c1), (r2, c2) = (_pos(x) for x in ref.split(":"))
    totals = t.totals
    if totals and rows and point(edit.at, edit.count, MAX_ROW, t.r2) is None:
        totals = 0  # not captured: a totals row of more than one row

    def head(m: re.Match[str]) -> str:
        attrs = _set_attr(m.group(2), "ref", ref)
        if totals != t.totals:
            attrs = _set_attr(attrs, "totalsRowCount", None)
        return f"<{m.group(1)}table{attrs}>"

    xml = re.sub(r"<((?:\w+:)?)table\b([^>]*)>", head, xml, count=1)
    filtered = f"{_letters(c1)}{r1}:{_letters(c2)}{r2 - totals}"
    xml = re.sub(r'(<(?:\w+:)?autoFilter\b[^>]*?\bref=")[^"]*"', rf'\g<1>{filtered}"', xml, count=1)
    if rows:
        return xml.encode("utf-8")
    gone = {n.casefold() for tb, n in edit.columns if tb.casefold() == t.name.casefold()}
    column = re.compile(
        r'<((?:\w+:)?)tableColumn\b[^>]*?\sname="([^"]*)"[^>]*?(?:/>|>.*?</\1tableColumn>)', re.S
    )
    found = list(column.finditer(xml))
    pieces = [m.group(0) for m in found if _unescape(m.group(2)).casefold() not in gone]
    if edit.count > 0 and t.c1 < edit.at <= t.c2:
        ids = [int(x) for x in re.findall(r'<(?:\w+:)?tableColumn\b[^>]*?\sid="(\d+)"', xml)]
        prefix = found[0].group(1) if found else ""
        new = [
            f'<{prefix}tableColumn id="{max(ids, default=0) + 1 + k}" name="{_escape(n)}"/>'
            for k, n in enumerate(_new_names(t, edit.count))
        ]
        at = edit.at - t.c1
        pieces = pieces[:at] + new + pieces[at:]
    if found:
        start, end = found[0].start(), found[-1].end()
        xml = xml[:start] + "".join(pieces) + xml[end:]
        xml = re.sub(
            r'(<(?:\w+:)?tableColumns\b[^>]*?\bcount=")\d+"', rf'\g<1>{len(pieces)}"', xml, count=1
        )
    return xml.encode("utf-8")


# Drawings, charts and notes, as captured (structure_edits, structure_objects)

_ANCHOR = re.compile(
    r"<((?:\w+:)?)(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b([^>]*)>(.*?)</\1\2>", re.S
)


def _marker_after(edit: Edit, line: int, offset: int) -> tuple[int, int]:
    """An anchor marker (0-based row or column, offset in EMU) after an edit of its axis.

    It moves with an insertion at or before its line; deleted, it goes to the line after the
    deletion, offset 0 (captured).
    """
    v = line + 1
    if v < edit.at:
        return line, offset
    if edit.count > 0:
        return (min(v + edit.count, MAX_ROW if edit.kind == "rows" else MAX_COL) - 1, offset)
    if v <= edit.at - edit.count - 1:
        return edit.at - 1, 0
    return v + edit.count - 1, offset


_EMU_PER_POINT = 12700
_EMU_PER_PIXEL = 9525


@dataclass(frozen=True)
class Sizes:
    """A sheet's row heights and column widths before an edit, in EMU, by 0-based line.

    As one platform's Excel lays them out (``xlrecalc._sheet_sizes.sheet_sizes`` reads them).
    ``platform`` is ``"windows"`` or ``"mac"``: Excel for Mac counts a marker's offset past its
    line's end as the line's size less half a point (captured once: 7.5 points into a row it
    draws 7 points tall).
    """

    rows: dict[int, int]
    columns: dict[int, int]
    row: int  # the default height
    column: int  # the default width
    platform: str = "windows"

    def of(self, kind: str, line: int) -> int:
        """A row's height (``kind`` ``rows``) or a column's width, in EMU."""
        if kind == "rows":
            return self.rows.get(line, self.row)
        return self.columns.get(line, self.column)

    def offset(self, kind: str, line: int, offset: int) -> int:
        """A marker's offset into its line as the platform counts it."""
        size = self.of(kind, line)
        if self.platform == "mac" and offset > size:
            return size - _EMU_PER_POINT // 2
        return offset


def _old_line(edit: Edit, new: int) -> int | None:
    """The 0-based line before the edit now at ``new``; ``None`` for an inserted one."""
    v = new + 1
    if v < edit.at:
        return new
    if edit.count > 0:
        return None if v < edit.at + edit.count else new - edit.count
    return new - edit.count


def _walk(edit: Edit, sizes: Sizes, line: int, offset: int, length: int) -> tuple[int, int]:
    """The marker ``length`` EMU past (``line``, ``offset``) after the edit, through the sizes.

    An inserted line takes the size of the line before it (not captured).
    """
    last = (MAX_ROW if edit.kind == "rows" else MAX_COL) - 1
    left = offset + length
    while line < last:
        old = _old_line(edit, line)
        if old is None:
            old = (_old_line(edit, edit.at - 2) if edit.at > 1 else 0) or 0
        size = sizes.of(edit.kind, old)
        if left < size:
            break
        left -= size
        line += 1
    return line, left


def _length(sizes: Sizes, kind: str, start: tuple[int, int], end: tuple[int, int]) -> int:
    """The EMU from one marker to another along ``kind``, before the edit."""
    (a, ao), (b, bo) = start, end
    ao, bo = sizes.offset(kind, a, ao), sizes.offset(kind, b, bo)
    return sum(sizes.of(kind, k) for k in range(a, b)) - ao + bo


def edit_drawing(xml_bytes: bytes, edit: Edit, *, sizes: Sizes | None = None) -> bytes:
    """The edited sheet's drawing part after ``edit``: each anchor as its kind and ``editAs`` say.

    Captured: a two-cell anchor (``editAs`` omitted or ``twoCell``) moves and resizes, each marker
    on its own; ``editAs="oneCell"`` and a one-cell anchor move with their ``from`` marker, keeping
    their size: with ``sizes`` (the sheet's before the edit, on the platform viewing it:
    ``xlrecalc._sheet_sizes.sheet_sizes``) the ``to`` marker is placed that many EMU on through
    the lines' sizes after it, as that platform's Excel places it; without, lines are counted
    alike. ``editAs="absolute"`` and an absolute anchor stay. Cells shifted across a span move no
    anchor (captured on spans clear of them).
    """
    if edit.kind not in ("rows", "columns") or edit.span is not None or edit.count == 0:
        return xml_bytes
    line, off = ("row", "rowOff") if edit.kind == "rows" else ("col", "colOff")
    marker = re.compile(
        rf"(<((?:\w+:)?)(from|to)>.*?<\2{line}>)(\d+)(</\2{line}>.*?<\2{off}>)(-?\d+)(</\2{off}>)",
        re.S,
    )

    other, other_off = ("col", "colOff") if edit.kind == "rows" else ("row", "rowOff")
    across = re.compile(
        rf"(<((?:\w+:)?)(from|to)>.*?<\2{other}>)(\d+)(</\2{other}>.*?<\2{other_off}>)(-?\d+)"
        rf"(</\2{other_off}>)",
        re.S,
    )
    still = Edit("columns" if edit.kind == "rows" else "rows", edit.sheet, MAX_ROW + 1, 0)

    def anchor(m: re.Match[str]) -> str:
        kind, body = m.group(2), m.group(4)
        mode = _attr(m.group(3), "editAs") or "twoCell"
        if kind == "absoluteAnchor" or mode == "absolute":
            return m.group(0)
        marks = {x.group(3): (int(x.group(4)), int(x.group(6))) for x in marker.finditer(body)}
        if "from" not in marks:
            return m.group(0)
        new = {"from": _marker_after(edit, *marks["from"])}
        if "to" in marks:
            if kind == "twoCellAnchor" and mode == "twoCell":
                new["to"] = _marker_after(edit, *marks["to"])
            elif sizes is not None:  # its size kept, through the lines' sizes (captured)
                length = _length(sizes, edit.kind, marks["from"], marks["to"])
                new["to"] = _walk(edit, sizes, *new["from"], length)
            else:
                (f0, fo0), (f1, fo1), (t0, to0) = marks["from"], new["from"], marks["to"]
                new["to"] = (f1 + t0 - f0, max(0, to0 + fo1 - fo0))

        def place(x: re.Match[str]) -> str:
            v, o = new[x.group(3)]
            return f"{x.group(1)}{v}{x.group(5)}{o}{x.group(7)}"

        body = marker.sub(place, body)
        if (
            sizes is not None
            and "to" in marks
            and not (kind == "twoCellAnchor" and mode == "twoCell")
        ):
            # Excel for Windows places a oneCell anchor's other axis again too, a marker on a
            # line's end moving to the next line's start (captured)
            ends = {x.group(3): (int(x.group(4)), int(x.group(6))) for x in across.finditer(body)}
            if {"from", "to"} <= ends.keys():
                length = _length(sizes, still.kind, ends["from"], ends["to"])
                again = {"to": _walk(still, sizes, *ends["from"], length)}

                def put(x: re.Match[str]) -> str:
                    if x.group(3) not in again:
                        return x.group(0)
                    v, o = again[x.group(3)]
                    return f"{x.group(1)}{v}{x.group(5)}{o}{x.group(7)}"

                body = across.sub(put, body)
        return m.group(0)[: m.start(4) - m.start()] + body + m.group(0)[m.end(4) - m.start() :]

    return _ANCHOR.sub(anchor, xml_bytes.decode("utf-8")).encode("utf-8")


def edit_chart(xml_bytes: bytes, edit: Edit) -> bytes:
    """A chart part after ``edit``, on any sheet: its series formulas moved.

    Each ``<c:f>``, and the ``c15`` ranges of filtered series, moved as references, which always
    name their sheet.

    Captured: rows and columns, renames (quoted as the name needs) and a deleted sheet's
    ``#REF!``. Not reproduced: on a deleted sheet Excel also files a series' categories under a
    filtered extension and rewrites its caches.
    """
    xml = xml_bytes.decode("utf-8")

    def moved(m: re.Match[str]) -> str:
        text = _unescape(m.group(3))
        new = move(text, edit, host=None, legacy=False) if text else text
        return m.group(0) if new == text else f"{m.group(1)}{_escape(new)}{m.group(4)}"

    xml = re.sub(r"(<((?:\w+:)?f)>)(.*?)(</\2>)", moved, xml, flags=re.S)
    xml = re.sub(r"(<((?:\w+:)?sqref)>)(.*?)(</\2>)", moved, xml, flags=re.S)
    return xml.encode("utf-8")


def edit_comments(xml_bytes: bytes, edit: Edit) -> bytes:
    """The edited sheet's comments part (notes) after ``edit``.

    Each note moves with its cell, shifted cells included, and goes with it (captured). Threaded
    comments: :func:`edit_threaded_comments`.
    """
    if edit.kind not in ("rows", "columns"):
        return xml_bytes

    def comment(m: re.Match[str]) -> str:
        r, c = _pos(m.group(3))
        new = _cell_after(edit, r, c)
        if new is None:
            return ""
        return m.group(0).replace(m.group(2), f'ref="{_letters(new[1])}{new[0]}"', 1)

    xml = re.sub(
        r'<((?:\w+:)?)comment\b[^>]*?(ref="([A-Z]+\d+)")[^>]*?(?:/>|>.*?</\1comment>)',
        comment,
        xml_bytes.decode("utf-8"),
        flags=re.S,
    )
    return xml.encode("utf-8")


def edit_vml(xml_bytes: bytes, edit: Edit) -> bytes:
    """The edited sheet's legacy drawing (VML) after ``edit``.

    Each note's shape follows its cell (``Row``, ``Column``) and its box moves as far as the cell,
    its size kept, stopping at the grid's top or left edge (captured); a deleted cell's shape goes.
    Other shapes are kept.
    """
    if edit.kind not in ("rows", "columns"):
        return xml_bytes

    def shape(m: re.Match[str]) -> str:
        whole = m.group(0)
        client = re.search(r'<(\w+):ClientData\b[^>]*?ObjectType="Note"', whole)
        if client is None:
            return whole
        x = client.group(1)
        row = re.search(rf"<{x}:Row>(\d+)</{x}:Row>", whole)
        col = re.search(rf"<{x}:Column>(\d+)</{x}:Column>", whole)
        if row is None or col is None:
            return whole
        r, c = int(row.group(1)) + 1, int(col.group(1)) + 1
        new = _cell_after(edit, r, c)
        if new is None:
            return ""
        dr, dc = new[0] - r, new[1] - c
        whole = re.sub(rf"<{x}:Row>\d+<", f"<{x}:Row>{new[0] - 1}<", whole, count=1)
        whole = re.sub(rf"<{x}:Column>\d+<", f"<{x}:Column>{new[1] - 1}<", whole, count=1)

        def box(b: re.Match[str]) -> str:
            v = [int(p) for p in b.group(2).split(",")]
            if len(v) != 8:
                return b.group(0)
            sr = max(dr, -min(v[2], v[6]))
            sc = max(dc, -min(v[0], v[4]))
            v[0], v[4], v[2], v[6] = v[0] + sc, v[4] + sc, v[2] + sr, v[6] + sr
            return f"{b.group(1)}{', '.join(map(str, v))}{b.group(3)}"

        return re.sub(rf"(<{x}:Anchor>\s*)([^<]*?)(\s*</{x}:Anchor>)", box, whole, count=1)

    xml = re.sub(r"<(\w+):shape\b.*?</\1:shape>", shape, xml_bytes.decode("utf-8"), flags=re.S)
    return xml.encode("utf-8")


def edit_pivot_cache(xml_bytes: bytes, edit: Edit) -> bytes:
    """A pivot cache definition after ``edit``: its worksheet source moved, on any sheet.

    Captured: the source range moves as a reference when its sheet is edited (it grows with rows
    or columns inserted inside it, not past its end, and shrinks with deletions); a rename
    renames its sheet; a deleted sheet's source is left naming it. A source given by a defined
    name follows the name (``edit_workbook``).
    """
    xml = xml_bytes.decode("utf-8")

    def source(m: re.Match[str]) -> str:
        attrs = m.group(2)
        ref, where = _attr(attrs, "ref"), _attr(attrs, "sheet")
        if ref is None or where is None:
            return m.group(0)
        if _unescape(where).casefold() != edit.sheet.casefold():
            return m.group(0)
        if edit.kind == "rename":
            name = _escape(edit.name).replace('"', "&quot;")
            return f"<{m.group(1)}worksheetSource{_set_attr(attrs, 'sheet', name)}"
        if edit.kind not in ("rows", "columns"):
            return m.group(0)
        new = _area(ref, edit, edit.sheet)  # not captured: a source wholly deleted is kept
        return f"<{m.group(1)}worksheetSource{_set_attr(attrs, 'ref', new or ref)}"

    xml = re.sub(r"<((?:\w+:)?)worksheetSource\b([^>/]*)", source, xml)
    return xml.encode("utf-8")


def edit_threaded_comments(xml_bytes: bytes, edit: Edit) -> bytes:
    """The edited sheet's threaded comments after ``edit``.

    Each moves with its cell, shifted cells included, and goes with it, replies too (captured;
    the note Excel keeps beside each follows :func:`edit_comments`).
    """
    if edit.kind not in ("rows", "columns"):
        return xml_bytes

    def comment(m: re.Match[str]) -> str:
        r, c = _pos(m.group(3))
        new = _cell_after(edit, r, c)
        if new is None:
            return ""
        return m.group(0).replace(m.group(2), f'ref="{_letters(new[1])}{new[0]}"', 1)

    xml = re.sub(
        r'<((?:\w+:)?)threadedComment\b[^>]*?(ref="([A-Z]+\d+)")[^>]*?(?:/>|>.*?</\1threadedComment>)',
        comment,
        xml_bytes.decode("utf-8"),
        flags=re.S,
    )
    return xml.encode("utf-8")


def _pivot_place(xml: bytes) -> str | None:
    m = re.search(r'<(?:\w+:)?location\b[^>]*?\bref="([^"]*)"', xml.decode("utf-8"))
    return m.group(1) if m else None


def edit_pivot_table(xml_bytes: bytes, edit: Edit) -> bytes:
    """A pivot table on the edited sheet after ``edit``: its place moved as a reference.

    Captured: rows or columns inserted or deleted above or before it move it; edits beside and
    below it leave it. An edit through it is not made (:func:`refusal`).
    """
    if edit.kind not in ("rows", "columns") or edit.span is not None:
        return xml_bytes
    xml = xml_bytes.decode("utf-8")

    def place(m: re.Match[str]) -> str:
        new = _area(m.group(2), edit, edit.sheet)
        return f'{m.group(1)}{new or m.group(2)}"'

    xml = re.sub(r'(<(?:\w+:)?location\b[^>]*?\bref=")([^"]*)"', place, xml, count=1)
    return xml.encode("utf-8")
