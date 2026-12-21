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

import functools
import re
from collections.abc import Callable, Collection, Iterable, Iterator, Mapping, Sequence
from dataclasses import dataclass, replace

from xlrecalc._grammar._mover import (
    MAX_COL,
    MAX_ROW,
    TABLE_EDITS,
    Edit,
    copied,
    inside,
    move,
    point,
    span,
)
from xlrecalc._grammar._structured import TableInfo, qualify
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
    "names_read",
    "refusal",
]

_ROW = re.compile(r"<row\b([^>]*?)(/>|>(.*?)</row>)", re.S)
_CELLS = re.compile(r"<c\b([^>]*?)(/>|>(.*?)</c>)", re.S)
_F = re.compile(r"<f\b([^>]*?)(/>|>(.*?)</f>)", re.S)
_ATTR = r'\b{}="([^"]*)"'
_REF = re.compile(r"([A-Z]{1,3})(\d+)")


# Every code ``refusal`` can return (``structure.Refusal``), with what it refuses (``rows.``,
# ``columns.`` and ``cells.``: rows or columns inserted or deleted, cells shifted; ``auto_filter``
# and ``table`` come only with cells shifted, ``table_header`` only with rows deleted): the docs and
# the changelog name each one (tools/doc_check.py), and tests/test_structure_codes.py keeps the
# list whole against the codes this module returns.
CODES: dict[str, str] = {
    "rows.legacy_array": "through part of a legacy array formula",
    "rows.off_grid": "pushing cells with content past the last row or column",
    "rows.pivot_table": "through a pivot table, not all of it",
    "rows.table_header": "rows deleted through a table's header but not the whole table",
    "columns.legacy_array": "through part of a legacy array formula",
    "columns.off_grid": "pushing cells with content past the last row or column",
    "columns.pivot_table": "through a pivot table, not all of it",
    "cells.legacy_array": "through part of a legacy array formula",
    "cells.off_grid": "pushing cells with content past the last row or column",
    "cells.auto_filter": "cells shifted through the sheet's auto filter",
    "cells.pivot_table": "through a pivot table, not all of it",
    "cells.table": "cells shifted partly outside a table",
    "range.merged": "a copy onto, or a move of, part of a merge",
    "range.legacy_array": "a copy onto, or a move of, part of a legacy array",
    "range.off_grid": "a copy's or move's target past the grid",
    "copy.table": "a copied block holding a table, or a copied sheet with tables",
    "copy.table_growth": "a paste onto or beside a table, which Excel grows",
    "copy.pivot_table": "a copied sheet with pivot tables",
    "copy.threaded_comments": "a thread copied with cells or a sheet, or moved to another sheet",
    "copy.hyperlink": "a hyperlink to a file or address going to another sheet",
    "copy.drawing": "a drawing anchored in the cells, copied or moved to another sheet",
    "copy.conditional_format": "a conditional format or validation left reading another sheet",
    "sort.merged": "a merge meeting the sorted range",
    "sort.array": "an array formula in the sorted range",
    "table.name_invalid": "a table's new name Excel does not take",
    "table.name_taken": "a table's new name already taken",
    "table.column_taken": "a column's new name another column has",
    "table.column_empty": "a column's new name empty",
}


@functools.lru_cache(maxsize=256)
def _attr_pattern(name: str) -> re.Pattern[str]:
    """``_ATTR`` for ``name``, compiled once: a sheet's edit reads attributes millions of times."""
    return re.compile(_ATTR.format(name))


def _attr(attrs: str, name: str) -> str | None:
    m = _attr_pattern(name).search(attrs)
    return m.group(1) if m else None


def _set_attr(attrs: str, name: str, value: str | None) -> str:
    if value is None:
        return re.sub(r"\s+" + name + r'="[^"]*"', "", attrs)
    if _attr(attrs, name) is None:
        return f'{attrs} {name}="{value}"'
    return _attr_pattern(name).sub(lambda _: f'{name}="{value}"', attrs, count=1)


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
    if m is None:
        raise ValueError(f"not a cell's address: {ref!r}")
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


def _placer(edit: Edit) -> Callable[[int, int], tuple[int, int] | None]:
    """Where a cell of the edited sheet goes.

    :func:`_cell_after`, or for a sort, a cell inside the box goes to the line its own lands on
    (a note, a thread, a link of one line).
    """
    if edit.kind != "sort":
        return lambda r, c: _cell_after(edit, r, c)
    assert edit.box is not None
    box, across = edit.box, edit.across
    landing = {old: new for new, old in enumerate(edit.order)}

    def place(r: int, c: int) -> tuple[int, int] | None:
        if not inside(box, r, c):
            return r, c
        if across:
            return r, box[1] + landing[c - box[1]]
        return box[0] + landing[r - box[0]], c

    return place


def _new_pos(edit: Edit, row: int, col: int, moves: bool) -> tuple[int, int] | None:
    """A cell's place on the edited sheet (``moves``) or another; ``None`` when deleted."""
    return _cell_after(edit, row, col) if moves else (row, col)


def _area(text: str, edit: Edit, sheet: str) -> str | None:
    """A range or cell of this sheet (``B12:C13``) moved; ``None`` when gone."""
    moved = move(text, edit, host=sheet, legacy=False)
    return None if "#REF!" in moved else moved


def refusal(
    edit: Edit,
    sheet_xml: bytes,
    tables: Sequence[bytes] = (),
    pivots: Sequence[bytes] = (),
    *,
    destination: bytes | None = None,
    destination_tables: Sequence[bytes] = (),
    threaded_comments: bytes | None = None,
    drawing: bytes | None = None,
    workbook: bytes | None = None,
    table_names: Sequence[str] = (),
    handled: Collection[str] = (),
) -> tuple[str, str] | None:
    """Why Excel makes no such edit on this sheet, as a code and a message; ``None`` if it makes it.

    The code is ``<lines>.<what>``: ``rows``, ``columns``, or ``cells`` for cells shifted across a
    span, then ``pivot_table``, ``table`` (cells shifted partly inside a table), ``auto_filter``
    (cells shifted through the sheet's auto filter), ``table_header``, ``legacy_array`` or
    ``off_grid``.

    ``tables`` are the sheet's table parts and ``pivots`` its pivot tables' parts. Captured: an
    insertion through a legacy array (not at its first row or column), through a pivot table, or
    one that pushes a cell with content off the grid is refused; a deletion of part of a legacy
    array, of rows through a pivot table, or of rows through a table's header row but not the
    whole table, is silently not made (Excel for Windows refuses the header's). Not captured: the
    legacy arrays' rule for columns, which follows the rows'.
    """
    if edit.kind in TABLE_EDITS:
        return _table_refusal(edit, tables, workbook, table_names)
    if edit.kind == "sort":
        return _sort_refusal(edit, sheet_xml)
    if edit.kind in ("copy", "move"):
        gaps = _paste_gap(
            edit, sheet_xml, tables, destination, destination_tables, threaded_comments, drawing
        )
        return _paste_refusal(edit, sheet_xml, destination) or next(
            (gap for gap in gaps if gap[0] not in handled), None
        )
    if edit.kind == "copy_sheet":
        if tables and "copy.table" not in handled:
            return "copy.table", "the sheet's tables are copied as new parts, not written here"
        if pivots and "copy.pivot_table" not in handled:
            return "copy.pivot_table", "the sheet's pivot tables are not copied here"
        if (
            threaded_comments is not None
            and "copy.threaded_comments" not in handled
            and re.search(r"<(?:\w+:)?threadedComment\b", threaded_comments.decode("utf-8"))
        ):
            return "copy.threaded_comments", "the sheet's threads are not copied here"
        return None
    if edit.kind not in ("rows", "columns"):
        return None
    rows = edit.kind == "rows"
    lines = "cells" if edit.span is not None else edit.kind
    for part in pivots:
        place = _pivot_place(part)
        found = _pivot_box(part)
        if place is None or found is None:
            continue
        r1, c1, r2, c2 = found
        lo, hi = (r1, r2) if rows else (c1, c2)
        side = (c1, c2) if rows else (r1, r2)  # cells shifted across a span: that span's lines
        if edit.span is not None and (edit.span[1] < side[0] or side[1] < edit.span[0]):
            continue
        end = edit.at - edit.count - 1 if edit.count < 0 else edit.at
        through = lo < edit.at <= hi or (edit.count < 0 and edit.at <= hi and lo <= end)
        if through and not _pivot_taken(found, edit):  # a whole one: Excel deletes it
            return f"{lines}.pivot_table", f"an edit through the pivot table at {place}"
    sheet_text = sheet_xml.decode("utf-8")
    sheet_filter = re.search(r'<autoFilter\b[^>]*?\bref="([^"]*)"', sheet_text)
    if edit.span is not None and sheet_filter is not None and ":" in sheet_filter.group(1):
        r1, c1, r2, c2 = _area_box(sheet_filter.group(1))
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
            meets = not (edit.span[1] < lo or hi < edit.span[0])
            if meets and edit.at <= (t.r2 if rows else t.c2) and _in_table(edit, t) is None:
                return f"{lines}.table", f"cells shifted through the table {t.name}"
        elif rows and edit.count < 0 and t.header and edit.at <= t.r1 <= end:
            if not (edit.at <= t.r1 and t.r2 <= end):
                return (
                    f"{lines}.table_header",
                    f"a deletion through the header row of the table {t.name}",
                )
    xml = sheet_xml.decode("utf-8")
    for r1, c1, r2, c2 in _legacy_arrays(xml):  # a dynamic array's spill is recomputed instead
        if (r1, c1) == (r2, c2):  # capture structure_spill: Excel makes such an edit
            continue
        array = _box_text((r1, c1, r2, c2))
        a, b = (r1, r2) if rows else (c1, c2)
        lo, hi = (c1, c2) if rows else (r1, r2)
        if edit.span is not None and (edit.span[1] < lo or hi < edit.span[0]):
            continue
        if edit.count > 0 and a < edit.at <= b:
            return f"{lines}.legacy_array", f"an insertion through the legacy array {array}"
        end = edit.at - edit.count - 1
        if edit.count < 0 and edit.at <= b and a <= end and not (edit.at <= a and b <= end):
            return f"{lines}.legacy_array", f"a deletion through part of the legacy array {array}"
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
    ref: str = ""


def _shared_groups(xml: str) -> dict[str, _Shared]:
    groups: dict[str, _Shared] = {}
    for m in _CELLS.finditer(xml):
        body = m.group(3) or ""
        f = _F.search(body)
        if f is None or _attr(f.group(1), "t") != "shared":
            continue
        si = _attr(f.group(1), "si")
        ref = _attr(m.group(1), "r")
        if si is None:
            raise ValueError("a shared formula without its index (si)")
        if ref is None:
            raise ValueError("a cell without its address (r)")
        pos = _pos(ref)
        if _attr(f.group(1), "ref") is not None:
            groups.setdefault(si, _Shared(pos, "", []))
            groups[si].master, groups[si].text = pos, _unescape(f.group(3) or "")
            groups[si].ref = _attr(f.group(1), "ref") or ""
        groups.setdefault(si, _Shared(pos, "", [])).members.append(pos)
    return groups


def _plan_shared(
    groups: dict[str, _Shared], edit: Edit, sheet: str, renumber: bool
) -> dict[tuple[int, int], str]:
    """Each shared member's new ``<f>`` element, by its old place."""
    out: dict[tuple[int, int], str] = {}
    if edit.kind in ("copy", "move"):
        for si, g in groups.items():
            out |= _plan_pasted(si, g, edit, sheet)
        return out
    for si, g in groups.items():
        moved: list[tuple[tuple[int, int], tuple[int, int], str]] = []
        for pos in sorted(g.members):
            new = _new_pos(edit, *pos, renumber)
            if new is None:
                continue
            own = translate(g.text, g.master[0] - 1, g.master[1] - 1, pos[0] - 1, pos[1] - 1)
            moved.append((pos, new, move(own, edit, host=sheet, cell=pos)))
        if not moved:
            continue
        if edit.kind in ("rows", "columns") and edit.span is not None:
            # captured (structure_edits, structure_paste, structure_shared): a member that cells
            # shifted across part of the sheet move, or whose references they change, is written
            # plainly, even when every member changes alike
            changed = [
                x
                for x in moved
                if x[0] != x[1]
                or x[2]
                != translate(g.text, g.master[0] - 1, g.master[1] - 1, x[0][0] - 1, x[0][1] - 1)
            ]
            for old, _, text in changed:
                out[old] = f"<f>{_escape(text)}</f>"
            moved = [x for x in moved if x not in changed]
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
        lead = next((old for old, _, _ in moved if old in keep), None)
        for old, _, text in moved:
            if old not in keep:
                out[old] = f"<f>{_escape(text)}</f>"
            elif old == lead:
                out[old] = f'<f t="shared" ref="{box}" si="{si}">{_escape(text)}</f>'
            else:
                out[old] = f'<f t="shared" si="{si}"/>'
    return out


def _own(g: _Shared, at: tuple[int, int]) -> str:
    """What a shared formula reads at a cell, a member's or one it is filled to."""
    r, c = at
    return translate(g.text, g.master[0] - 1, g.master[1] - 1, r - 1, c - 1)


def _joined(g: _Shared, edit: Edit) -> set[tuple[int, int]]:
    """Members a copy of the group's own cells is pasted over, which stay its members.

    Captured (``structure_shared``): they read what they did.
    """
    if edit.kind != "copy" or not _same(edit.sheet, edit.to_sheet) or edit.renames:
        return set()
    assert edit.box is not None
    held = set(g.members)
    inside_box = [pos for pos in g.members if inside(edit.box, *pos)]
    return {
        at for dr, dc in _tiles(edit) for r, c in inside_box if (at := (r + dr, c + dc)) in held
    }


def _plan_pasted(si: str, g: _Shared, edit: Edit, sheet: str) -> dict[tuple[int, int], str]:
    """What a copy or a move leaves of a shared formula on a sheet, by each member's old place.

    Captured (``structure_shared``, ``structure_copy``): the members pasted over go, those moved
    are written plainly, as is one whose references moved; the rest stay shared, the first of them
    holding the formula, under the range the group had. A group moved whole with all it reads
    stays one.
    """
    assert edit.box is not None
    if not g.text:
        return {}  # a group without its first cell, as a file may hold it: nothing to read
    members = sorted(g.members)
    leaving = {
        pos
        for pos in members
        if edit.kind == "move" and _same(sheet, edit.sheet) and inside(edit.box, *pos)
    }
    texts = {pos: move(_own(g, pos), edit, host=sheet, cell=pos) for pos in members}
    dr, dc = edit.offset
    top, left = members[0]
    if leaving == set(members) and all(
        texts[(r, c)] == _own(g, (r + dr, c + dc))
        and texts[(r, c)] == translate(texts[(top, left)], top - 1, left - 1, r - 1, c - 1)
        for r, c in members
    ):
        staying = members
    else:
        joined = _joined(g, edit)
        over = _same(sheet, edit.to_sheet)
        staying = [
            pos
            for pos in members
            if pos not in leaving
            and not (over and inside(edit.target, *pos) and pos not in joined)
            and texts[pos] == _own(g, pos)
        ]
    out = {pos: f"<f>{_escape(texts[pos])}</f>" for pos in members if pos not in staying}
    if staying:
        ref = g.ref or _bounds(staying)
        lead = f'<f t="shared" ref="{ref}" si="{si}">{_escape(texts[staying[0]])}</f>'
        out |= dict.fromkeys(staying, f'<f t="shared" si="{si}"/>') | {staying[0]: lead}
    return out


def _bounds(cells: Collection[tuple[int, int]]) -> str:
    rows, columns = [r for r, _ in cells], [c for _, c in cells]
    return _box_text((min(rows), min(columns), max(rows), max(columns)))


def _pasted_groups(
    groups: Mapping[str, _Shared], edit: Edit, first: int
) -> dict[tuple[int, int], str]:
    """The ``<f>`` of each copied member of a shared formula, by its place in the target.

    Captured (``structure_shared``): the copies of a group's cells are one new group, over every
    time the block is pasted. ``first``: the first group number free.
    """
    assert edit.box is not None
    out: dict[tuple[int, int], str] = {}
    for g in groups.values():
        if not g.text:
            continue
        joined = _joined(g, edit)
        taken = [pos for pos in g.members if inside(edit.box, *pos)]
        left = {
            at: _renamed(_own(g, at), edit)
            for dr, dc in _tiles(edit)
            for pos in taken
            if (at := (pos[0] + dr, pos[1] + dc)) not in joined
        }
        while left:  # past the grid's edge some read #REF!: a group of their own
            lead = min(left)
            alike = [
                at
                for at in sorted(left)
                if translate(left[lead], lead[0] - 1, lead[1] - 1, at[0] - 1, at[1] - 1) == left[at]
            ]
            ref, text = _bounds(alike), _escape(left[lead])
            out |= dict.fromkeys(alike, f'<f t="shared" si="{first}"/>')
            out[lead] = f'<f t="shared" ref="{ref}" si="{first}">{text}</f>'
            first += 1
            for at in alike:
                del left[at]
    return out


def _put_formula(record: str, formula: str) -> str:
    """A cell record with its ``<f>`` replaced."""
    return _F.sub(lambda _: formula, record, count=1)


def _formula(
    f_attrs: str,
    f_text: str | None,
    edit: Edit,
    sheet: str,
    cell: tuple[int, int],
    dynamic: bool = False,
) -> str | None:
    """A cell's ``<f>`` with its references moved, or ``None`` when unchanged.

    A dynamic array's formula has no implicit intersection: a range it loses is ``#REF!``, not
    ``_xlfn.SINGLE(#REF!)`` (xlcraft's capture ``overwrites``, both platforms).
    """
    text = _unescape(f_text or "")
    new_text = move(text, edit, host=sheet, cell=cell, legacy=not dynamic) if text else text
    ref = _attr(f_attrs, "ref")
    new_attrs = f_attrs
    if ref is not None:
        if dynamic and edit.span is not None and ":" in ref:
            # cells shifted through a spill leave its size: Excel recomputes the spill from the
            # formula, whose ranges the shift did not move (capture structure_spill); its anchor
            # moves as a cell
            r1, c1, r2, c2 = _area_box(ref)
            anchor = _area(_box_text((r1, c1, r1, c1)), edit, sheet)
            new_ref = None
            if anchor is not None:
                a, b, _, _ = _area_box(anchor)
                new_ref = _box_text((a, b, a + r2 - r1, b + c2 - c1))
        else:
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
    source: bytes | None = None,
    notes: bytes | None = None,
    sizes: Sizes | None = None,
) -> bytes:
    """A sheet's XML after ``edit``; ``edited`` when the edit is on this sheet (``sheet``).

    On the edited sheet, cells move (whole rows or columns renumbered, or cells shifted across a
    span), with merges and hyperlinks; on every sheet, formulas move.
    ``cells`` are set afterwards (:func:`effective_edit`'s): a text written, or ``None`` emptied.
    For a sheet's copy, ``sheet`` the copy's name and ``xml_bytes`` the source sheet's XML: the
    copy's part (:func:`_sheet_copy`).
    """
    if edit.kind == "copy_sheet" and _same(sheet, edit.name):
        return _sheet_copy(xml_bytes, edit)
    if edit.kind == "sort":
        return _sorted_sheet(xml_bytes, edit) if edited else xml_bytes
    xml = xml_bytes.decode("utf-8")
    before = xml
    paste = edit.kind in ("copy", "move") and (
        _same(sheet, edit.sheet) or _same(sheet, edit.to_sheet)
    )
    moves = edited and edit.kind in ("rows", "columns")
    renumber = moves and edit.span is None
    # rows that hold a note after cells shifted across a span keep, or get, a record (captured,
    # structure_notes)
    noted: set[int] = set()
    if notes is not None and moves and not renumber:
        for ref in re.findall(r'<(?:\w+:)?comment\b[^>]*?\bref="([A-Z]+\d+)"', notes.decode()):
            new_place = _cell_after(edit, *_pos(ref))
            if new_place is not None:
                noted.add(new_place[0])
    shared = _plan_shared(_shared_groups(xml), edit, sheet, moves)
    # The cells a cut merge covered, but its first: Excel keeps no record of an empty one
    # (capture structure_rows)
    covered: set[tuple[int, int]] = set()
    if moves:
        for area in re.findall(r'<mergeCell ref="([^"]*)"', xml):
            if ":" in area and _cut(area, edit):
                r1, c1, r2, c2 = _area_box(area)
                covered |= {(r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)}
                covered.discard((r1, c1))

    def cell(m: re.Match[str]) -> str:
        attrs, body = m.group(1), m.group(3)
        ref = _attr(attrs, "r")
        if ref is None:
            raise ValueError("a cell without its address (r)")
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
                    dynamic = _attr(f.group(1), "t") == "array" and _attr(attrs, "cm") is not None
                    replacement = _formula(f.group(1), f.group(3), edit, sheet, old, dynamic)
                if replacement is not None:
                    body = body[: f.start()] + replacement + body[f.end() :]
            return f"<c{attrs}>{body}</c>"
        return f"<c{attrs}/>"

    def row(m: re.Match[str]) -> str:
        attrs, body = m.group(1), m.group(3)
        number = _attr(attrs, "r")
        if number is None or not number.isdigit():
            raise ValueError(f"a row without its number (r): {number!r}")
        r = int(number)
        if renumber and edit.kind == "rows":
            new = point(edit.at, edit.count, MAX_ROW, r)
            if new is None:
                return ""
            attrs = _set_attr(attrs, "r", str(new))
            if r == edit.at - 1 and edit.count > 0 and _attr(attrs, "customHeight") == "1":
                # captured (structure_notes): rows inserted take the custom height of the row
                # above them
                made = _set_attr(_set_attr(attrs, "spans", None), "r", None)
                keep = "".join(
                    f' {k}="{v}"'
                    for k in ("ht", "customHeight", "x14ac:dyDescent")
                    if (v := _attr(made, k)) is not None
                )
                grown = "".join(f'<row r="{r + k}"{keep}/>' for k in range(1, edit.count + 1))
                whole = f"<row{attrs}/>" if body is None else None
                if whole is not None:
                    return whole + grown
                return f"<row{attrs}>{_CELLS.sub(cell, body)}</row>{grown}"
        elif renumber:
            attrs = _set_attr(attrs, "spans", None)  # the columns it spans have moved
        if body is None:
            return f"<row{attrs}/>"
        new_body = _CELLS.sub(cell, body)
        # a row the edit emptied, with nothing else to keep, goes (structure_rows)
        emptied = moves and _CELLS.search(body) and not _CELLS.search(new_body)
        if emptied and _plain(attrs) and (renumber or int(_attr(attrs, "r") or 0) not in noted):
            return ""
        return f"<row{attrs}>{new_body}</row>" if new_body.strip() else f"<row{attrs}/>"

    xml = _ROW.sub(row, xml)
    if paste:
        text = None if source is None else source.decode("utf-8")
        xml = _paste_cells(xml, edit, sheet, text, before, shared)
        xml = _paste_merges(xml, edit, sheet, text)
        xml = _paste_links(xml, edit, sheet, text)
        xml = _paste_formats(xml, edit, sheet, text, before)
        xml = _paste_sparklines(xml, edit, sheet, before if text is None else text)
        box = _box(xml)
        if box is not None:
            xml = re.sub(r'<dimension ref="[^"]*"', f'<dimension ref="{box}"', xml, count=1)
        return xml.encode("utf-8")
    if moves and not renumber:
        xml = _regather(xml, noted)
    xml = _formats(xml, edit, sheet, moves)
    xml = _sparklines(xml, edit, sheet, moves)
    if moves:
        xml = _cell_ranges(xml, edit, sheet)
        xml = _sort_state(xml, edit, sheet)
        xml = _sheet_objects(xml, edit, sizes)
    if cells:
        xml = _set_cells(xml, cells)
    if edited and edit.fills:
        xml = _set_cells(xml, {f"{_letters(c)}{r}": _Formula(text) for r, c, text in edit.fills})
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
        # custom views keep their own breaks and filters (captured, structure_views)
        views = re.search(r"<customSheetViews\b.*?</customSheetViews>", xml, re.S)
        held = views.group(0) if views else ""
        if views:
            xml = xml[: views.start()] + "\0views\0" + xml[views.end() :]
        xml = _sheet_filter(xml, edit, sheet)
        xml = _breaks(xml, edit)
        xml = _frozen(xml, edit)
        xml = xml.replace("\0views\0", held, 1)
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


def _regather(xml: str, noted: set[int] | None = None) -> str:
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
    noted = noted or set()
    for r in sorted(rows.keys() | found.keys() | noted):
        attrs = rows.get(r, f' r="{r}"{made}')
        if r in held and r not in found and _plain(attrs) and r not in noted:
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
    """The cell a rule's formulas are measured from: the top left of all its ranges together.

    In whatever order they stand (capture ``structure_rules``).
    """
    corners = [_pos(x) for area in sqref.split() for x in area.split(":")]
    return min(r for r, _ in corners), min(c for _, c in corners)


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
    old: str,
    formulas: list[str],
    edit: Edit,
    sheet: str,
    moves: bool,
    place: Callable[[int, int], tuple[int, int] | None] | None = None,
    follows: bool = False,
) -> list[tuple[str, list[str]]] | None:
    """A rule's cells after the edit, grouped by what their formulas read, as Excel splits a rule.

    ``place``: where a copy or a move puts each cell. A moved cell's formulas go on reading what
    they read, as a moved formula does. Of a cell that stays, a validation's (``follows``) follow
    the cells they read when those move, and a conditional format's do so only where the reference
    is absolute (capture ``structure_rules``).

    Each group: its ranges, and its formulas measured from its top-left. ``None`` past the cap.
    """
    cells = _cells_of(old)
    if len(cells) > _REGROUP_CAP:
        return None
    r0, c0 = _top_left(old)
    groups: dict[tuple[str, ...], tuple[tuple[int, int], list[str]]] = {}
    placed: dict[tuple[int, int], tuple[str, ...]] = {}  # each cell's key in ``groups``
    for r, c in cells:
        new = place(r, c) if place is not None else _cell_after(edit, r, c) if moves else (r, c)
        if new is None:
            continue
        own = [translate(f, r0 - 1, c0 - 1, r - 1, c - 1) for f in formulas]
        if place is not None:  # a copy or move: relative parts follow the cell (captured)
            carried = edit.kind == "move" and _same(edit.sheet, edit.to_sheet) and new != (r, c)
            if not carried:
                own = [translate(f, r - 1, c - 1, new[0] - 1, new[1] - 1) for f in own]
            fixed = not (carried or follows)
            moved = [move(f, edit, host=sheet, legacy=False, absolute_only=fixed) for f in own]
        else:
            moved = [move(f, edit, host=sheet, legacy=False) for f in own]
        placed[new] = _same_reading(groups, new, moved)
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
    found: dict[tuple[str, ...], set[tuple[int, int]]] = {}
    for pos, key in placed.items():
        found.setdefault(key, set()).add(pos)
    out = []
    for key, members in found.items():
        top = min(r for r, _ in members), min(c for _, c in members)
        (r, c), texts = groups[key]
        out.append(
            (
                _rectangles(members),
                [translate(f, r - 1, c - 1, top[0] - 1, top[1] - 1) for f in texts],
            )
        )
    return out


_MIDDLE = (524_288, 8_192)  # a cell with as much of the grid above and left of it as not


def _same_reading(
    groups: dict[tuple[str, ...], tuple[tuple[int, int], list[str]]],
    cell: tuple[int, int],
    formulas: list[str],
) -> tuple[str, ...]:
    """The key in ``groups`` of the cells whose formulas read alike, ``cell`` the first or not.

    The key is the formulas as the grid's middle cell would hold them, where a reference left of
    the cell or above it is still on the grid, as it is not from ``A1``. A reference half the grid
    away falls off it there too: such formulas are compared with each group's own.
    """
    r, c = cell
    key = tuple(translate(f, r - 1, c - 1, *_MIDDLE) for f in formulas)
    if any(k.count("#REF!") > f.count("#REF!") for k, f in zip(key, formulas, strict=True)):
        for other, ((r0, c0), texts) in groups.items():
            if [translate(f, r0 - 1, c0 - 1, r - 1, c - 1) for f in texts] == formulas:
                return other
        key = (*formulas, f"{r},{c}")
    groups.setdefault(key, (cell, formulas))
    return key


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
        old = _attr(m.group(2), "sqref")
        return rewritten(m.group(0), old, 'sqref="{}"') if old else m.group(0)

    xml = re.sub(_RULE, plain, xml, flags=re.S)

    def x14(m: re.Match[str]) -> str:
        cells = re.search(r"<xm:sqref>([^<]+)</xm:sqref>", m.group(0))
        if cells is None:
            return m.group(0)
        return rewritten(m.group(0), cells.group(1), "<xm:sqref>{}</xm:sqref>")

    # each element by itself: one may have no cells (``_RULE``)
    xml = re.sub(
        r"<x14:(conditionalFormatting|dataValidation)\b[^>]*>.*?</x14:\1>", x14, xml, flags=re.S
    )
    xml = re.sub(r'<dataValidations count="\d+"\s*>\s*</dataValidations>', "", xml)
    return xml


def edit_workbook(
    xml_bytes: bytes,
    edit: Edit,
    relationship: str | None = None,
    names_in_use: Collection[str] | None = None,
) -> bytes:
    """``workbook.xml`` after ``edit``: defined names moved, a sheet renamed, removed or copied.

    A deleted sheet's local names (not its print names) become the workbook's: every one with
    ``names_in_use`` ``None``, otherwise those in it or read by a name that stays (capture
    ``structure_names``).
    """
    if edit.kind == "copy_sheet":
        if relationship is None:
            raise ValueError("a sheet's copy needs the relationship id of its part")
        return _copy_sheet_book(xml_bytes.decode("utf-8"), edit, relationship).encode("utf-8")
    xml = xml_bytes.decode("utf-8")
    sheets = [_unescape(n) for n in re.findall(r'<sheet\b[^>]*?\bname="([^"]*)"', xml)]
    gone = (
        next((k for k, s in enumerate(sheets) if s.casefold() == edit.sheet.casefold()), None)
        if edit.kind == "delete_sheet"
        else None
    )

    kept = (
        None
        if gone is None or names_in_use is None
        else _names_kept(xml, gone, sheets[gone], names_in_use)
    )

    def name(m: re.Match[str]) -> str:
        attrs, text = m.group(1), _unescape(m.group(2))
        local = _attr(attrs, "localSheetId")
        if gone is not None and local is not None:
            k = int(local)
            if k == gone:
                own = _attr(attrs, "name") or ""
                if own.startswith("_xlnm.") or (kept is not None and own.casefold() not in kept):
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


_SHEET_FORMULAS = re.compile(
    r"<((?:\w+:)?(?:f|formula[12]?))\b[^>]*?(?<!/)>([^<]*)</\1>"
)  # a cell's, a rule's, a validation's, an extension's (x14's xm:f)


def _prefix_sheet(prefix: str) -> str | None:
    """The one sheet a prefix (``X!``, ``'My X'!``) names, casefolded; ``None`` for any other."""
    text = prefix[:-1]
    if text.startswith("'") and text.endswith("'") and len(text) > 1:
        text = text[1:-1].replace("''", "'")
    elif text.startswith("["):
        return None
    return None if ":" in text or text.startswith("[") else text.casefold()


def _names_through(text: str, sheet: str, *, bare: bool = False) -> Iterator[str]:
    """The names ``text`` reads as ``sheet!name``, as written; ``bare``: unqualified ones too."""
    from xlrecalc._grammar._tokens import Kind, tokenize

    want = sheet.casefold()
    before = None
    for t in tokenize(text):
        if t.kind is Kind.NAME:
            if before is not None and before.kind is Kind.PREFIX:
                if _prefix_sheet(before.text) == want:
                    yield t.text
            elif bare:
                yield t.text
        before = t


def names_read(xml_bytes: bytes, sheet: str) -> set[str]:
    """The defined names a worksheet's formulas read as ``sheet!name``, as written.

    Read: every cell's formula (a shared formula's first cell holds its text), conditional format
    rules and data validations, the extensions' as well. ``sheet`` is another sheet's name; the
    names are those local to it that the formulas read.
    """
    want = sheet.casefold()
    out: set[str] = set()
    for m in _SHEET_FORMULAS.finditer(xml_bytes.decode("utf-8")):
        text = _unescape(m.group(2))
        if want in text.casefold():
            out.update(_names_through(text, sheet))
    return out


def _names_kept(xml: str, gone: int, sheet: str, names_in_use: Collection[str]) -> set[str]:
    """The deleted sheet's local names that stay as the workbook's, casefolded.

    Those in ``names_in_use`` (read by formulas left in the workbook), and those another name that
    stays reads: a name of another scope reading ``sheet!name``, or a kept local name of the sheet
    reading ``name`` or ``sheet!name``.
    """
    own: dict[str, str] = {}
    reading: set[str] = {n.casefold() for n in names_in_use}
    for m in re.finditer(r"<definedName\b([^>]*)>(.*?)</definedName>", xml, re.S):
        attrs, text = m.group(1), _unescape(m.group(2))
        name = _attr(attrs, "name") or ""
        if _attr(attrs, "localSheetId") == str(gone):
            if not name.startswith("_xlnm."):
                own[name.casefold()] = text
        elif sheet.casefold() in text.casefold():
            reading.update(n.casefold() for n in _names_through(text, sheet))
    kept: set[str] = set()
    todo = list(reading)
    while todo:
        n = todo.pop()
        if n in kept or n not in own:
            continue
        kept.add(n)
        todo.extend(r.casefold() for r in _names_through(own[n], sheet, bare=True))
    return kept


@dataclass(frozen=True)
class _Formula:
    """A formula a cell is given (file form), without a value: it is computed when next read.

    ``attrs`` are its ``<f>`` element's (a shared formula's); a member of a shared formula has no
    text.
    """

    text: str
    attrs: str = ""

    def element(self) -> str:
        if not self.text:
            return f"<f{self.attrs}/>"
        return f"<f{self.attrs}>{_escape(self.text)}</f>"


def _content(ref: str, value: str | _Formula) -> str:
    if isinstance(value, _Formula):
        return f'<c r="{ref}">{value.element()}</c>'
    return f'<c r="{ref}" t="inlineStr"><is><t>{_escape(value)}</t></is></c>'


def _released(xml: str, cells: Collection[tuple[int, int]]) -> str:
    """``xml`` where no shared formula rests on one of ``cells``, about to be written over.

    The next cell of the group holds the formula, as after a paste (capture ``structure_shared``).
    """
    heads: dict[tuple[int, int], str] = {}
    for si, g in _shared_groups(xml).items():
        left = sorted(set(g.members) - set(cells))
        if g.text and g.master in cells and left:
            text, ref = _escape(_own(g, left[0])), g.ref or _bounds(left)
            heads[left[0]] = f'<f t="shared" ref="{ref}" si="{si}">{text}</f>'
    if not heads:
        return xml

    def cell(m: re.Match[str]) -> str:
        made = heads.get(_pos(_attr(m.group(1), "r") or "A1"))
        return m.group(0) if made is None else _put_formula(m.group(0), made)

    return _CELLS.sub(cell, xml)


def _set_cells(xml: str, cells: Mapping[str, str | _Formula | None]) -> str:
    """Cells emptied or given a text or a formula.

    ``None`` empties a cell (value, formula and type gone, style kept); a text is written inline,
    a formula without a value; a new cell takes the style of the cell before it in its row.
    """
    todo = dict(cells)
    xml = _released(xml, {_pos(ref) for ref in cells})

    def cell(m: re.Match[str]) -> str:
        ref = _attr(m.group(1), "r")
        if ref not in todo:
            return m.group(0)
        text = todo.pop(ref)
        attrs = _set_attr(m.group(1), "t", None)
        if text is None:
            return f"<c{attrs}/>"
        if isinstance(text, _Formula):
            return f"<c{attrs}>{text.element()}</c>"
        return f"<c{_set_attr(attrs, 't', 'inlineStr')}><is><t>{_escape(text)}</t></is></c>"

    xml = _CELLS.sub(cell, xml)
    for ref, text in sorted(todo.items(), key=lambda kv: _pos(kv[0])):
        if text is None:
            continue
        r, c = _pos(ref)
        new = _content(ref, text)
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
    if m is None:
        raise ValueError("not a table part")
    attrs = m.group(1)
    r1, c1, r2, c2 = _area_box(_attr(attrs, "ref") or "")
    names = re.findall(r'<(?:\w+:)?tableColumn\b[^>]*?\sname="([^"]*)"', xml)
    return _Table(
        _unescape(_attr(attrs, "displayName") or ""),
        r1,
        c1,
        r2,
        c2,
        int(_attr(attrs, "headerRowCount") or 1),
        int(_attr(attrs, "totalsRowCount") or 0),
        [_xdecode(_unescape(n)) for n in names],
    )


def _xdecode(text: str) -> str:
    """A name as a part stores it, its ``_xHHHH_`` escapes decoded (a line break is ``_x000a_``)."""
    return re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m.group(1), 16)), text)


def _xencode(text: str) -> str:
    """A name as a part stores it: control characters, and text read as an escape, escaped."""
    text = re.sub(r"_(x[0-9A-Fa-f]{4}_)", r"_x005F_\1", text)
    return re.sub(r"[\x00-\x1f]", lambda m: f"_x{ord(m.group(0)):04x}_", text)


def _attr_text(text: str) -> str:
    """A text as an attribute's value."""
    return _escape(text).replace('"', "&quot;")


def _find_table(edit: Edit, tables: Sequence[bytes]) -> tuple[_Table, bytes]:
    """The edited table among the sheet's table parts.

    Raises:
        ValueError: No table of that name (compared ignoring case) on the sheet.
    """
    for part in tables:
        t = _table(part.decode("utf-8"))
        if _same(t.name, edit.table):
            return t, part
    raise ValueError(f"no table {edit.table!r} on the sheet {edit.sheet!r}")


def _geometry(t: _Table, sheet: str) -> TableInfo:
    return TableInfo(
        t.name, sheet, t.r1 - 1, t.c1 - 1, t.r2 - 1, t.c2 - 1, t.header, t.totals, tuple(t.columns)
    )


_NAME = re.compile(r"(?:[^\W\d]|[_\\])[\w.\\]*")
_R1C1_NAME = re.compile(r"[Rr]\d*(?:[Cc]\d*)?|[Cc]\d*")


def _cell_like(name: str) -> bool:
    """Whether a name reads as a cell of the grid (``A1``, ``Tb2``, ``XFD1048576``)."""
    m = re.fullmatch(r"([A-Za-z]{1,3})(\d+)", name)
    return m is not None and _col(m[1].upper()) <= MAX_COL and 1 <= int(m[2]) <= MAX_ROW


def _table_refusal(
    edit: Edit, tables: Sequence[bytes], workbook: bytes | None, table_names: Sequence[str]
) -> tuple[str, str] | None:
    """Why a table is not renamed, or its column (capture ``structure_table_names``).

    Captured, both platforms: Excel takes no table name that is a cell reference (``A1``,
    ``Tb2``), an R1C1 one (``R1C1``, ``c``), holds a space, starts with a digit or is longer than
    255 characters, nor one another table or a defined name of any scope has (ignoring case); a
    rename that changes only the case is not made. Its name box (Windows) leaves the table as it
    was, its object model (the Mac) silently gives another name (``A1_``, ``OTHER_1``) and the
    name box cuts a long name to 255 characters: each is refused here, as is the case-only rename,
    which Excel does not make. A column renamed through its header cell to another column's name
    (ignoring case) is kept and the other column becomes ``Rate2``, and an emptied header names
    the column ``Column1``: both are refused here (``table.column_taken``,
    ``table.column_empty``).
    """
    t, _ = _find_table(edit, tables)
    if edit.kind == "convert_table":
        return None
    new = edit.name
    if edit.kind == "rename_column":
        folded = [c.casefold() for c in t.columns]
        if edit.column.casefold() not in folded:
            raise ValueError(f"no column {edit.column!r} in the table {t.name!r}")
        if not new:
            return "table.column_empty", "an empty header names the column Column1 in Excel"
        if any(f == new.casefold() and f != edit.column.casefold() for f in folded):
            return (
                "table.column_taken",
                f"the table has a column {new!r}; Excel would rename that one",
            )
        return None
    if len(new) > 255 or not _NAME.fullmatch(new) or _R1C1_NAME.fullmatch(new) or _cell_like(new):
        return "table.name_invalid", f"{new!r} is not a name Excel takes for a table"
    taken = {n.casefold() for n in table_names} | {t.name.casefold()}
    if workbook is not None:
        found = re.findall(r'<(?:\w+:)?definedName\b[^>]*?\bname="([^"]*)"', workbook.decode())
        taken |= {_unescape(n).casefold() for n in found}
    if new.casefold() in taken:
        return "table.name_taken", f"a table or a defined name is already named {new!r}"
    return None


def _new_names(t: _Table, count: int, at: int | None = None) -> list[str]:
    """The names of ``count`` table columns inserted into ``t``.

    Whole columns inserted: ``Column1``, ``Column2``... past those taken (captured: ``Column1`` for
    one, capture ``structure_objects``; ``Column1`` and ``Column2`` for two, ``structure_more``).
    Table columns inserted to the left of the column at ``at`` (Excel's Insert Table Columns to the
    Left): the name of the column before them and 2, 3... past those taken (captured: ``C1`` gives
    ``C12`` and ``C13``); at the table's first column, as whole columns (captured: ``Column1``;
    both capture ``structure_table_commands``).
    """
    taken = {n.casefold() for n in t.columns}
    base, k = "Column", 1
    if at is not None and at > t.c1:
        base, k = t.columns[at - t.c1 - 1], 2
    out: list[str] = []
    while len(out) < count:
        if f"{base}{k}".casefold() not in taken:
            out.append(f"{base}{k}")
        k += 1
    return out


def effective_edit(edit: Edit, tables: Sequence[bytes]) -> tuple[Edit, dict[str, str | None]]:
    """The edit as Excel makes it on a sheet with these table parts, and the cells it then sets.

    :func:`_effective`'s, with the calculated columns' formulas in rows inserted into a table
    (the edit's ``fills``; capture ``structure_table_names``).
    """
    made, cells = _effective(edit, tables)
    fills = _calculated_fills(made, tables)
    return (replace(made, fills=fills) if fills else made), cells


_CALCULATED = re.compile(
    r"<((?:\w+:)?)tableColumn\b[^>]*?(?:/>|>(.*?)</\1tableColumn>)",
    re.S,
)


def _calculated_fills(edit: Edit, tables: Sequence[bytes]) -> tuple[tuple[int, int, str], ...]:
    """The formulas Excel writes into a table's calculated columns in rows inserted into it.

    Captured (``structure_table_names``): a row inserted inside a table's data rows takes each
    calculated column's formula, read for its own row. Not captured: rows at the totals row, or
    by a span (Insert Table Rows Above), which grow the table the same way.
    """
    if edit.kind != "rows" or edit.count <= 0:
        return ()
    out: list[tuple[int, int, str]] = []
    for part in tables:
        xml = part.decode("utf-8")
        t = _table(xml)
        if edit.span is not None and not (edit.span[0] <= t.c1 and t.c2 <= edit.span[1]):
            continue
        first, last = t.r1 + t.header, t.r2 - t.totals
        if not t.r1 < edit.at <= last + 1:
            continue
        for k, m in enumerate(_CALCULATED.finditer(xml)):
            found = re.search(r"<(?:\w+:)?calculatedColumnFormula\b[^>]*>(.*?)</", m.group(2) or "")
            if found is None:
                continue
            col = t.c1 + k
            text = move(_unescape(found.group(1)), edit, host=edit.sheet, cell=(first, col))
            out.extend(
                (r, col, translate(text, first - 1, col - 1, r - 1, col - 1))
                for r in range(edit.at, edit.at + edit.count)
            )
    return tuple(out)


def _effective(edit: Edit, tables: Sequence[bytes]) -> tuple[Edit, dict[str, str | None]]:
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
    if edit.kind in TABLE_EDITS:
        t, _ = _find_table(edit, tables)
        if edit.kind == "rename_column" and t.header:
            k = [c.casefold() for c in t.columns].index(edit.column.casefold())
            cells[f"{_letters(t.c1 + k)}{t.r1}"] = edit.name
        return replace(edit, table=t.name, geometry=_geometry(t, edit.sheet)), cells
    gone = set(edit.tables)
    columns = set(edit.columns)
    made = edit
    if edit.kind in ("rows", "columns") and edit.span is not None:
        for part in tables:  # cells shifted inside a table: its rows or a column (captured)
            t = _table(part.decode("utf-8"))
            widened = _in_table(edit, t)
            if widened is not None:
                made = replace(edit, span=widened)
                if edit.kind == "columns" and edit.count > 0 and t.header:
                    for k, name in enumerate(_new_names(t, edit.count, edit.at)):
                        cells[f"{_letters(edit.at + k)}{t.r1}"] = name
                elif edit.kind == "columns":
                    end = edit.at - edit.count - 1
                    columns.update(
                        (t.name, n) for k, n in enumerate(t.columns) if edit.at <= t.c1 + k <= end
                    )
                return replace(made, tables=frozenset(gone), columns=frozenset(columns)), cells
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
            for k, name in enumerate(_new_names(t, edit.count, edit.at if edit.span else None)):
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
    if edit.kind in TABLE_EDITS:
        return _table_part_edit(xml, t, edit)
    if edit.kind == "move" and edit.box is not None and _same(edit.sheet, edit.to_sheet):
        if not _within((t.r1, t.c1, t.r2, t.c2), edit.box):
            return xml_bytes  # captured: cells moved out of a table leave it where it is
        dr, dc = edit.offset  # captured: a table moved whole goes along

        def along(m: re.Match[str]) -> str:
            return f'{m.group(1)}"{_box_text(_shifted(_area_box(m.group(2)), dr, dc))}"'

        return re.sub(r'(\bref=)"([A-Z]+\d+(?::[A-Z]+\d+)?)"', along, xml).encode("utf-8")
    if edit.kind not in ("rows", "columns"):
        return xml_bytes
    if edit.span is not None:  # cells shifted across the table's whole width or height only
        lo, hi = (t.c1, t.c2) if edit.kind == "rows" else (t.r1, t.r2)
        if not (edit.span[0] <= lo and hi <= edit.span[1]):
            return xml_bytes
    rows = edit.kind == "rows"
    ref = _area(f"{_letters(t.c1)}{t.r1}:{_letters(t.c2)}{t.r2}", edit, edit.sheet)
    if edit.kind == "columns" and edit.span is not None and edit.count > 0 and edit.at == t.c1:
        # captured (structure_table_commands): Insert Table Columns to the Left at the table's
        # first column grows the table from there, its start kept
        ref = f"{_letters(t.c1)}{t.r1}:{_letters(t.c2 + edit.count)}{t.r2}"
    if ref is None:
        return None
    r1, c1, r2, c2 = _area_box(ref)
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
        return _column_formulas(xml, t, edit, edit.sheet, False).encode("utf-8")
    gone = {n.casefold() for tb, n in edit.columns if tb.casefold() == t.name.casefold()}
    column = re.compile(
        r'<((?:\w+:)?)tableColumn\b[^>]*?\sname="([^"]*)"[^>]*?(?:/>|>.*?</\1tableColumn>)', re.S
    )
    found = list(column.finditer(xml))
    pieces = [m.group(0) for m in found if _unescape(m.group(2)).casefold() not in gone]
    if edit.count > 0 and (t.c1 < edit.at <= t.c2 or (edit.span and edit.at == t.c1)):
        ids = [int(x) for x in re.findall(r'<(?:\w+:)?tableColumn\b[^>]*?\sid="(\d+)"', xml)]
        prefix = found[0].group(1) if found else ""
        new = [
            f'<{prefix}tableColumn id="{max(ids, default=0) + 1 + k}" name="{_escape(n)}"/>'
            for k, n in enumerate(_new_names(t, edit.count, edit.at if edit.span else None))
        ]
        at = edit.at - t.c1
        pieces = pieces[:at] + new + pieces[at:]
    if found:
        start, end = found[0].start(), found[-1].end()
        xml = xml[:start] + "".join(pieces) + xml[end:]
        xml = re.sub(
            r'(<(?:\w+:)?tableColumns\b[^>]*?\bcount=")\d+"', rf'\g<1>{len(pieces)}"', xml, count=1
        )
    return _column_formulas(xml, t, edit, edit.sheet, False).encode("utf-8")


def _table_part_edit(xml: str, t: _Table, edit: Edit) -> bytes | None:
    """A table part after a table's conversion or rename (capture ``structure_table_names``).

    The converted table's part goes (``None``); the renamed table takes its new name as ``name``
    and ``displayName``, the renamed column as its ``name``. In every table part, the calculated
    column formulas and total row formulas read the edited table as the sheet's formulas do, each
    in the form of the table's first data row, as the part stores it.
    """
    own = _same(t.name, edit.table)
    if own and edit.kind == "convert_table":
        return None
    if own and edit.kind == "rename_table":
        new = _attr_text(_xencode(edit.name))

        def head(m: re.Match[str]) -> str:
            attrs = m.group(2)
            for key in ("name", "displayName"):
                if _attr(attrs, key) is not None:
                    attrs = _set_attr(attrs, key, new)
            return f"<{m.group(1)}table{attrs}>"

        xml = re.sub(r"<((?:\w+:)?)table\b([^>]*)>", head, xml, count=1)
    return _column_formulas(xml, t, edit, edit.sheet if own else None, own).encode("utf-8")


def _column_formulas(xml: str, t: _Table, edit: Edit, host: str | None, own: bool) -> str:
    """A table part's calculated column and total row formulas moved by ``edit``.

    Each is read as the table's first data row reads it, as the part stores it (capture
    ``structure_table_names``: a deleted column's reference is ``#REF!`` there too). ``own``: the
    table is the one a column renamed belongs to, whose column takes its new name.
    """
    columns = re.compile(
        r'(<((?:\w+:)?)tableColumn\b[^>]*?\sname=")([^"]*)("[^>]*?(?:/>|>(.*?)</\2tableColumn>))',
        re.S,
    )
    first = t.r1 + t.header

    def column(m: re.Match[str]) -> str:
        k = next(index)
        name = m.group(3)
        if own and edit.kind == "rename_column" and _same(_xdecode(_unescape(name)), edit.column):
            name = _attr_text(_xencode(edit.name))
        tail = m.group(4)
        if m.group(5):
            cell = (first, t.c1 + k)

            def formula(f: re.Match[str]) -> str:
                text = _unescape(f.group(3))
                return f"{f.group(1)}{_escape(move(text, edit, host=host, cell=cell))}{f.group(4)}"

            tail = re.sub(
                r"(<((?:\w+:)?)(?:calculatedColumnFormula|totalsRowFormula)\b[^>]*>)(.*?)(</)",
                formula,
                tail,
                flags=re.S,
            )
        return f"{m.group(1)}{name}{tail}"

    index = iter(range(len(t.columns) + MAX_COL))
    return columns.sub(column, xml)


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

    An inserted line takes the size of the line before it (captured for rows, which take the custom
    height of the row above: capture ``structure_notes``; not captured for columns).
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
    anchor (captured on spans clear of them). Cells moved on their sheet take every anchor whose
    ``from`` marker lies among them as far, both markers (captured, ``structure_copy``).
    """
    if edit.kind == "move" and _same(edit.sheet, edit.to_sheet):
        return _moved_anchors(xml_bytes, edit)
    if edit.kind not in ("rows", "columns") or edit.count == 0:
        return xml_bytes
    if edit.span is not None:
        return _within_span(xml_bytes, edit, sizes)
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


def _within_span(xml_bytes: bytes, edit: Edit, sizes: Sizes | None) -> bytes:
    """A drawing after cells shifted across a span.

    Each anchor whose columns (for rows; rows for columns) lie within the span moves as if whole
    lines moved, the others stay (captured, ``structure_controls``: controls over the span's
    columns move with its cells).
    """
    assert edit.span is not None
    other, other_off = ("col", "colOff") if edit.kind == "rows" else ("row", "rowOff")
    whole = replace(edit, span=None)

    def anchor(m: re.Match[str]) -> str:
        ends = {
            x.group(1): (int(x.group(2)), int(x.group(3)))
            for x in re.finditer(
                rf"<(?:\w+:)?(from|to)>.*?<(?:\w+:)?{other}>(\d+)<.*?<(?:\w+:)?{other_off}>(-?\d+)<",
                m.group(4),
                re.S,
            )
        }
        if "from" not in ends:
            return m.group(0)
        first = ends["from"][0] + 1
        last = first
        if "to" in ends:
            line, offset = ends["to"]
            last = line + 1 if offset > 0 else max(line, ends["from"][0] + 1)
        span = edit.span or (0, 0)
        if not (span[0] <= first and last <= span[1]):
            return m.group(0)
        return edit_drawing(m.group(0).encode("utf-8"), whole, sizes=sizes).decode("utf-8")

    return _ANCHOR.sub(anchor, xml_bytes.decode("utf-8")).encode("utf-8")


def _object_anchor(body: str, mode: str, edit: Edit, sizes: Sizes | None) -> str:
    """An object's or control's ``from`` and ``to`` markers after an edit of rows or columns.

    Captured (``structure_controls``, both platforms): placed as a drawing's anchor of the same
    mode is (``twoCell`` moves and sizes, ``oneCell`` moves keeping its size through the lines'
    sizes, ``absolute`` stays), the drawing part Excel writes for the controls moving alike.
    """
    if mode == "absolute":
        return body
    # the sheet writes <from> around xdr: markers; the drawing's pattern wants one prefix
    bare = re.search(r"<(from|to)>", body) is not None
    if bare:
        body = re.sub(r"<(/?)(from|to)>", r"<\1xdr:\2>", body)
    fake = f'<xdr:twoCellAnchor editAs="{mode}">{body}</xdr:twoCellAnchor>'
    made = edit_drawing(fake.encode("utf-8"), edit, sizes=sizes).decode("utf-8")
    made = made[made.index(">") + 1 : made.rindex("</xdr:twoCellAnchor>")]
    return re.sub(r"<(/?)xdr:(from|to)>", r"<\1\2>", made) if bare else made


def _sheet_objects(xml: str, edit: Edit, sizes: Sizes | None) -> str:
    """The anchors of a sheet's OLE objects and controls (``<oleObject>``, ``<control>``).

    The anchor's ``sizeWithCells`` makes it move and size, ``moveWithCells`` move only, neither
    stay (as ``editAs`` ``twoCell``, ``oneCell`` and ``absolute``).
    """

    def anchor(a: re.Match[str]) -> str:
        attrs = a.group(3)
        mode = (
            "twoCell"
            if _attr(attrs, "sizeWithCells") in ("1", "true")
            else "oneCell"
            if _attr(attrs, "moveWithCells") in ("1", "true")
            else "absolute"
        )
        return a.group(1) + _object_anchor(a.group(4), mode, edit, sizes) + a.group(5)

    def holder(m: re.Match[str]) -> str:
        return re.sub(
            r"(<((?:\w+:)?)anchor\b([^>]*)>)(.*?)(</\2anchor>)", anchor, m.group(0), flags=re.S
        )

    return re.sub(r"<(oleObjects|controls)\b.*?</\1>", holder, xml, flags=re.S)


def _vml_object(whole: str, x: str, edit: Edit, sizes: Sizes | None) -> str:
    """A legacy drawing's object or control shape after an edit of rows or columns.

    Its ``Anchor`` (offsets in pixels on Windows, points on the Mac) is placed as the sheet's.

    ``<x:MoveWithCells/>`` keeps it where it is and ``<x:SizeWithCells/>`` keeps its size.
    """
    found = re.search(rf"(<{x}:Anchor>\s*)([^<]*?)(\s*</{x}:Anchor>)", whole)
    if found is None:
        return whole
    v = [int(p) for p in found.group(2).split(",")]
    if len(v) != 8:
        return whole
    if re.search(rf"<{x}:MoveWithCells\b", whole):
        return whole
    mode = "oneCell" if re.search(rf"<{x}:SizeWithCells\b", whole) else "twoCell"
    unit = 12700 if sizes is not None and sizes.platform == "mac" else 9525

    def mark(tag: str, c: int, co: int, r: int, ro: int) -> str:
        return (
            f"<xdr:{tag}><xdr:col>{c}</xdr:col><xdr:colOff>{co * unit}</xdr:colOff>"
            f"<xdr:row>{r}</xdr:row><xdr:rowOff>{ro * unit}</xdr:rowOff></xdr:{tag}>"
        )

    body = mark("from", *v[:4]) + mark("to", *v[4:])
    if edit.span is not None:
        fake = f'<xdr:twoCellAnchor editAs="{mode}">{body}</xdr:twoCellAnchor>'
        made = _within_span(fake.encode("utf-8"), edit, sizes).decode("utf-8")
    else:
        made = _object_anchor(body, mode, edit, sizes)
    nums = [int(n) for n in re.findall(r">(-?\d+)<", made)]
    new = [nums[0], round(nums[1] / unit), nums[2], round(nums[3] / unit)]
    new += [nums[4], round(nums[5] / unit), nums[6], round(nums[7] / unit)]
    text = ", ".join(map(str, new))
    return whole[: found.start(2)] + text + whole[found.end(2) :]


_LINKS = ("FmlaLink", "FmlaRange", "FmlaMacro", "FmlaPict", "FmlaGroup", "FmlaTxbx")


def _vml_links(xml: str, edit: Edit, host: str) -> str:
    """A legacy drawing's controls' links (``FmlaLink``, ``FmlaRange``...) after ``edit``.

    Moved as references on ``host``'s sheet (captured, ``structure_controls``: a deleted cell's
    link is ``#REF!``).
    """

    def link(m: re.Match[str]) -> str:
        text = _unescape(m.group(3))
        moved = move(text, edit, host=host) if text else text
        return m.group(0) if moved == text else f"{m.group(1)}{_escape(moved)}{m.group(4)}"

    names = "|".join(_LINKS)
    return re.sub(rf"(<(\w+):(?:{names})>)(.*?)(</\2:(?:{names})>)", link, xml, flags=re.S)


def edit_control_properties(xml_bytes: bytes, edit: Edit, host: str) -> bytes:
    """A control's properties part (``formControlPr``) after ``edit``.

    Its links (``fmlaLink``, ``fmlaRange``, ``fmlaGroup``, ``fmlaTxbx``) move as references on
    ``host``, the sheet holding the control (captured, ``structure_controls``).
    """
    xml = xml_bytes.decode("utf-8")

    def link(m: re.Match[str]) -> str:
        text = _unescape(m.group(2))
        moved = move(text, edit, host=host) if text else text
        quoted = _escape(moved).replace('"', "&quot;")
        return m.group(0) if moved == text else f'{m.group(1)}"{quoted}"'

    new = re.sub(r'(\bfmla(?:Link|Range|Group|Txbx)=)"([^"]*)"', link, xml)
    return new.encode("utf-8")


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


def edit_comments(xml_bytes: bytes, edit: Edit, source: bytes | None = None) -> bytes:
    """The edited sheet's comments part (notes) after ``edit``.

    Each note moves with its cell, shifted cells included, and goes with it (captured). Threaded
    comments: :func:`edit_threaded_comments`. For a copy or move, see :func:`_paste_notes`.
    """
    if edit.kind in ("copy", "move"):
        return _paste_notes(xml_bytes, edit, source, vml=False)
    if edit.kind not in ("rows", "columns", "sort"):
        return xml_bytes
    place = _placer(edit)

    def comment(m: re.Match[str]) -> str:
        r, c = _pos(m.group(3))
        new = place(r, c)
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


def edit_vml(
    xml_bytes: bytes,
    edit: Edit,
    source: bytes | None = None,
    *,
    sizes: Sizes | None = None,
    host: str | None = None,
) -> bytes:
    """A sheet's legacy drawing (VML) after ``edit``; ``host`` the sheet it belongs to.

    On the edited sheet (``host`` omitted, or the edit's), each note's shape follows its cell
    (``Row``, ``Column``) and its box moves as far as the cell, its size kept, stopping at the
    grid's top or left edge (captured); a deleted cell's shape goes; an object's or control's shape
    is placed as its anchor in the sheet (:func:`_vml_object`). With ``host``, on any sheet, the
    controls' links move as references (:func:`_vml_links`). For a copy or move, see
    :func:`_paste_notes`.
    """
    if edit.kind in ("copy", "move"):
        return _paste_notes(xml_bytes, edit, source, vml=True)
    sort = edit.kind == "sort"
    if host is not None:
        if not sort:  # a sort moves no reference
            xml_bytes = _vml_links(xml_bytes.decode("utf-8"), edit, host).encode("utf-8")
        if not _same(host, edit.sheet):
            return xml_bytes
    if edit.kind not in ("rows", "columns", "sort"):
        return xml_bytes
    place = _placer(edit)

    def shape(m: re.Match[str]) -> str:
        whole = m.group(0)
        client = re.search(r'<(\w+):ClientData\b[^>]*?ObjectType="Note"', whole)
        if client is None:
            other = re.search(r"<(\w+):ClientData\b", whole)
            if other is None or sort:  # a sort moves no object (not captured)
                return whole
            return _vml_object(whole, other.group(1), edit, sizes)
        x = client.group(1)
        row = re.search(rf"<{x}:Row>(\d+)</{x}:Row>", whole)
        col = re.search(rf"<{x}:Column>(\d+)</{x}:Column>", whole)
        if row is None or col is None:
            return whole
        r, c = int(row.group(1)) + 1, int(col.group(1)) + 1
        new = place(r, c)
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
        table = _attr(attrs, "name")
        if edit.kind in TABLE_EDITS and table is not None and edit.geometry is not None:
            if not _same(_unescape(table), edit.table):
                return m.group(0)
            if edit.kind == "rename_table":  # not captured
                renamed = _attr_text(edit.name)
                return f"<{m.group(1)}worksheetSource{_set_attr(attrs, 'name', renamed)}"
            if edit.kind == "convert_table":  # not captured: the header and data rows
                g = edit.geometry
                box = _box_text((g.r1 + 1, g.c1 + 1, g.r2 + 1 - g.totals, g.c2 + 1))
                attrs = _set_attr(_set_attr(attrs, "name", None), "ref", box)
                attrs = _set_attr(attrs, "sheet", _attr_text(g.sheet))
                return f"<{m.group(1)}worksheetSource{attrs}"
            return m.group(0)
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
    the note Excel keeps beside each follows :func:`edit_comments`). Cells moved on their sheet
    take their threads along and a thread on a cell written over goes; a copy copies none (not
    captured); a thread moved to another sheet is not written here (a ``ValueError``).
    """
    if edit.kind in ("copy", "move"):
        return _paste_threads(xml_bytes, edit)
    if edit.kind not in ("rows", "columns", "sort"):
        return xml_bytes
    place = _placer(edit)

    def comment(m: re.Match[str]) -> str:
        r, c = _pos(m.group(3))
        new = place(r, c)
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


def _pivot_box(xml: bytes) -> tuple[int, int, int, int] | None:
    """A pivot table's cells: its location and, above it, its report filters' cells.

    Excel deletes the table with rows, columns or cells that take all of these, and makes no
    deletion that takes part of them, its location alone included (xlcraft's capture
    ``overwrites``, both platforms). The filters stand ``rowPageCount`` rows above the location's
    first, a row between, two columns each of ``colPageCount`` from its first column.
    """
    m = re.search(r"<(?:\w+:)?location\b([^>]*)>", xml.decode("utf-8"))
    ref = None if m is None else _attr(m.group(1), "ref")
    if m is None or ref is None:
        return None
    r1, c1, r2, c2 = _area_box(ref)
    pages = int(_attr(m.group(1), "rowPageCount") or 0)
    across = int(_attr(m.group(1), "colPageCount") or 0)
    if pages:
        r1 = max(1, r1 - pages - 1)
        c2 = max(c2, c1 + 2 * across - 1)
    return r1, c1, r2, c2


def _pivot_taken(box: tuple[int, int, int, int], edit: Edit) -> bool:
    """Whether a deletion of rows, columns or cells takes all of a pivot table's cells (``box``).

    Excel then deletes the table (xlcraft's capture ``overwrites``, both platforms).
    """
    if edit.kind not in ("rows", "columns") or edit.count >= 0:
        return False
    r1, c1, r2, c2 = box
    rows = edit.kind == "rows"
    lo, hi = (r1, r2) if rows else (c1, c2)
    side = (c1, c2) if rows else (r1, r2)
    across = edit.span is None or (edit.span[0] <= side[0] and side[1] <= edit.span[1])
    return across and edit.at <= lo and hi <= edit.at - edit.count - 1


def edit_pivot_table(xml_bytes: bytes, edit: Edit) -> bytes | None:
    """A pivot table on the edited sheet after ``edit``: its place moved as a reference.

    ``None`` when the edit deletes the table: a deletion of the sheet, or of rows, columns or
    cells taking all of its cells (:func:`_pivot_box`).

    Captured: rows or columns inserted or deleted above or before it move it; edits beside and
    below it leave it. An edit through it is not made (:func:`refusal`).
    """
    if edit.kind == "delete_sheet":
        return None
    box = _pivot_box(xml_bytes)
    if box is not None and _pivot_taken(box, edit):
        return None
    if edit.kind not in ("rows", "columns") or edit.span is not None:
        return xml_bytes
    xml = xml_bytes.decode("utf-8")

    def place(m: re.Match[str]) -> str:
        new = _area(m.group(2), edit, edit.sheet)
        return f'{m.group(1)}{new or m.group(2)}"'

    xml = re.sub(r'(<(?:\w+:)?location\b[^>]*?\bref=")([^"]*)"', place, xml, count=1)
    return xml.encode("utf-8")


# Copies and moves of cells (capture ``structure_copy``)


def _same(a: str, b: str) -> bool:
    return a.casefold() == b.casefold()


def _box_text(box: tuple[int, int, int, int]) -> str:
    first, last = f"{_letters(box[1])}{box[0]}", f"{_letters(box[3])}{box[2]}"
    return first if first == last else f"{first}:{last}"


def _area_box(area: str) -> tuple[int, int, int, int]:
    ends = [_pos(x) for x in area.replace("$", "").split(":")]
    return (
        min(e[0] for e in ends),
        min(e[1] for e in ends),
        max(e[0] for e in ends),
        max(e[1] for e in ends),
    )


def _within(inner: tuple[int, int, int, int], outer: tuple[int, int, int, int]) -> bool:
    return (
        outer[0] <= inner[0]
        and inner[2] <= outer[2]
        and outer[1] <= inner[1]
        and inner[3] <= outer[3]
    )


def _meets(a: tuple[int, int, int, int], b: tuple[int, int, int, int]) -> bool:
    return not (a[2] < b[0] or b[2] < a[0] or a[3] < b[1] or b[3] < a[1])


def _tiles(edit: Edit) -> list[tuple[int, int]]:
    """The offsets at which a copy or move pastes its block, one per tile."""
    assert edit.box is not None
    dr, dc = edit.offset
    h, w = edit.box[2] - edit.box[0] + 1, edit.box[3] - edit.box[1] + 1
    return [(dr + i * h, dc + j * w) for i in range(edit.repeat[0]) for j in range(edit.repeat[1])]


def _qualified(text: str, sheet: str) -> str:
    """A formula with every reference that names no sheet given ``sheet``'s name."""
    from xlrecalc._grammar._sheets import sheet_prefix
    from xlrecalc._grammar._tokens import Kind, tokenize

    tokens = [t for t in tokenize(text) if t.kind is not Kind.END]
    out = text
    for k in range(len(tokens) - 1, -1, -1):
        tok = tokens[k]
        if tok.kind not in (Kind.CELL, Kind.ROWS, Kind.COLUMNS):
            continue
        if k > 0 and tokens[k - 1].kind is Kind.PREFIX:
            continue
        if k > 1 and tokens[k - 1].text == ":" and tokens[k - 2].kind is Kind.CELL:
            continue  # a range's second cell: its first carries the prefix
        out = out[: tok.pos] + sheet_prefix(sheet) + out[tok.pos :]
    return out


def _block_cells(xml: str, box: tuple[int, int, int, int]) -> list[tuple[int, int, str, str]]:
    """The cell records inside ``box``: (row, column, attributes, body or ``None`` as "")."""
    out = []
    for m in _CELLS.finditer(xml):
        r, c = _pos(_attr(m.group(1), "r") or "A1")
        if inside(box, r, c):
            out.append((r, c, m.group(1), m.group(3) if m.group(3) is not None else "\0"))
    return out


def _drop_cells(xml: str, keep: Callable[[int, int], bool]) -> str:
    def cell(m: re.Match[str]) -> str:
        r, c = _pos(_attr(m.group(1), "r") or "A1")
        return m.group(0) if keep(r, c) else ""

    return re.sub(
        r"(<sheetData\b[^>]*>)(.*?)(</sheetData>)",
        lambda d: d.group(1) + _CELLS.sub(cell, d.group(2)) + d.group(3),
        xml,
        count=1,
        flags=re.S,
    )


def _add_cells(xml: str, cells: list[tuple[int, int, str]]) -> str:
    """Cell records added (each lands in its row on :func:`_regather`)."""
    if not cells:
        return xml
    text = "".join(c for _, _, c in cells)
    data = re.search(r"<sheetData\b[^>]*>", xml)
    if data is None:
        return xml
    if re.search(r"<sheetData\b[^>]*/>", xml):
        xml = re.sub(r"<sheetData\b([^>]*)/>", r"<sheetData\1></sheetData>", xml, count=1)
        data = re.search(r"<sheetData\b[^>]*>", xml)
        assert data is not None
    holder = f'<row r="0">{text}</row>'  # a holder row, emptied and dropped by _regather
    at = data.end()
    return xml[:at] + holder + xml[at:]


def _pasted_cell(r: int, c: int, attrs: str, body: str, edit: Edit, dr: int, dc: int) -> str:
    """A cell record of the block at its place in a tile (offset ``dr``, ``dc``)."""
    attrs = _set_attr(attrs, "r", f"{_letters(c + dc)}{r + dr}")
    if body == "\0":
        return f"<c{attrs}/>"
    f = _F.search(body)
    if f is not None:
        f_attrs, text = f.group(1), _unescape(f.group(3) or "")
        ref = _attr(f_attrs, "ref")
        if edit.kind == "copy":
            if text:
                text = _renamed(translate(text, r - 1, c - 1, r + dr - 1, c + dc - 1), edit)
            if ref is not None:
                ref = _box_text(_shifted(_area_box(ref), dr, dc))
        elif ref is not None and _within(_area_box(ref), edit.box or (0, 0, 0, 0)):
            ref = _box_text(_shifted(_area_box(ref), dr, dc))
        if ref is not None:
            f_attrs = _set_attr(f_attrs, "ref", ref)
        new_f = f"<f{f_attrs}>{_escape(text)}</f>" if text else f"<f{f_attrs}/>"
        body = body[: f.start()] + new_f + body[f.end() :]
    return f"<c{attrs}>{body}</c>"


def _sort_refusal(edit: Edit, sheet_xml: bytes) -> tuple[str, str] | None:
    """A merge meeting the box, which Excel refuses, or an array formula in it."""
    assert edit.box is not None
    xml = sheet_xml.decode("utf-8")
    for ref in re.findall(r'<mergeCell\b[^>]*?\bref="([^"]+)"', xml):
        if _meets(_area_box(ref), edit.box):
            return "sort.merged", f"the merge {ref} meets the sorted cells"
    for r, c, _attrs, body in _block_cells(xml, edit.box):
        f = _F.search(body) if body != "\0" else None
        if f is not None and _attr(f.group(1), "t") == "array":
            return "sort.array", f"the array formula at {_letters(c)}{r} is in the sorted cells"
    return None


def _sorted_sheet(xml_bytes: bytes, edit: Edit) -> bytes:
    """The sorted sheet: each cell of the box on its new line, its formula re-anchored.

    A shared formula the box touches is written plainly first, in every cell of its group, so
    that no cell's text rests on a master that moved (capture ``sort_order``).
    """
    assert edit.box is not None
    box, across = edit.box, edit.across
    first = box[1] if across else box[0]
    landing = {old: new for new, old in enumerate(edit.order)}
    xml = xml_bytes.decode("utf-8")
    groups = _shared_groups(xml)
    touched = {si for si, g in groups.items() if any(inside(box, r, c) for r, c in g.members)}
    texts: dict[tuple[int, int], str] = {}
    for si in touched:
        g = groups[si]
        for r, c in g.members:
            texts[(r, c)] = translate(g.text, g.master[0] - 1, g.master[1] - 1, r - 1, c - 1)

    def plain(r: int, c: int, attrs: str, body: str) -> str:
        """A cell's body with a shared formula of a touched group written as its own."""
        f = _F.search(body)
        if f is None or (r, c) not in texts:
            return body
        f_attrs = _set_attr(_set_attr(_set_attr(f.group(1), "t", None), "si", None), "ref", None)
        new_f = f"<f{f_attrs}>{_escape(texts[(r, c)])}</f>"
        return body[: f.start()] + new_f + body[f.end() :]

    if texts:  # the group's cells outside the box, written plainly where they are

        def outside(m: re.Match[str]) -> str:
            r, c = _pos(_attr(m.group(1), "r") or "A1")
            if (r, c) not in texts or inside(box, r, c) or m.group(3) is None:
                return m.group(0)
            return f"<c{m.group(1)}>{plain(r, c, m.group(1), m.group(3))}</c>"

        xml = _CELLS.sub(outside, xml)
    placed = []
    for r, c, attrs, body in _block_cells(xml, box):
        line = (c if across else r) - first
        dr, dc = (0, landing[line] - line) if across else (landing[line] - line, 0)
        if body != "\0":
            body = plain(r, c, attrs, body)
        placed.append((r + dr, c + dc, _pasted_cell(r, c, attrs, body, _COPY, dr, dc)))
    xml = _drop_cells(xml, lambda r, c: not inside(box, r, c))
    xml = _add_cells(xml, placed)
    place = _placer(edit)

    def link(m: re.Match[str]) -> str:
        """A link over one line of the box goes with it.

        One whose lines the sort parts, or reaching outside the box, stays (xlcraft's captures
        sort_moves and sort_more).
        """
        ref = _attr(m.group(1), "ref")
        if ref is None or not _AREA_REF.fullmatch(ref):
            return m.group(0)
        a, _, b = ref.partition(":")
        (ra, ca), (rb, cb) = _pos(a), _pos(b or a)
        one_line = ca == cb if across else ra == rb
        if not (one_line and inside(box, ra, ca) and inside(box, rb, cb)):
            return m.group(0)
        new_a, new_b = place(ra, ca), place(rb, cb)
        assert new_a is not None
        assert new_b is not None
        new = f"{_letters(new_a[1])}{new_a[0]}"
        if b:
            new += f":{_letters(new_b[1])}{new_b[0]}"
        return f"<hyperlink{_set_attr(m.group(1), 'ref', new)}/>"

    xml = re.sub(r"<hyperlink\b([^>]*?)\s*/>", link, xml)
    return _regather(xml).encode("utf-8")


_AREA_REF = re.compile(r"[A-Z]{1,3}[0-9]+(?::[A-Z]{1,3}[0-9]+)?")


_COPY = Edit("copy", "")
"""What :func:`_pasted_cell` re-anchors a sorted cell's formula as: a copy."""


def _renamed(text: str, edit: Edit) -> str:
    """A copied formula naming the copies of the tables the copy makes (``edit.renames``)."""
    for old, new in edit.renames:
        text = move(
            text, Edit("rename_table", edit.to_sheet, table=old, name=new), host=edit.to_sheet
        )
    return text


def _shifted(box: tuple[int, int, int, int], dr: int, dc: int) -> tuple[int, int, int, int]:
    return box[0] + dr, box[1] + dc, box[2] + dr, box[3] + dc


_AFTER_MERGES = (
    "phoneticPr",
    "conditionalFormatting",
    "dataValidations",
    "hyperlinks",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
    "customProperties",
    "cellWatches",
    "ignoredErrors",
    "smartTags",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "drawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
    "extLst",
)


def _insert_before(xml: str, text: str, followers: Sequence[str]) -> str:
    """``text`` put before the first of ``followers`` in the worksheet, else before its end."""
    for name in followers:
        m = re.search(rf"<{name}\b", xml)
        if m is not None:
            return xml[: m.start()] + text + xml[m.start() :]
    at = xml.rindex("</worksheet>")
    return xml[:at] + text + xml[at:]


def _moved_body(body: str, edit: Edit) -> str:
    """A moved cell's body for another sheet: references moved, then named by their old sheet."""
    f = _F.search(body)
    if f is None or not f.group(3):
        return body
    text = _qualified(move(_unescape(f.group(3)), edit, host=edit.sheet), edit.sheet)
    f_attrs = _set_attr(_set_attr(f.group(1), "t", None), "si", None)  # written plainly
    f_attrs = _set_attr(f_attrs, "ref", None) if _attr(f.group(1), "t") == "shared" else f_attrs
    return body[: f.start()] + f"<f{f_attrs}>{_escape(text)}</f>" + body[f.end() :]


def _paste_cells(
    xml: str,
    edit: Edit,
    sheet: str,
    source: str | None,
    before: str,
    planned: Mapping[tuple[int, int], str],
) -> str:
    """The cells of a copy or move on this sheet: taken from the block, written over the target.

    ``before``: this sheet as it was; ``planned``: what is left of its shared formulas
    (:func:`_plan_shared`).
    """
    assert edit.box is not None
    box, target = edit.box, edit.target
    is_source, is_dest = _same(sheet, edit.sheet), _same(sheet, edit.to_sheet)
    block: list[tuple[int, int, str, str]] = []
    if is_dest:
        # a copy takes the cells as they were, a move as the edit leaves them
        raw = source if not is_source else before if edit.kind == "copy" else xml
        if raw is None:
            raise ValueError("a copy or move to another sheet needs the source sheet's XML")
        block = _block_cells(raw, box)
        if edit.kind == "move" and not is_source:
            owns = {
                pos: _own(g, pos)
                for g in _shared_groups(raw).values()
                if g.text
                for pos in g.members
            }
            for k, (r, c, a, b) in enumerate(block):
                if (r, c) in owns:
                    b = _put_formula(b, f"<f>{_escape(owns[(r, c)])}</f>")
                block[k] = (r, c, a, b if b == "\0" else _moved_body(b, edit))
    vacated: set[int] = set()
    if is_source and edit.kind == "move":
        vacated = {r for r, _, _, _ in _block_cells(xml, box)}
        xml = _drop_cells(xml, lambda r, c: not inside(box, r, c))
    if not is_dest:
        return _drop_emptied_rows(_regather(xml), vacated)
    shared: dict[tuple[int, int], str] = {}  # the copied members of shared formulas
    if edit.kind == "copy":
        used = [int(x) for x in re.findall(r'<f\b[^>]*?\bsi="(\d+)"', xml)]
        groups = _shared_groups(raw or "")
        shared = _pasted_groups(groups, edit, max(used, default=-1) + 1)
        for g in groups.values():  # the members pasted over by their own group's cells
            shared |= {at: planned[at] for at in _joined(g, edit) if at in planned}
    xml = _drop_cells(xml, lambda r, c: not inside(target, r, c))
    spilled = {
        (r, c)
        for r, c, a, b in block
        if "cm" in _attrs_of(a)
        and (f := _F.search(b)) is not None
        and _attr(f.group(1), "ref")
        and any(
            inside(_area_box(_attr(f.group(1), "ref") or ""), r2, c2) and (r2, c2) != (r, c)
            for r2, c2, _, _ in block
        )
    }
    cells: list[tuple[int, int, str]] = []
    for dr, dc in _tiles(edit):
        for r, c, a, b in block:
            text = _pasted_cell(r, c, a, b, edit, dr, dc)
            if (made := shared.get((r + dr, c + dc))) is not None:
                text = _put_formula(text, made)
            if (r, c) in spilled:  # captured: a spill copied with its cells is blocked by them
                text = re.sub(
                    r'(<f\b[^>]*?\bref=")[^"]*"', rf'\g<1>{_letters(c + dc)}{r + dr}"', text
                )
            cells.append((r + dr, c + dc, text))
    if edit.kind == "copy":
        cells = _array_parts(cells, raw or "", edit)
    xml = _regather(_add_cells(xml, cells))
    return _drop_emptied_rows(xml, vacated)


def _array_parts(
    cells: list[tuple[int, int, str]], raw: str, edit: Edit
) -> list[tuple[int, int, str]]:
    """Pasted cells with each copied part of a legacy array made one array of its own.

    Captured (``structure_paste``): the part's cells become one array formula over their places,
    its formula the array's translated from the array's first cell to the part's first cell; the
    part's other cells keep their values.
    """
    assert edit.box is not None
    parts = []
    for m in _CELLS.finditer(raw):
        f = _F.search(m.group(3) or "")
        if f is None or _attr(f.group(1), "t") != "array" or _attr(m.group(1), "cm") is not None:
            continue
        a = _area_box(_attr(f.group(1), "ref") or _attr(m.group(1), "r") or "A1")
        if not _meets(a, edit.box) or _within(a, edit.box):
            continue
        part = (
            max(a[0], edit.box[0]),
            max(a[1], edit.box[1]),
            min(a[2], edit.box[2]),
            min(a[3], edit.box[3]),
        )
        parts.append((a, part, _unescape(f.group(3) or "")))
    if not parts:
        return cells
    out = list(cells)
    for dr, dc in _tiles(edit):
        for a, part, text in parts:
            r, c = part[0] + dr, part[1] + dc
            moved = translate(text, a[0] - 1, a[1] - 1, r - 1, c - 1)
            made = f'<f t="array" ref="{_box_text(_shifted(part, dr, dc))}">{_escape(moved)}</f>'
            at = next((k for k, x in enumerate(out) if x[:2] == (r, c)), None)
            if at is None:
                out.append((r, c, f'<c r="{_letters(c)}{r}">{made}</c>'))
                continue
            whole = re.sub(r"<f\b[^>]*?(?:/>|>.*?</f>)", "", out[at][2], flags=re.S)
            record = re.match(r"<c\b([^>]*?)(?:/>|>(.*)</c>)$", whole, re.S)
            assert record is not None
            out[at] = (r, c, f"<c{record.group(1)}>{made}{record.group(2) or ''}</c>")
    return out


def _drop_emptied_rows(xml: str, rows: set[int]) -> str:
    """``xml`` without the records of ``rows`` a move emptied that keep nothing else.

    Captured (``structure_paste``): a row whose cells all move away goes, as when cells shifted
    across a span empty it (``structure_rows``).
    """
    if not rows:
        return xml

    def row(m: re.Match[str]) -> str:
        r = int(_attr(m.group(1), "r") or 0)
        empty = m.group(3) is None or not _CELLS.search(m.group(3))
        return "" if r in rows and empty and _plain(m.group(1)) else m.group(0)

    return _ROW.sub(row, xml)


def _attrs_of(attrs: str) -> dict[str, str]:
    return dict(re.findall(r'([\w:]+)="([^"]*)"', attrs))


def _paste_merges(xml: str, edit: Edit, sheet: str, source: str | None) -> str:
    """Merges of a copy or move: the block's go with it; one the target meets is unmerged."""
    assert edit.box is not None
    box, target = edit.box, edit.target
    is_source, is_dest = _same(sheet, edit.sheet), _same(sheet, edit.to_sheet)
    raw = xml if is_source else source
    # captured (structure_paste): the part of a merge a copy takes, if more than one cell, is
    # merged at the target
    taken = []
    for a in re.findall(r'<mergeCell ref="([^"]*)"', (raw or "") if is_dest else ""):
        b = _area_box(a)
        if _meets(b, box):
            part = (max(b[0], box[0]), max(b[1], box[1]), min(b[2], box[2]), min(b[3], box[3]))
            if part[:2] != part[2:]:
                taken.append(part)

    def keep(area: str) -> bool:
        b = _area_box(area)
        if is_source and edit.kind == "move" and _within(b, box):
            return False
        return not (is_dest and _meets(b, target))

    kept = [a for a in re.findall(r'<mergeCell ref="([^"]*)"', xml) if keep(a)]
    added = [_box_text(_shifted(b, dr, dc)) for dr, dc in _tiles(edit) for b in taken]
    every = kept + added
    if every == re.findall(r'<mergeCell ref="([^"]*)"', xml):
        return xml
    block = (
        f'<mergeCells count="{len(every)}">'
        + "".join(f'<mergeCell ref="{a}"/>' for a in every)
        + "</mergeCells>"
        if every
        else ""
    )
    if re.search(r"<mergeCells\b", xml):
        return re.sub(r"<mergeCells\b.*?</mergeCells>", lambda _: block, xml, count=1, flags=re.S)
    return _insert_before(xml, block, _AFTER_MERGES)


def _paste_links(xml: str, edit: Edit, sheet: str, source: str | None) -> str:
    """Hyperlinks of a copy or move: the block's go with it (``location`` kept, captured)."""
    assert edit.box is not None
    box, target = edit.box, edit.target
    is_source, is_dest = _same(sheet, edit.sheet), _same(sheet, edit.to_sheet)
    raw = xml if is_source else source
    pattern = r"<hyperlink\b([^>]*?)\s*/>"
    taken = []
    if is_dest:
        for attrs in re.findall(pattern, raw or ""):
            ref = _attr(attrs, "ref")
            if ref and _within(_area_box(ref), box):
                if _attr(attrs, "r:id") is not None and not is_source:
                    continue  # refused (copy.hyperlink): its relationship is not written here
                taken.append(attrs)

    def keep(attrs: str) -> bool:
        b = _area_box(_attr(attrs, "ref") or "A1")
        if is_source and edit.kind == "move" and _within(b, box):
            return False
        return not (is_dest and _meets(b, target))  # not captured: a link written over goes

    kept = [f"<hyperlink{a}/>" for a in re.findall(pattern, xml) if keep(a)]
    added = [
        f"<hyperlink{_set_attr(a, 'ref', _box_text(_shifted(_area_box(ref), dr, dc)))}/>"
        for dr, dc in _tiles(edit)
        for a in taken
        if (ref := _attr(a, "ref") or "")
    ]
    every = kept + added
    if len(every) == len(re.findall(pattern, xml)) and not added:
        return xml
    block = f"<hyperlinks>{''.join(every)}</hyperlinks>" if every else ""
    if re.search(r"<hyperlinks\b", xml):
        return re.sub(r"<hyperlinks\b.*?</hyperlinks>", lambda _: block, xml, count=1, flags=re.S)
    return _insert_before(xml, block, _AFTER_MERGES[3:])


_RULE = r"<(conditionalFormatting|dataValidation)\b([^>]*?)(?:/>|>(.*?)</\1>)"
"""A conditional format or a validation: its attributes, its content. One may lack either: Excel
writes a pivot table's format whose items are gone without cells, and a validation that only shows
a message as an element without content (capture ``structure_rules``)."""


def _paste_formats(xml: str, edit: Edit, sheet: str, source: str | None, before: str) -> str:
    """Conditional formats and validation of a copy or move (plain forms; x14 forms moved only).

    Captured: a moved cell takes its rules with it, split from the rest as a shift splits them; a
    copied cell's conditional formats are new rules over the target, its validation the same
    validation over more cells; the cells written over lose their rules of a kind only when the
    block carries rules of that kind.
    """
    assert edit.box is not None
    box, target = edit.box, edit.target
    is_source, is_dest = _same(sheet, edit.sheet), _same(sheet, edit.to_sheet)
    dr, dc = edit.offset
    raw = before if is_source else (source or "")
    carries = (
        {
            kind: any(
                any(inside(box, r, c) for r, c in _cells_of(_attr(m.group(2), "sqref") or ""))
                for m in re.finditer(_RULE, raw, re.S)
                if m.group(1) == kind
            )
            for kind in ("conditionalFormatting", "dataValidation")
        }
        if is_dest
        else {}
    )
    moved_here = edit.kind == "move" and is_source and is_dest

    def placer(kind: str) -> Callable[[int, int], tuple[int, int] | None]:
        def place(r: int, c: int) -> tuple[int, int] | None:
            if edit.kind == "move" and is_source and inside(box, r, c):
                return (r + dr, c + dc) if is_dest else None
            if is_dest and carries.get(kind) and inside(target, r, c):
                return None
            return r, c

        return place

    def rule(m: re.Match[str]) -> str:
        kind, attrs, whole = m.group(1), m.group(2), m.group(0)
        old = _attr(attrs, "sqref")
        if not old:
            return whole
        formulas = [_unescape(x.group(3)) for x in re.finditer(_FORMULA, whole, re.S)]
        groups = _regroup(old, formulas, edit, sheet, True, place=placer(kind),
                          follows=kind == "dataValidation")  # fmt: skip
        if groups is None:
            return whole
        if len(groups) == 1 and groups[0][0]:
            groups = [(_ordered(old, edit, sheet, bool(carries.get(kind))), groups[0][1])]
        out = []
        for ranges, fs in groups:
            piece = whole.replace(f'sqref="{old}"', f'sqref="{ranges}"', 1)
            piece = _put_formulas(piece, fs)
            out.append(piece)
        return "".join(out)

    xml = re.sub(_RULE, rule, xml, flags=re.S)
    if not is_dest or moved_here:
        return _format_counts(xml)
    # new rules over the target: the block's own, each tile its own (not captured: a repeat)
    priority = max(
        (int(p) for p in re.findall(r'<cfRule\b[^>]*?\bpriority="(\d+)"', xml)), default=0
    )
    for m in re.finditer(_RULE, raw, re.S):
        kind, attrs, whole = m.group(1), m.group(2), m.group(0)
        old = _attr(attrs, "sqref") or ""
        cells = {(r, c) for r, c in _cells_of(old) if inside(box, r, c)}
        if not cells:
            continue
        part = _rectangles(cells)
        (r0, c0), (r1, c1) = _top_left(old), _top_left(part)
        formulas = [
            translate(_unescape(x.group(3)), r0 - 1, c0 - 1, r1 - 1, c1 - 1)
            for x in re.finditer(_FORMULA, whole, re.S)
        ]
        for tile in _tiles(edit):
            groups = _regroup(
                part,
                formulas,
                edit,
                edit.sheet,
                False,
                place=_shift_by(tile),
            )
            for ranges, fs in groups or []:
                if (
                    kind == "dataValidation"
                    and _same(edit.sheet, edit.to_sheet)
                    and edit.kind == "copy"
                ):
                    xml = _extend_validation(xml, old, ranges)
                    continue
                piece = whole.replace(f'sqref="{old}"', f'sqref="{ranges}"', 1)
                piece = _put_formulas(piece, fs)

                def bump(p: re.Match[str]) -> str:
                    nonlocal priority
                    priority += 1
                    return f'{p.group(1)}"{priority}"'

                piece = re.sub(r'(<cfRule\b[^>]*?\bpriority=)"\d+"', bump, piece)
                xml = _add_rule(xml, kind, piece)
    return _format_counts(xml)


def _put_formulas(piece: str, formulas: list[str]) -> str:
    """A rule's formulas replaced, in order, by ``formulas``."""
    it = iter(formulas)
    return re.sub(
        _FORMULA, lambda x: f"{x.group(1)}{_escape(next(it))}{x.group(4)}", piece, flags=re.S
    )


def _four(
    a: tuple[int, int, int, int], h: tuple[int, int, int, int]
) -> list[tuple[int, int, int, int]]:
    """``a`` without the rectangle ``h``: the pieces above, below, left and right of it."""
    h = (max(a[0], h[0]), max(a[1], h[1]), min(a[2], h[2]), min(a[3], h[3]))
    out = []
    if h[0] > a[0]:
        out.append((a[0], a[1], h[0] - 1, a[3]))
    if h[2] < a[2]:
        out.append((h[2] + 1, a[1], a[2], a[3]))
    if h[1] > a[1]:
        out.append((h[0], a[1], h[2], h[1] - 1))
    if h[3] < a[3]:
        out.append((h[0], h[3] + 1, h[2], a[3]))
    return out


def _ordered(old: str, edit: Edit, sheet: str, carries: bool) -> str:
    """A rule's ranges after a copy or move, in Excel's order (captured, ``structure_copy``).

    A cell keeps the rule unless it leaves (moved away) or is written over by a block carrying
    rules of the rule's kind, but by a moved cell of the same rule. Each range gives up its cells
    that lose the rule as pieces above, below, left and right of them; the cells that gain it
    follow, range by range.
    """
    assert edit.box is not None
    box, target = edit.box, edit.target
    leaving = edit.kind == "move" and _same(sheet, edit.sheet)
    landing = carries and _same(sheet, edit.to_sheet)
    arriving = leaving and _same(sheet, edit.to_sheet)
    dr, dc = edit.offset
    before = set(_cells_of(old))

    def kept(r: int, c: int) -> bool:
        if (landing or arriving) and inside(target, r, c):
            if arriving and inside(box, r - dr, c - dc) and (r - dr, c - dc) in before:
                return True
            if landing:
                return False
        if leaving and inside(box, r, c):
            return False
        return (r, c) in before

    pieces: list[tuple[int, int, int, int]] = []
    gained: list[tuple[int, int, int, int]] = []
    for area in old.split():
        a = _area_box(area)
        gone = {(r, c) for r, c in _cells_of(area) if not kept(r, c)}
        if not gone:
            pieces.append(a)
        else:
            rows, cols = [r for r, _ in gone], [c for _, c in gone]
            h = (min(rows), min(cols), max(rows), max(cols))
            if len(gone) == (h[2] - h[0] + 1) * (h[3] - h[1] + 1):
                pieces += _four(a, h)
            else:  # not captured: cells lost in no single rectangle
                rest = set(_cells_of(area)) - gone
                pieces += [_area_box(x) for x in _rectangles(rest).split()] if rest else []
        if arriving and _meets(a, box):
            part = (max(a[0], box[0]), max(a[1], box[1]), min(a[2], box[2]), min(a[3], box[3]))
            new = {
                (r + dr, c + dc)
                for r in range(part[0], part[2] + 1)
                for c in range(part[1], part[3] + 1)
                if (r + dr, c + dc) not in before
            }
            whole = (part[2] - part[0] + 1) * (part[3] - part[1] + 1)
            if len(new) == whole:
                gained.append(_shifted(part, dr, dc))
            elif new:
                gained += [_area_box(x) for x in _rectangles(new).split()]
    return " ".join(_box_text(b) for b in pieces + gained)


def _shift_by(d: tuple[int, int]) -> Callable[[int, int], tuple[int, int] | None]:
    def place(r: int, c: int) -> tuple[int, int] | None:
        return r + d[0], c + d[1]

    return place


def _extend_validation(xml: str, old: str, ranges: str) -> str:
    """The validation over ``old`` (as the block had it) given ``ranges`` too (captured)."""
    cells = set(_cells_of(old))
    for m in re.finditer(_RULE, xml, re.S):
        sq = _attr(m.group(2), "sqref") or ""
        if m.group(1) == "dataValidation" and (sq == old or cells & set(_cells_of(sq))):
            (r0, c0), (r1, c1) = _top_left(sq), _top_left(f"{sq} {ranges}")
            formulas = [
                translate(_unescape(x.group(3)), r0 - 1, c0 - 1, r1 - 1, c1 - 1)
                for x in re.finditer(_FORMULA, m.group(0), re.S)
            ]
            grown = m.group(0).replace(f'sqref="{sq}"', f'sqref="{sq} {ranges}"', 1)
            grown = _put_formulas(grown, formulas)
            return xml[: m.start()] + grown + xml[m.end() :]
    return xml


def _add_rule(xml: str, kind: str, piece: str) -> str:
    if kind == "conditionalFormatting":
        last = list(re.finditer(r"</conditionalFormatting>", xml))
        if last:
            at = last[-1].end()
            return xml[:at] + piece + xml[at:]
        return _insert_before(xml, piece, _AFTER_MERGES[2:])
    block = re.search(r"<dataValidations\b[^>]*>", xml)
    if block is not None:
        at = xml.index("</dataValidations>")
        return xml[:at] + piece + xml[at:]
    return _insert_before(
        xml, f'<dataValidations count="1">{piece}</dataValidations>', _AFTER_MERGES[3:]
    )


def _format_counts(xml: str) -> str:
    xml = re.sub(r"<dataValidations\b[^>]*>\s*</dataValidations>", "", xml)
    return re.sub(
        r'(<dataValidations\b[^>]*?count=)"\d+"',
        lambda m: f'{m.group(1)}"{len(re.findall(r"<dataValidation ", xml))}"',
        xml,
    )


_COMMENT = r'<((?:\w+:)?)comment\b[^>]*?ref="([A-Z]+\d+)"[^>]*?(?:/>|>.*?</\1comment>)'
_SHAPE = r"<(\w+):shape\b.*?</\1:shape>"


def _note_place(whole: str, vml: bool) -> tuple[int, int] | None:
    """The 1-based cell a note (comment element or VML shape) is on; ``None`` for other shapes."""
    if not vml:
        m = re.search(r'\bref="([A-Z]+\d+)"', whole)
        return _pos(m.group(1)) if m else None
    client = re.search(r'<(\w+):ClientData\b[^>]*?ObjectType="Note"', whole)
    if client is None:
        return None
    x = client.group(1)
    row = re.search(rf"<{x}:Row>(\d+)</{x}:Row>", whole)
    col = re.search(rf"<{x}:Column>(\d+)</{x}:Column>", whole)
    return (int(row.group(1)) + 1, int(col.group(1)) + 1) if row and col else None


def _note_moved(whole: str, vml: bool, dr: int, dc: int) -> str:
    """A note's element at its cell moved by (``dr``, ``dc``), its box with it (captured)."""
    place = _note_place(whole, vml)
    assert place is not None
    r, c = place[0] + dr, place[1] + dc
    if not vml:
        return re.sub(r'\bref="[A-Z]+\d+"', f'ref="{_letters(c)}{r}"', whole, count=1)
    x = re.search(r"<(\w+):ClientData\b", whole).group(1)  # type: ignore[union-attr]
    whole = re.sub(rf"<{x}:Row>\d+<", f"<{x}:Row>{r - 1}<", whole, count=1)
    whole = re.sub(rf"<{x}:Column>\d+<", f"<{x}:Column>{c - 1}<", whole, count=1)

    def box(b: re.Match[str]) -> str:
        v = [int(p) for p in b.group(2).split(",")]
        if len(v) != 8:
            return b.group(0)
        v[0], v[4], v[2], v[6] = v[0] + dc, v[4] + dc, v[2] + dr, v[6] + dr
        return f"{b.group(1)}{', '.join(map(str, v))}{b.group(3)}"

    return re.sub(rf"(<{x}:Anchor>\s*)([^<]*?)(\s*</{x}:Anchor>)", box, whole, count=1)


def _paste_notes(xml_bytes: bytes, edit: Edit, source: bytes | None, vml: bool) -> bytes:
    """A comments part or its VML after a copy or move of cells (capture ``structure_copy``).

    ``source`` is the source sheet's part when this part is the destination sheet's and the sheets
    differ; without it, a part of another sheet than the destination is the source's. The notes of
    the moved block go with their cells, their boxes moved as far; a copied note is a new note on
    its new cell, its box the source's moved as far (Excel lays out a new box: not reproduced); the
    notes on cells written over go.
    """
    assert edit.box is not None
    box, target = edit.box, edit.target
    same = _same(edit.sheet, edit.to_sheet)
    is_source = source is None
    is_dest = source is not None or same
    pattern = _SHAPE if vml else _COMMENT
    xml = xml_bytes.decode("utf-8")
    raw = xml if source is None else source.decode("utf-8")
    block = (
        [
            m.group(0)
            for m in re.finditer(pattern, raw, re.S)
            if (p := _note_place(m.group(0), vml)) is not None and inside(box, *p)
        ]
        if is_dest
        else []
    )
    if not vml and source is not None:
        block = _with_authors(block, raw, xml)
        xml = _authors_added(xml, raw, block)

    def keep(m: re.Match[str]) -> str:
        p = _note_place(m.group(0), vml)
        if p is None:
            return m.group(0)
        if is_source and edit.kind == "move" and inside(box, *p):
            return ""
        if is_dest and inside(target, *p):
            return ""
        return m.group(0)

    xml = re.sub(pattern, keep, xml, flags=re.S)
    if not block:
        return xml.encode("utf-8")
    ids = [int(i) for i in re.findall(r'\bid="_x0000_s(\d+)"', xml)]
    # a new shape takes an id of the block of 1024 the drawing declares (``o:idmap``), as Excel
    # numbers each drawing's shapes, past the ids of that block already taken
    idmap = re.search(r'<o:idmap\b[^>]*?\bdata="(\d+)', xml)
    declared = int(idmap.group(1)) if idmap else None
    own = [i for i in ids if declared is None or i // 1024 == declared]
    nxt = max(own, default=1024 if declared is None else declared * 1024) + 1
    added = []
    for dr, dc in _tiles(edit):
        for whole in block:
            moved = _note_moved(whole, vml, dr, dc)
            if vml and (edit.kind == "copy" or not same):
                moved = re.sub(r'\bid="_x0000_s\d+"', f'id="_x0000_s{nxt}"', moved, count=1)
                nxt += 1
            added.append(moved)
    text = "".join(added)
    if vml:
        at = xml.rindex("</xml>")
    else:
        if "</commentList>" not in xml:
            xml = re.sub(r"<commentList\s*/>", "<commentList></commentList>", xml, count=1)
        at = xml.index("</commentList>")
    return (xml[:at] + text + xml[at:]).encode("utf-8")


def _author_names(xml: str) -> list[str]:
    return [
        _unescape(a) for a in re.findall(r"<(?:\w+:)?author>(.*?)</(?:\w+:)?author>", xml, re.S)
    ]


def _with_authors(block: list[str], raw: str, xml: str) -> list[str]:
    """Notes from another part with ``authorId`` renumbered for this part's authors."""
    theirs, ours = _author_names(raw), _author_names(xml)
    out = []
    for whole in block:
        m = re.search(r'\bauthorId="(\d+)"', whole)
        if m is None or int(m.group(1)) >= len(theirs):
            out.append(whole)
            continue
        name = theirs[int(m.group(1))]
        k = (
            ours.index(name)
            if name in ours
            else len(ours) + sorted({n for n in theirs if n not in ours}).index(name)
        )
        out.append(whole.replace(m.group(0), f'authorId="{k}"', 1))
    return out


def _authors_added(xml: str, raw: str, block: list[str]) -> str:
    ours = _author_names(xml)
    new = sorted({n for n in _author_names(raw) if n not in ours})
    if not new:
        return xml
    text = "".join(f"<author>{_escape(n)}</author>" for n in new)
    if re.search(r"<authors\s*/>", xml):
        return re.sub(r"<authors\s*/>", f"<authors>{text}</authors>", xml, count=1)
    at = xml.index("</authors>")
    return xml[:at] + text + xml[at:]


def _moved_anchors(xml_bytes: bytes, edit: Edit) -> bytes:
    """A drawing's anchors after a move on their sheet: those starting in the block go along."""
    assert edit.box is not None
    box = edit.box
    dr, dc = edit.offset
    cell = re.compile(r"<((?:\w+:)?)(from|to)>(.*?)</\1\2>", re.S)

    def anchor(m: re.Match[str]) -> str:
        kind, body = m.group(2), m.group(4)
        if kind == "absoluteAnchor" or (_attr(m.group(3), "editAs") or "") == "absolute":
            return m.group(0)
        start = re.search(r"<((?:\w+:)?)from>.*?<\1col>(\d+)<.*?<\1row>(\d+)<", body, re.S)
        if start is None or not inside(box, int(start.group(3)) + 1, int(start.group(2)) + 1):
            return m.group(0)

        def marker(x: re.Match[str]) -> str:
            inner = re.sub(
                r"(<(?:\w+:)?col>)(\d+)<",
                lambda v: f"{v.group(1)}{int(v.group(2)) + dc}<",
                x.group(3),
            )
            inner = re.sub(
                r"(<(?:\w+:)?row>)(\d+)<", lambda v: f"{v.group(1)}{int(v.group(2)) + dr}<", inner
            )
            return f"<{x.group(1)}{x.group(2)}>{inner}</{x.group(1)}{x.group(2)}>"

        body = cell.sub(marker, body)
        return m.group(0)[: m.start(4) - m.start()] + body + m.group(0)[m.end(4) - m.start() :]

    return _ANCHOR.sub(anchor, xml_bytes.decode("utf-8")).encode("utf-8")


def _legacy_arrays(xml: str) -> list[tuple[int, int, int, int]]:
    """The ranges of a sheet's legacy array formulas (a dynamic array's cell carries ``cm``)."""
    out = []
    for m in _CELLS.finditer(xml):
        f = _F.search(m.group(3) or "")
        if f is None or _attr(f.group(1), "t") != "array" or _attr(m.group(1), "cm") is not None:
            continue
        ref = _attr(f.group(1), "ref")
        if ref:
            out.append(_area_box(ref))
    return out


def _paste_refusal(
    edit: Edit, sheet_xml: bytes, destination: bytes | None
) -> tuple[str, str] | None:
    """Why Excel makes no such copy or move (codes ``range.<what>``).

    Captured (``structure_copy``): a copy onto part of a merge or of a legacy array is refused; a
    move of part of a legacy array is not made. Not captured: a move onto part of a legacy array,
    taken as a copy onto one. A target past the grid has nowhere to go.
    """
    assert edit.box is not None
    target = edit.target
    if target[2] > MAX_ROW or target[3] > MAX_COL:
        return "range.off_grid", f"the target {_box_text(target)} runs past the grid"
    source = sheet_xml.decode("utf-8")
    there = source if destination is None else destination.decode("utf-8")
    moving = edit.kind == "move" and _same(edit.sheet, edit.to_sheet)
    for a in _legacy_arrays(there):
        if moving and _within(a, edit.box):
            continue  # the array moved itself
        if _meets(a, target) and not _within(a, target):
            return "range.legacy_array", f"the target meets part of the array {_box_text(a)}"
    if edit.kind == "copy":
        for area in re.findall(r'<mergeCell ref="([^"]*)"', there):
            b = _area_box(area)
            if _meets(b, target) and not _within(b, target):
                return "range.merged", f"the target meets part of the merged cells {area}"
    else:
        # captured (structure_paste, both platforms): "We can't do that to a merged cell"
        for area in re.findall(r'<mergeCell ref="([^"]*)"', source):
            b = _area_box(area)
            if _meets(b, edit.box) and not _within(b, edit.box):
                return "range.merged", f"the cells moved hold part of the merged cells {area}"
        for a in _legacy_arrays(source):
            if _meets(a, edit.box) and not _within(a, edit.box):
                return (
                    "range.legacy_array",
                    f"the cells moved hold part of the array {_box_text(a)}",
                )
    return None


def _paste_threads(xml_bytes: bytes, edit: Edit) -> bytes:
    assert edit.box is not None
    box, target = edit.box, edit.target
    same = _same(edit.sheet, edit.to_sheet)
    dr, dc = edit.offset

    def comment(m: re.Match[str]) -> str:
        r, c = _pos(m.group(3))
        if edit.kind == "move" and inside(box, r, c):
            if not same:
                return m.group(0)  # refused (copy.threaded_comments): left as it is
            return m.group(0).replace(m.group(2), f'ref="{_letters(c + dc)}{r + dr}"', 1)
        if same and inside(target, r, c):
            return ""
        return m.group(0)

    xml = re.sub(
        r'<((?:\w+:)?)threadedComment\b[^>]*?(ref="([A-Z]+\d+)")[^>]*?'
        r"(?:/>|>.*?</\1threadedComment>)",
        comment,
        xml_bytes.decode("utf-8"),
        flags=re.S,
    )
    return xml.encode("utf-8")


def _sheet_copy(xml_bytes: bytes, edit: Edit) -> bytes:
    """A sheet's copy's part: the source's with the sheet renamed the copy in its formulas.

    Captured (``structure_paste``, both platforms): Excel's copy keeps none of the sheet's ignored
    errors, and lists its merges by their first cell, row by row.
    """
    rename = Edit("rename", edit.sheet, name=edit.name)
    copied = edit_sheet(xml_bytes, rename, sheet=edit.name, edited=False)
    for old, new in edit.renames:  # the sheet's tables, copied under new names
        table = Edit("rename_table", edit.name, table=old, name=new)
        copied = edit_sheet(copied, table, sheet=edit.name, edited=False)
    xml = copied.decode("utf-8")
    xml = re.sub(
        r"<ignoredErrors\b.*?</ignoredErrors>|<ignoredErrors\b[^>]*/>", "", xml, flags=re.S
    )
    merges = re.findall(r'<mergeCell ref="([^"]*)"\s*/>', xml)
    if merges:
        ordered = sorted(merges, key=lambda a: _area_box(a)[:2])
        it = iter(ordered)
        xml = re.sub(
            r'<mergeCell ref="[^"]*"\s*/>', lambda _: f'<mergeCell ref="{next(it)}"/>', xml
        )
    return xml.encode("utf-8")


def _copy_sheet_book(xml: str, edit: Edit, relationship: str) -> str:
    """``workbook.xml`` with ``edit.sheet`` copied as ``edit.name`` (capture ``structure_copy``).

    The copy's entry goes where ``edit.sheets`` puts it, with the next free ``sheetId``; names
    local to a later sheet, and the active and first tabs, keep their sheets. The sheet's own
    names are copied to the copy, and the workbook's names that read the sheet become the copy's,
    each reading the copy (``_mover.copied``).
    """
    entries = list(re.finditer(r"<sheet\b[^>]*/>", xml))
    names = [_unescape(_attr(m.group(0), "name") or "") for m in entries]
    after = [s for s in edit.sheets if not _same(s, edit.name)]
    if [s.casefold() for s in after] != [s.casefold() for s in names]:
        raise ValueError(f"{list(edit.sheets)!r} is not the sheets {names!r} and the copy")
    at = next(k for k, s in enumerate(edit.sheets) if _same(s, edit.name))
    source = next(k for k, s in enumerate(names) if _same(s, edit.sheet))
    ids = [int(i) for i in re.findall(r'<sheet\b[^>]*?\bsheetId="(\d+)"', xml)]
    quoted = _escape(edit.name).replace('"', "&quot;")
    entry = f'<sheet name="{quoted}" sheetId="{max(ids, default=0) + 1}" r:id="{relationship}"/>'
    place = entries[at].start() if at < len(entries) else entries[-1].end()
    xml = xml[:place] + entry + xml[place:]
    order = tuple(names)

    def name(m: re.Match[str]) -> str:
        attrs, text = m.group(1), _unescape(m.group(2))
        local = _attr(attrs, "localSheetId")
        if local is not None and int(local) >= at:
            attrs = _set_attr(attrs, "localSheetId", str(int(local) + 1))
        whole = f"<definedName{attrs}>{m.group(2)}</definedName>"
        new_text, reads = copied(text, edit.sheet, edit.name, order)
        if (local is not None and int(local) == source) or (local is None and reads):
            mine = _set_attr(m.group(1), "localSheetId", str(at))
            whole += f"<definedName{mine}>{_escape(new_text)}</definedName>"
        return whole

    xml = re.sub(r"<definedName\b([^>]*)>(.*?)</definedName>", name, xml, flags=re.S)

    def tab(m: re.Match[str]) -> str:
        k = int(m.group(2))
        return f'{m.group(1)}"{k + 1 if k >= at else k}"'

    return re.sub(r'(<workbookView\b[^>]*?\b(?:activeTab|firstSheet)=)"(\d+)"', tab, xml)


# A sheet's sparklines, ignored errors and protected ranges (capture ``structure_ranges``)

_SPARKLINE = re.compile(r"<x14:sparkline>(.*?)</x14:sparkline>", re.S)
_XM_F = re.compile(r"<xm:f>(.*?)</xm:f>", re.S)
_XM_SQREF = re.compile(r"<xm:sqref>(.*?)</xm:sqref>", re.S)


def _sparklines(xml: str, edit: Edit, sheet: str, moves: bool) -> str:
    """Each sparkline's data moved as a reference, and on the edited sheet its cell.

    Captured (``structure_ranges``, ``structure_sparklines``): a sparkline whose cell is deleted
    goes; one whose data is wholly deleted stays without data, as Excel writes one that never had
    any; rows or columns inserted, or cells shifted in, after a sparkline's cell give the new cells
    one each, their data the one before's moved as far (as a cell's format is given), none if it has
    none. A group's date axis moves as a reference too, and stays without dates when they are gone.
    """
    if "<x14:sparkline>" not in xml:
        return xml

    def moved(data: str) -> str | None:
        new = move(data, edit, host=None, legacy=False)
        return None if new != data and "#REF!" in new else new

    def dates(m: re.Match[str]) -> str:
        new = moved(_unescape(m.group(1)))
        return "" if new is None else f"<xm:f>{_escape(new)}</xm:f>"

    def group(g: re.Match[str]) -> str:
        out: list[str] = []
        for s in _SPARKLINE.finditer(g.group(2)):
            f, at = _XM_F.search(s.group(1)), _XM_SQREF.search(s.group(1))
            if at is None:  # on no cell: not seen, kept
                out.append(s.group(0))
                continue
            data = None if f is None else moved(_unescape(f.group(1)))
            here = _pos(at.group(1).strip())
            place = _cell_after(edit, *here) if moves else here
            if place is None:
                continue
            out.append(_spark(data, place))
            if moves and edit.count > 0 and edit.kind in ("rows", "columns"):
                rows = edit.kind == "rows"
                line, across = (place[0], place[1]) if rows else (place[1], place[0])
                inside_span = edit.span is None or edit.span[0] <= across <= edit.span[1]
                if line == edit.at - 1 and inside_span:
                    for k in range(1, edit.count + 1):
                        dr, dc = (k, 0) if rows else (0, k)
                        grown = None if data is None else translate(data, 0, 0, dr, dc)
                        out.append(_spark(grown, (place[0] + dr, place[1] + dc)))
        if not out:
            return ""
        return f"{_XM_F.sub(dates, g.group(1))}{''.join(out)}{g.group(3)}"

    xml = re.sub(
        r"(<x14:sparklineGroup\b.*?<x14:sparklines>)(.*?)(</x14:sparklines>\s*"
        r"</x14:sparklineGroup>)",
        group,
        xml,
        flags=re.S,
    )
    xml = re.sub(
        r"<ext\b[^>]*>\s*<x14:sparklineGroups\b[^>]*>\s*</x14:sparklineGroups>\s*</ext>", "", xml
    )  # the extension of a sheet left with no sparkline goes (capture structure_sparklines)
    return re.sub(r"<extLst>\s*</extLst>", "", xml)


_SPARK_EXT = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
_X14_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XM_NS = "http://schemas.microsoft.com/office/excel/2006/main"
_GROUP = re.compile(
    r"(<x14:sparklineGroup\b.*?<x14:sparklines>)(.*?)(</x14:sparklines>\s*</x14:sparklineGroup>)",
    re.S,
)


def _paste_sparklines(xml: str, edit: Edit, sheet: str, source: str) -> str:
    """The sparklines of a sheet a copy or move writes to or takes from.

    ``source`` is the source sheet's XML before the edit. Captured (``structure_sparklines``, both
    platforms): what is pasted over a sparkline's cell takes it away; a sparkline moved on its sheet
    stays in its group, its data as it was, and one moved to another sheet goes; a copy makes a
    group of each group it copies from, its settings, data and dates read as relative references
    from the new cells, on another sheet the data the source sheet names naming that sheet. Data and
    dates moved are followed (``_sparklines``).
    """
    assert edit.box is not None
    xml = _sparklines(xml, edit, sheet, False)
    box, tiles = edit.box, _tiles(edit)
    same = _same(edit.sheet, edit.to_sheet)
    taken = edit.kind == "move" and _same(sheet, edit.sheet)
    pasted = _same(sheet, edit.to_sheet)
    over = [(box[0] + a, box[1] + b, box[2] + a, box[3] + b) for a, b in tiles] if pasted else []
    if "<x14:sparkline>" in xml and (taken or over):

        def group(g: re.Match[str]) -> str:
            out: list[str] = []
            for s in _SPARKLINE.finditer(g.group(2)):
                at = _XM_SQREF.search(s.group(1))
                if at is None:
                    out.append(s.group(0))
                    continue
                r, c = _pos(at.group(1).strip())
                if taken and inside(box, r, c):
                    if same:
                        f = _XM_F.search(s.group(1))
                        data = None if f is None else _unescape(f.group(1))
                        out.append(_spark(data, (r + tiles[0][0], c + tiles[0][1])))
                    continue
                if any(inside(t, r, c) for t in over):
                    continue
                out.append(s.group(0))
            return f"{g.group(1)}{''.join(out)}{g.group(3)}" if out else ""

        xml = _GROUP.sub(group, xml)
        xml = re.sub(
            r"<ext\b[^>]*>\s*<x14:sparklineGroups\b[^>]*>\s*</x14:sparklineGroups>\s*</ext>",
            "",
            xml,
        )
        xml = re.sub(r"<extLst>\s*</extLst>", "", xml)
    if edit.kind != "copy" or not pasted or "<x14:sparkline>" not in source:
        return xml
    rename = None if same else Edit("rename", edit.sheet, name=edit.to_sheet)

    def copied(text: str, dr: int, dc: int) -> str:
        moved = translate(text, 0, 0, dr, dc)
        return moved if rename is None else move(moved, rename, host=None, legacy=False)

    made: list[str] = []
    for g in _GROUP.finditer(source):
        for dr, dc in tiles:
            lines: list[str] = []
            for s in _SPARKLINE.finditer(g.group(2)):
                at = _XM_SQREF.search(s.group(1))
                if at is None:
                    continue
                r, c = _pos(at.group(1).strip())
                if inside(box, r, c):
                    f = _XM_F.search(s.group(1))
                    data = None if f is None else copied(_unescape(f.group(1)), dr, dc)
                    lines.append(_spark(data, (r + dr, c + dc)))
            if lines:
                head = _XM_F.sub(
                    lambda m, dr=dr, dc=dc: (
                        f"<xm:f>{_escape(copied(_unescape(m.group(1)), dr, dc))}</xm:f>"
                    ),
                    g.group(1),
                )
                made.append(head + "".join(lines) + g.group(3))
    if not made:
        return xml
    groups = re.search(r"<x14:sparklineGroups\b[^>]*>", xml)
    if groups is not None:
        return xml[: groups.end()] + "".join(made) + xml[groups.end() :]
    ext = (
        f'<ext uri="{_SPARK_EXT}" xmlns:x14="{_X14_NS}"><x14:sparklineGroups xmlns:xm="{_XM_NS}">'
        f"{''.join(made)}</x14:sparklineGroups></ext>"
    )
    if "</extLst>" in xml:
        return xml.replace("</extLst>", ext + "</extLst>", 1)
    return xml.replace("</worksheet>", f"<extLst>{ext}</extLst></worksheet>", 1)


def _spark(data: str | None, place: tuple[int, int]) -> str:
    cell = f"{_letters(place[1])}{place[0]}"
    reads = "" if data is None else f"<xm:f>{_escape(data)}</xm:f>"
    return f"<x14:sparkline>{reads}<xm:sqref>{cell}</xm:sqref></x14:sparkline>"


def _cell_ranges(xml: str, edit: Edit, sheet: str) -> str:
    """The edited sheet's ignored errors and protected ranges after its rows or columns move.

    Captured: an ignored error's ranges are split where the edit cuts them and never grow (see
    :func:`_pieces`); a protected range moves as a reference (an insertion inside it grows it),
    but where cells shifted across a span cut it, cell by cell. A range left with no cell goes.
    Not reproduced: the order Excel lists a protected range's pieces in.
    """

    def cells(sqref: str) -> str:
        if edit.span is None:
            kept = [a for a in (_area(r, edit, sheet) for r in sqref.split()) if a is not None]
            return " ".join(kept)
        moved = set()
        for r, c in _cells_of(sqref):
            new = _cell_after(edit, r, c)
            if new is not None:
                moved.add(new)
        return _rectangles(moved) if moved else ""

    def ignored(m: re.Match[str]) -> str:
        new = _pieces(_attr(m.group(1), "sqref") or "", edit)
        return f"<ignoredError{_set_attr(m.group(1), 'sqref', new)}/>" if new else ""

    def protected(m: re.Match[str]) -> str:
        new = cells(_attr(m.group(1), "sqref") or "")
        if not new:
            return ""
        return f"<protectedRange{_set_attr(m.group(1), 'sqref', new)}{m.group(2)}"

    xml = re.sub(r"<ignoredError\b([^>]*?)\s*/>", ignored, xml)
    xml = re.sub(r"<ignoredErrors>\s*</ignoredErrors>", "", xml)
    xml = re.sub(
        r"<protectedRange\b([^>]*?)(\s*/>|>.*?</protectedRange>)", protected, xml, flags=re.S
    )
    xml = re.sub(r"<protectedRanges>\s*</protectedRanges>", "", xml)
    return _watches_and_scenarios(xml, edit, sheet)


Rect = tuple[int, int, int, int]


def _minus(a: Rect, b: Rect) -> list[Rect]:
    """``a`` without ``b``: the pieces above, below, left and right of it, in that order."""
    if not _meets(a, b):
        return [a]
    r1, r2 = max(a[0], b[0]), min(a[2], b[2])
    pieces = [
        (a[0], a[1], b[0] - 1, a[3]),
        (b[2] + 1, a[1], a[2], a[3]),
        (r1, a[1], r2, b[1] - 1),
        (r1, b[3] + 1, r2, a[3]),
    ]
    return [p for p in pieces if p[0] <= p[2] and p[1] <= p[3]]


def _pieces(sqref: str, edit: Edit) -> str:
    """An ignored error's ranges after rows or columns, or cells across a span, move.

    Captured (``structure_ranges``, ``structure_paste``), range by range: deleted cells are taken
    out first, leaving the pieces above, below, left and right of them; then the part of each
    piece that moves is moved. The first piece, or the moved part, keeps the range's place in the
    list; every other piece goes to its end, in that order. Pieces are never joined.
    """
    rows = edit.kind == "rows"
    lo, hi = edit.span or (1, MAX_COL if rows else MAX_ROW)
    last = MAX_ROW if rows else MAX_COL

    def region(first: int) -> Rect:
        return (first, lo, last, hi) if rows else (lo, first, hi, last)

    deleted = region(edit.at) if edit.count < 0 else None
    if deleted is not None:
        end = edit.at - edit.count - 1
        deleted = (edit.at, lo, end, hi) if rows else (lo, edit.at, hi, end)
    shifting = region(edit.at - edit.count if edit.count < 0 else edit.at)
    kept: list[Rect] = []
    later: list[Rect] = []
    for area in sqref.split():
        b = _area_box(area)
        pieces = _minus(b, deleted) if deleted is not None else [b]
        for k, piece in enumerate(pieces):
            if _meets(piece, shifting):
                moved = (
                    max(piece[0], shifting[0]),
                    max(piece[1], shifting[1]),
                    min(piece[2], shifting[2]),
                    min(piece[3], shifting[3]),
                )
                d = edit.count
                new = (
                    (moved[0] + d, moved[1], moved[2] + d, moved[3])
                    if rows
                    else (moved[0], moved[1] + d, moved[2], moved[3] + d)
                )
                (kept if k == 0 else later).append(new)
                later += _minus(piece, shifting)
            else:
                (kept if k == 0 else later).append(piece)
    out = [p for p in kept + later if p[2] <= MAX_ROW and p[3] <= MAX_COL]
    return " ".join(_box_text(p) for p in out)


def _watches_and_scenarios(xml: str, edit: Edit, sheet: str) -> str:
    """The edited sheet's cell watches, scenarios' input cells and web publish items.

    Captured (``structure_extras``): a cell watch and a scenario's input cell move as their cell;
    a deleted cell's input cell goes, its watch stays where it was; a web publish item's source
    range moves as a reference. The scenarios' result cells and the data consolidation's
    references are left as they are.
    """

    def cell_of(m: re.Match[str], tag: str) -> str:
        ref = _attr(m.group(1), "r")
        new = _cell_after(edit, *_pos(ref)) if ref else None
        if new is None:
            return m.group(0) if tag == "cellWatch" else ""
        return f"<{tag}{_set_attr(m.group(1), 'r', f'{_letters(new[1])}{new[0]}')}{m.group(2)}"

    xml = re.sub(r"<cellWatch\b([^>]*?)(\s*/>)", lambda m: cell_of(m, "cellWatch"), xml)
    xml = re.sub(r"<cellWatches>\s*</cellWatches>", "", xml)

    def scenario(m: re.Match[str]) -> str:
        body = re.sub(
            r"<inputCells\b([^>]*?)(\s*/>)", lambda c: cell_of(c, "inputCells"), m.group(2)
        )
        count = len(re.findall(r"<inputCells\b", body))
        if not count:
            return ""  # not captured: a scenario left with no input cell goes
        return f"<scenario{_set_attr(m.group(1), 'count', str(count))}>{body}</scenario>"

    xml = re.sub(r"<scenario\b([^>]*)>(.*?)</scenario>", scenario, xml, flags=re.S)

    def published(m: re.Match[str]) -> str:
        ref = _attr(m.group(1), "sourceRef")
        new = _area(ref, edit, sheet) if ref else None
        if new is None:
            return m.group(0)  # not captured: a source range wholly deleted is left
        return f"<webPublishItem{_set_attr(m.group(1), 'sourceRef', new)}{m.group(2)}"

    return re.sub(r"<webPublishItem\b([^>]*?)(\s*/>)", published, xml)


def _sort_state(xml: str, edit: Edit, sheet: str) -> str:
    """The sheet's own sort state (not an auto filter's) after its rows or columns move.

    Captured (``structure_sort``, a sort Excel made): its range and each condition's move as
    references; deleting a sorted column removes the sort state.
    """
    head = xml.find("<sortState")
    if head < 0 or ("<autoFilter" in xml[:head] and "</autoFilter>" in xml[head:]):
        return xml
    found = re.search(r"<sortState\b([^>]*?)(/>|>(.*?)</sortState>)", xml[head:], re.S)
    if found is None:
        return xml
    start, end = head + found.start(), head + found.end()
    ref = _attr(found.group(1), "ref")
    new = _area(ref, edit, sheet) if ref else None
    if ref and new is None:
        return xml[:start] + xml[end:]  # not captured: the range wholly deleted
    gone = False

    def condition(m: re.Match[str]) -> str:
        nonlocal gone
        c_ref = _attr(m.group(1), "ref")
        c_new = _area(c_ref, edit, sheet) if c_ref else c_ref
        if c_ref and c_new is None:
            gone = True
            return ""
        return m.group(0).replace(f'ref="{c_ref}"', f'ref="{c_new}"', 1)

    body = re.sub(r"<sortCondition\b([^>]*?)(/>|>.*?</sortCondition>)", condition, found.group(0))
    if gone:
        return xml[:start] + xml[end:]
    if ref and new is not None:
        body = body.replace(f'ref="{ref}"', f'ref="{new}"', 1)
    return xml[:start] + body + xml[end:]


def _paste_gap(
    edit: Edit,
    sheet_xml: bytes,
    tables: Sequence[bytes],
    destination: bytes | None,
    destination_tables: Sequence[bytes],
    threaded_comments: bytes | None,
    drawing: bytes | None,
) -> Iterator[tuple[str, str]]:
    """Each gap of a copy or move Excel makes: new parts this module does not write (``copy.``).

    The caller makes these itself, or not at all: a table a copied block holds (Excel makes a new
    one) or a paste onto or beside a table (Excel grows it); a threaded comment copied, or moved
    to another sheet; a hyperlink to a file or address, or a drawing anchored in the block, going
    to another sheet (a drawing copied too); a conditional format left naming another sheet,
    which Excel writes in its x14 form.
    """
    assert edit.box is not None
    box, target = edit.box, edit.target
    same = _same(edit.sheet, edit.to_sheet)
    for part in tables:
        t = _table(part.decode("utf-8"))
        if edit.kind == "copy" and _within((t.r1, t.c1, t.r2, t.c2), box):
            yield "copy.table", f"the copied cells hold the table {t.name}, a new part to make"
    for part in destination_tables if destination is not None else tables:
        t = _table(part.decode("utf-8"))
        b = (t.r1, t.c1, t.r2, t.c2)
        if edit.kind == "move" and same and _within(b, box):
            continue  # the table moves whole
        grown = (b[0], b[1], b[2] + 1, b[3] + 1)  # its cells, the row below and column after
        if _meets(grown, target):
            yield "copy.table_growth", f"the target meets the table {t.name}, which Excel grows"
    if threaded_comments is not None and (edit.kind == "copy" or not same):
        for ref in re.findall(
            r'<(?:\w+:)?threadedComment\b[^>]*?\bref="([A-Z]+\d+)"', threaded_comments.decode()
        ):
            if inside(box, *_pos(ref)):
                yield "copy.threaded_comments", f"the thread on {ref} is not copied or moved here"
    source = sheet_xml.decode("utf-8")
    if not same:
        for attrs in re.findall(r"<hyperlink\b([^>]*?)\s*/>", source):
            ref = _attr(attrs, "ref")
            if ref and _attr(attrs, "r:id") is not None and _meets(_area_box(ref), box):
                yield (
                    "copy.hyperlink",
                    f"the link at {ref} needs a relationship on the other sheet",
                )
    if drawing is not None and (edit.kind == "copy" or not same):
        for m in _ANCHOR.finditer(drawing.decode("utf-8")):
            if m.group(2) == "absoluteAnchor" or _attr(m.group(3), "editAs") == "absolute":
                continue
            start = re.search(
                r"<((?:\w+:)?)from>.*?<\1col>(\d+)<.*?<\1row>(\d+)<", m.group(4), re.S
            )
            if start and inside(box, int(start.group(3)) + 1, int(start.group(2)) + 1):
                yield (
                    "copy.drawing",
                    "a drawing anchored in the cells goes with them as a new part",
                )
    if edit.kind == "move" and not same:
        for m in re.finditer(_FORMULA, source, re.S):
            text = _unescape(m.group(3))
            if move(text, edit, host=edit.sheet, legacy=False, absolute_only=True) != text:
                yield (
                    "copy.conditional_format",
                    "a rule or validation left reading the other sheet, which Excel writes as x14",
                )


def _in_table(edit: Edit, t: _Table) -> tuple[int, int] | None:
    """The span cells shifted inside table ``t`` take, as Excel makes them; ``None`` otherwise.

    Captured (``structure_tables``): cells shifted down inside a table's data rows, its columns
    or fewer, insert table rows (the person's Insert > Cells; across the table's width the object
    model's too), and cells deleted with a shift up delete them: the span widens to the table's
    columns. Cells shifted right inside its rows insert table columns, and cells deleted with a
    shift left delete them: the span widens to the table's rows (Excel's Insert Table Rows Above,
    Insert Table Columns to the Left, Delete Table Rows and Delete Table Columns, the range giving
    the count: capture ``structure_table_commands``); a range from inside the table past its last
    column inserts as many table columns, and one at its first column grows it from there. Cells
    partly outside it otherwise (starting before it, or across its header or past its last data
    row) are not.
    """
    assert edit.span is not None
    first, last = t.r1 + t.header, t.r2 - t.totals
    end = edit.at - edit.count - 1
    if edit.kind == "rows":
        inside = t.c1 <= edit.span[0] and edit.span[1] <= t.c2
        if edit.count > 0 and inside and first <= edit.at <= last:
            return t.c1, t.c2
        if edit.count < 0 and inside and first <= edit.at and end <= last:
            return t.c1, t.c2
        return None
    inside = first <= edit.span[0] and edit.span[1] <= last
    if edit.count < 0 and inside and t.c1 <= edit.at and end <= t.c2:
        return t.r1, t.r2
    if edit.count > 0 and inside and t.c1 <= edit.at <= t.c2:
        return t.r1, t.r2  # Insert Table Columns to the Left (capture structure_table_commands)
    return None


def _frozen(xml: str, edit: Edit) -> str:
    """The sheet's frozen panes after whole rows or columns move (capture ``structure_views``).

    The split (``ySplit`` frozen rows, ``xSplit`` frozen columns) follows the first unfrozen line
    as a reference: lines inserted at or before it, or deleted before it, change it; deleting it
    leaves one line fewer frozen than its deletion would. Nothing else in a view moves: its top
    left cell and selections stay, as do custom views; the pane's own top left cell, where Excel's
    window scrolled it, is kept (not reproduced).
    """
    attr = "ySplit" if edit.kind == "rows" else "xSplit"

    def pane(m: re.Match[str]) -> str:
        attrs = m.group(1)
        if _attr(attrs, "state") not in ("frozen", "frozenSplit"):
            return m.group(0)
        value = _attr(attrs, attr)
        if value is None:
            return m.group(0)
        split = int(float(value))
        first = split + 1
        if edit.count > 0:
            new = split + edit.count if edit.at <= first else split
        else:
            end = edit.at - edit.count - 1
            if edit.at <= first <= end:
                new = max(0, edit.at - 2)  # captured for one line deleted at the boundary
            elif end < first:
                new = split + edit.count
            else:
                new = split
        return f"<pane{_set_attr(attrs, attr, str(new))}{m.group(2)}"

    return re.sub(r"<pane\b([^>]*?)(\s*/>)", pane, xml)


# A formula entered in a table column (capture structure_table_names)


def fill_table_column(
    sheet_xml: bytes, table_xml: bytes, cell: str, formula: str, sheet: str
) -> tuple[bytes, bytes] | None:
    """The sheet and table parts after ``formula`` fills a table column from ``cell``.

    ``None`` when Excel sets the one cell: ``cell`` is not in a data row of the table, or its
    column holds something in another data row and is not a calculated column.
    """
    sheet_text, table_text = sheet_xml.decode("utf-8"), table_xml.decode("utf-8")
    t = _table(table_text)
    row, col = _pos(cell)
    top, bottom = t.r1 + t.header, t.r2 - t.totals
    if not (top <= row <= bottom and t.c1 <= col <= t.c2) or top == bottom:
        return None
    k = col - t.c1
    found = list(_CALCULATED.finditer(table_text))
    calculated = k < len(found) and "calculatedColumnFormula" in (found[k].group(2) or "")
    if not calculated:
        for m in _CELLS.finditer(sheet_text):
            r, c = _pos(_attr(m.group(1), "r") or "A1")
            if c == col and top <= r <= bottom and r != row and _HELD.search(m.group(3) or ""):
                return None
    text = qualify(formula, {t.name.casefold(): _geometry(t, sheet)}, _geometry(t, sheet))
    rows = range(top, bottom + 1)
    own = {r: translate(text, row - 1, col - 1, r - 1, col - 1) for r in rows}
    cells: dict[str, str | _Formula | None] = {}
    letter = _letters(col)
    if "[" in text or len(set(own.values())) == 1:  # captured: structured ones written plainly
        cells.update({f"{letter}{r}": _Formula(own[r]) for r in rows})
    else:  # captured: an A1 formula shared over the column
        ids = [int(x) for x in re.findall(r'<f\b[^>]*?\bsi="(\d+)"', sheet_text)]
        si = str(max(ids, default=-1) + 1)
        box = f"{letter}{top}:{letter}{bottom}"
        cells[f"{letter}{top}"] = _Formula(own[top], f' t="shared" ref="{box}" si="{si}"')
        cells.update({f"{letter}{r}": _Formula("", f' t="shared" si="{si}"') for r in rows[1:]})
    sheet_text = _set_cells(sheet_text, cells)
    stored = f"<calculatedColumnFormula>{_escape(own[top])}</calculatedColumnFormula>"
    m = found[k]
    whole = m.group(0)
    if m.group(2) is None:  # <tableColumn .../>
        new = f"{whole[:-2]}>{stored}</{m.group(1)}tableColumn>"
    elif calculated:
        new = re.sub(
            r"<((?:\w+:)?)calculatedColumnFormula\b[^>]*>.*?</\1calculatedColumnFormula>",
            lambda _: stored,
            whole,
            count=1,
            flags=re.S,
        )
    else:
        at = whole.index(">") + 1
        new = whole[:at] + stored + whole[at:]
    table_text = table_text[: m.start()] + new + table_text[m.end() :]
    return sheet_text.encode("utf-8"), table_text.encode("utf-8")


def qualify_formula(
    formula: str, tables: Iterable[tuple[str, bytes]], sheet: str, cell: str
) -> str:
    """A formula's file form with its structured references named as Excel stores them.

    ``tables`` are every table part of the workbook with its sheet's name; ``cell`` on ``sheet``
    is where the formula is entered, whose table an unqualified reference reads.

    Raises:
        ValueError: A reference naming no table where the cell is in none.
    """
    places: dict[str, TableInfo] = {}
    host = None
    row, col = _pos(cell)
    for where, part in tables:
        t = _table(part.decode("utf-8"))
        info = _geometry(t, where)
        places[t.name.casefold()] = info
        if _same(where, sheet) and t.r1 <= row <= t.r2 and t.c1 <= col <= t.c2:
            host = info
    return qualify(formula, places, host)
