"""A structural edit applied to a sheet's XML and the workbook's, as Excel applies it.

Internal: the layer an editor builds on (capture ``structure_edits``). Each function takes a
part's bytes and returns its new bytes; nothing here opens or writes a package, so an editor
writes the parts through its own part layer. Text outside what an edit changes is kept byte for
byte.

- :func:`refusal`: why Excel would not make an edit on a sheet (an insertion through a legacy
  array or pushing cells off the grid), or why it would silently make none (a deletion through
  part of a legacy array).
- :func:`edit_sheet`: on the edited sheet, whole rows or columns renumbered (rows, cells,
  ``<dimension>``, ``<col>``, merges, hyperlinks' cells, whose ``location`` is never rewritten);
  on every sheet, each formula's references moved (``_mover.move``), legacy and dynamic arrays'
  ``ref`` with them, and each shared formula kept shared where its cells still read as the moved
  master read from their new places, re-mastered at its first cell left, the rest written plainly;
  conditional formats and validation, x14 halves included: each cell's rule moved as a cell
  formula, cells inserted inside a range or just past its end given the rule of the cell before
  them, and the rule split into one per group of cells that now read alike, as Excel splits it (a
  rule over more than 4,096 cells is moved by its top-left alone; two rules that became alike are
  not merged, as Excel merges them).
- :func:`edit_workbook`: defined names moved; a renamed sheet's name; a deleted sheet's entry
  removed, its print names with it and its other names made the workbook's.

Not here (the editor's later layers): tables, charts, drawings and notes; cells shifted across a
span (formulas move, cells are not renumbered); the parts a deleted sheet leaves.
"""

from __future__ import annotations

import re
from dataclasses import dataclass

from xlrecalc._formula._fastkey import translate
from xlrecalc._grammar._mover import MAX_COL, MAX_ROW, Edit, move
from xlrecalc._grammar._mover import _point as point
from xlrecalc._grammar._mover import _span as span

__all__ = ["Edit", "edit_sheet", "edit_workbook", "refusal"]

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


def _new_pos(edit: Edit, row: int, col: int, renumber: bool) -> tuple[int, int] | None:
    """A cell's place after the edit; ``None`` when deleted."""
    if not renumber or edit.kind not in ("rows", "columns") or edit.span is not None:
        return row, col
    if edit.kind == "rows":
        r = point(edit.at, edit.count, MAX_ROW, row)
        return None if r is None else (r, col)
    c = point(edit.at, edit.count, MAX_COL, col)
    return None if c is None else (row, c)


def _area(text: str, edit: Edit, sheet: str) -> str | None:
    """A range or cell of this sheet (``B12:C13``) moved; ``None`` when gone."""
    moved = move(text, edit, host=sheet, legacy=False)
    return None if "#REF!" in moved else moved


def refusal(edit: Edit, sheet_xml: bytes) -> str | None:
    """Why Excel makes no such edit on this sheet, or ``None`` when it makes it.

    Captured: an insertion through a legacy array (not at its first row or column) or one that
    pushes a cell with content off the grid is refused; a deletion of part of a legacy array is
    silently not made. Not captured: the same for columns, which follow the rows' rule.
    """
    if edit.kind not in ("rows", "columns"):
        return None
    xml = sheet_xml.decode("utf-8")
    rows = edit.kind == "rows"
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
            return f"an insertion through the legacy array {ref}"
        end = edit.at - edit.count - 1
        if edit.count < 0 and edit.at <= b and a <= end and not (edit.at <= a and b <= end):
            return f"a deletion through part of the legacy array {ref} (Excel makes no change)"
    if edit.count > 0:
        last = MAX_ROW if rows else MAX_COL
        for m in _CELLS.finditer(xml):
            ref = _attr(m.group(1), "r")
            if ref is None or not (m.group(3) or "").strip():
                continue
            r, c = _pos(ref)
            if (r if rows else c) > last - edit.count:
                return f"{ref} would leave the grid"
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
        if len(shared) == 1:  # not captured: a group left with one cell is written plainly
            shared = []
        rows = [n[0] for _, n, _ in shared]
        cols = [n[1] for _, n, _ in shared]
        box = f"{_letters(min(cols))}{min(rows)}:{_letters(max(cols))}{max(rows)}" if shared else ""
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


def edit_sheet(xml_bytes: bytes, edit: Edit, *, sheet: str, edited: bool) -> bytes:
    """A sheet's XML after ``edit``; ``edited`` when the edit is on this sheet (``sheet``).

    On the edited sheet, whole rows or columns are renumbered; on every sheet, formulas move.
    """
    xml = xml_bytes.decode("utf-8")
    renumber = edited and edit.kind in ("rows", "columns") and edit.span is None
    shared = _plan_shared(_shared_groups(xml), edit, sheet, renumber)

    def cell(m: re.Match[str]) -> str:
        attrs, body = m.group(1), m.group(3)
        ref = _attr(attrs, "r")
        assert ref is not None
        old = _pos(ref)
        new = _new_pos(edit, *old, renumber)
        if new is None:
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
        return f"<row{attrs}>{_CELLS.sub(cell, body)}</row>"

    xml = _ROW.sub(row, xml)
    xml = _formats(xml, edit, sheet, renumber or (edited and edit.kind in ("rows", "columns")))
    if not renumber:
        return xml.encode("utf-8")

    def dimension(m: re.Match[str]) -> str:
        new = _area(m.group(1), edit, sheet)  # not captured: a dimension wholly deleted is kept
        return f'<dimension ref="{new if new is not None else m.group(1)}"'

    def merge(m: re.Match[str]) -> str:
        new = _area(m.group(1), edit, sheet)
        return "" if new is None else f'<mergeCell ref="{new}"/>'

    xml = re.sub(r'<dimension ref="([^"]*)"', dimension, xml)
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
    if edit.kind == "columns":

        def col(m: re.Match[str]) -> str:
            lo, hi = int(_attr(m.group(1), "min") or 0), int(_attr(m.group(1), "max") or 0)
            got = span(edit.at, edit.count, MAX_COL, lo, hi)  # not captured: <col> widths
            if got is None:
                return ""
            attrs = _set_attr(_set_attr(m.group(1), "min", str(got[0])), "max", str(got[1]))
            return f"<col{attrs}/>"

        xml = re.sub(r"<col\b([^>]*?)\s*/>", col, xml)
        xml = re.sub(r"<cols>\s*</cols>", "", xml)
    # The seam for the editor's later layers: tables, charts, drawings and notes.
    return xml.encode("utf-8")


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
        new = _new_pos(edit, r, c, moves)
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
