"""References moved by a structural edit, as Excel moves them (capture ``structure_edits``).

Internal. :func:`move` rewrites one formula's references for one edit: rows or columns inserted or
deleted on a sheet (whole, or cells shifted across a span of the other axis), a sheet renamed, a
sheet deleted. It works on tokens and splices each changed reference into the formula's text,
which is otherwise kept exactly as written. The rules are the capture's
(``tests/test_structure_edits.py``):

- an insertion moves every reference at or past it, so a range grows when the insertion is inside
  it, moves whole at its first row, and stays when it is just past its end;
- a deletion turns a deleted cell, or a range wholly deleted, into ``#REF!``, and shrinks a range
  it cuts;
- a range's end on the grid's last row or column stays there: an insertion moves only its start, a
  deletion lets it grow; a lone cell pushed off the grid is ``#REF!``;
- cells shifted across a span move a reference only where its other axis lies within the span;
- a range that becomes ``#REF!`` outside any function's arguments, in a legacy formula, is written
  ``_xlfn.SINGLE(...)``, as Excel marks its implicit intersection;
- in a defined name's text (``in_name``), a reference with a relative part is left as written;
- 3-D references, external references, names, structured references and text are not moved by
  edits of rows and columns; a structured reference to a table the edit removes, or naming one of
  the table columns it deletes, becomes ``#REF!``, while a table's bare name is a name and stays
  (capture ``structure_objects``);
- a rename rewrites each prefix naming the sheet, quoted as the new name needs (a 3-D prefix quoted
  whole); a deleted sheet's references become ``#REF!`` without a sheet, a name qualified by it
  ``[0]!name``, a structured reference to one of its tables ``#REF!``, and a 3-D prefix loses the
  deleted sheet from its ends.

What the capture does not decide is chosen and marked "not captured" where it is done.
"""

from __future__ import annotations

import re
from dataclasses import dataclass
from typing import TYPE_CHECKING

from xlrecalc._grammar._sheets import sheet_prefix
from xlrecalc._grammar._tokens import Kind, Token, tokenize

if TYPE_CHECKING:
    from xlrecalc._grammar._structured import TableInfo

__all__ = ["Edit", "move"]

MAX_ROW = 1_048_576
MAX_COL = 16_384


@dataclass(frozen=True)
class Edit:
    """One structural edit.

    ``kind`` is ``"rows"`` or ``"columns"`` (``count`` positive inserted, negative deleted, from
    ``at``, 1-based), ``"rename"`` (to ``name``) or ``"delete_sheet"``. ``span``, for rows or
    columns, limits the edit to cells of the other axis from ``span[0]`` to ``span[1]`` (cells
    shifted down or right, up or left); ``None`` is whole rows or columns. ``sheets`` is the
    workbook's sheet order, which a 3-D reference's ends follow when a sheet is deleted;
    ``tables`` the names of the tables the edit removes (those on a deleted sheet, or every row or
    column of which is deleted) and ``columns`` the (table, column) names of the table columns it
    deletes: structured references to either become ``#REF!``. ``grows``, for rows inserted at
    a table's totals row, is the table's first and last column: a range ending on the row before
    the insertion within them grows with it, as the table's data does (capture
    ``structure_objects``).

    ``"copy"`` and ``"move"`` take the cells of ``box`` (first row, first column, last row, last
    column) on ``sheet`` to ``to_sheet`` with their top-left at ``to`` (row, column); a copy is
    pasted ``repeat`` (down, across) times. ``"copy_sheet"`` copies ``sheet`` as ``name``,
    ``sheets`` being the order after the copy.

    ``"convert_table"`` converts the table ``table`` on ``sheet`` to a range, ``"rename_table"``
    renames it ``name`` and ``"rename_column"`` renames its column ``column`` to ``name``;
    ``geometry`` is the table's place (:func:`xlrecalc._structure.effective_edit` fills it in),
    which a conversion and a reference that names no table need. ``fills`` are the formulas the
    edit writes on the edited sheet (row, column, file form): a calculated column's, in rows
    inserted into a table.

    ``"sort"`` rearranges the lines of ``box`` on ``sheet``: its rows, or its columns when
    ``across``, ``order[i]`` (from 0) being the line that lands at line ``i``. ``renames``, for a
    copy or a sheet's copy, are (table, copy's name) pairs: formulas copied name the copy.
    """

    kind: str
    sheet: str
    at: int = 0
    count: int = 0
    span: tuple[int, int] | None = None
    name: str = ""
    sheets: tuple[str, ...] = ()
    tables: frozenset[str] = frozenset()
    columns: frozenset[tuple[str, str]] = frozenset()
    grows: tuple[int, int] | None = None
    box: tuple[int, int, int, int] | None = None
    to_sheet: str = ""
    to: tuple[int, int] = (0, 0)
    repeat: tuple[int, int] = (1, 1)
    table: str = ""
    column: str = ""
    geometry: TableInfo | None = None
    fills: tuple[tuple[int, int, str], ...] = ()
    order: tuple[int, ...] = ()
    across: bool = False
    renames: tuple[tuple[str, str], ...] = ()

    @property
    def offset(self) -> tuple[int, int]:
        """A copy's or move's offset in rows and columns."""
        assert self.box is not None
        return self.to[0] - self.box[0], self.to[1] - self.box[1]

    @property
    def target(self) -> tuple[int, int, int, int]:
        """The cells a copy or move writes (first row, first column, last row, last column)."""
        assert self.box is not None
        r1, c1, r2, c2 = self.box
        dr, dc = self.offset
        down, across = self.repeat
        return (
            r1 + dr,
            c1 + dc,
            r1 + dr + (r2 - r1 + 1) * down - 1,
            c1 + dc + (c2 - c1 + 1) * across - 1,
        )


def inside(box: tuple[int, int, int, int], row: int, col: int) -> bool:
    """Whether the cell (row, col) lies in ``box``."""
    return box[0] <= row <= box[2] and box[1] <= col <= box[3]


_CELL = re.compile(r"(\$?)([A-Za-z]{1,3})(\$?)(\d+)")
_LINE = re.compile(r"(\$?)([A-Za-z]{1,3}|\d+)")


def _column(letters: str) -> int:
    n = 0
    for ch in letters.upper():
        n = n * 26 + ord(ch) - 64
    return n


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


def point(at: int, count: int, last: int, v: int) -> int | None:
    """A single row or column under an edit of its axis; ``None`` when it is gone."""
    if count > 0:
        if v < at:
            return v
        return v + count if v + count <= last else None
    end = at - count - 1
    if v < at:
        return v
    if v <= end:
        return None
    return v + count


def span(at: int, count: int, last: int, a: int, b: int) -> tuple[int, int] | None:
    """A range's first and last row or column under an edit of its axis; ``None`` when gone."""
    pinned = b == last  # an end on the grid's edge stays there
    if count > 0:
        a2 = a + count if a >= at else a
        if a2 > last:
            return None
        b2 = last if pinned else (b + count if b >= at else b)
        return a2, min(b2, last)  # not captured: an end pushed past the edge is clamped
    end = at - count - 1
    if at <= a and b <= end and not pinned:
        return None
    a2 = a if a < at else (at if a <= end else a + count)
    b2 = last if pinned else (b if b < at else (at - 1 if b <= end else b + count))
    return (a2, b2) if a2 <= b2 else None


def _gone(text: str, edit: Edit) -> bool:
    """Whether a structured reference names a table or a table column the edit removes."""
    table, _, rest = text.partition("[")
    table = table.casefold()
    if table in {t.casefold() for t in edit.tables}:
        return True
    gone = {c.casefold() for t, c in edit.columns if t.casefold() == table}
    return bool(gone) and any(c.casefold() in gone for c in _column_names("[" + rest))


def _column_names(spec: str) -> list[str]:
    """The column names in a structured reference's brackets (``[[#Totals],[Val]]``: ``Val``).

    Special items (``#All``, ``#Totals``...) are not columns, ``@`` is this row's mark, and ``'``
    escapes the next character.
    """
    names: list[str] = []
    depth, name, k = 0, "", 0
    while k < len(spec):
        ch = spec[k]
        if ch == "'" and k + 1 < len(spec):
            name += spec[k + 1]
            k += 2
            continue
        if ch == "[":
            depth += 1
            name = ""
        elif ch == "]":
            name = name.strip().removeprefix("@")
            if name and not name.startswith("#"):
                names.append(name)
            name = ""
            depth -= 1
        elif depth:
            name += ch
        k += 1
    return names


class _Ref:
    """One reference found in the tokens: its token indexes, sheet and kind."""

    def __init__(self, first: int, last: int, prefix: Token | None, kind: str) -> None:
        self.first, self.last, self.prefix, self.kind = first, last, prefix, kind


def _references(tokens: list[Token]) -> list[_Ref]:
    out: list[_Ref] = []
    i = 0
    while i < len(tokens):
        t = tokens[i]
        prefix = None
        start = i
        if t.kind is Kind.PREFIX:
            prefix, i = t, i + 1
            if i >= len(tokens):
                break
            t = tokens[i]
        if t.kind is Kind.CELL:
            if (
                i + 2 < len(tokens)
                and tokens[i + 1].kind is Kind.OPERATOR
                and tokens[i + 1].text == ":"
                and tokens[i + 2].kind is Kind.CELL
                and not tokens[i + 1].space
                and not tokens[i + 2].space
            ):
                out.append(_Ref(start, i + 2, prefix, "range"))
                i += 3
                continue
            out.append(_Ref(start, i, prefix, "cell"))
        elif t.kind in (Kind.ROWS, Kind.COLUMNS):
            out.append(_Ref(start, i, prefix, t.kind.value))
        elif prefix is not None and t.kind in (Kind.NAME, Kind.ERROR, Kind.FUNCTION):
            out.append(_Ref(start, i, prefix, "other"))
        i += 1
    return out


def _sheets_of(prefix: Token | None, host: str | None) -> tuple[str, ...] | None:
    """The sheet (or 3-D ends) a reference reads; ``None`` for another workbook's."""
    if prefix is None:
        return (host,) if host is not None else ()
    text = prefix.text[:-1]
    if text.startswith("["):
        return None
    if text.startswith("'") and text.endswith("'"):
        text = text[1:-1].replace("''", "'")
    return tuple(text.split(":")) if ":" in text else (text,)


def _same(a: str, b: str) -> bool:
    return a.casefold() == b.casefold()


def _in_call(tokens: list[Token], index: int) -> bool:
    """Whether the token at ``index`` stands directly among a function call's arguments."""
    depth: list[bool] = []
    for k, t in enumerate(tokens[:index]):
        if t.kind is Kind.OPEN:
            depth.append(k > 0 and tokens[k - 1].kind is Kind.FUNCTION)
        elif t.kind is Kind.CLOSE and depth:
            depth.pop()
    return bool(depth) and depth[-1]


def _relative(texts: list[str]) -> bool:
    return any(
        not (m[1] and m[3]) if (m := _CELL.fullmatch(t)) else "$" not in t
        for text in texts
        for t in text.split(":")
    )


def _absolute_on(texts: list[str], rows: bool) -> bool:
    """Whether every cell, row or column of ``texts`` is absolute on the edit's axis."""
    for text in texts:
        for part in text.split(":"):
            m = _CELL.fullmatch(part)
            if m:
                if not (m[3] if rows else m[1]):
                    return False
            elif not part.startswith("$"):
                return False
    return True


def _moved_lines(text: str, edit: Edit, last: int) -> str | None:
    """A ROWS (``5:10``) or COLUMNS (``C:H``) token's text under an edit of its axis."""
    a_text, b_text = text.split(":")
    ma, mb = _LINE.fullmatch(a_text), _LINE.fullmatch(b_text)
    assert ma
    assert mb
    rows = ma[2].isdigit()
    a = int(ma[2]) if rows else _column(ma[2])
    b = int(mb[2]) if rows else _column(mb[2])
    got = span(edit.at, edit.count, last, a, b)
    if got is None:
        return None

    def put(dollar: str, v: int) -> str:
        return dollar + (str(v) if rows else _letters(v))

    return f"{put(ma[1], got[0])}:{put(mb[1], got[1])}"


def _move_cells(texts: list[str], edit: Edit) -> list[str] | None:
    """One cell, or a range's two cells, under a row or column edit; ``None`` when gone."""
    rows = edit.kind == "rows"
    last = MAX_ROW if rows else MAX_COL
    parsed = [_CELL.fullmatch(t) for t in texts]
    assert all(parsed)
    cols = [_column(m[2]) for m in parsed]  # type: ignore[index]
    nums = [int(m[4]) for m in parsed]  # type: ignore[index]
    lines, across = (nums, cols) if rows else (cols, nums)
    if edit.span is not None and not (edit.span[0] <= min(across) and max(across) <= edit.span[1]):
        return texts  # cells shifted across a span move only what lies within it
    if len(texts) == 1:
        v = point(edit.at, edit.count, last, lines[0])
        if v is None:
            return None
        new = [v]
    else:
        got = span(edit.at, edit.count, last, min(lines), max(lines))
        if got is None:
            return None
        g = edit.grows
        if g and rows and max(lines) == edit.at - 1 and g[0] <= min(across) <= max(across) <= g[1]:
            got = (got[0], got[1] + edit.count)
        new = list(got) if lines[0] <= lines[1] else [got[1], got[0]]
    out = []
    for m, v in zip(parsed, new, strict=True):
        assert m
        if rows:
            out.append(f"{m[1]}{m[2]}{m[3]}{v}")
        else:
            out.append(f"{m[1]}{_letters(v)}{m[3]}{m[4]}")
    return out


def _prefix_text(sheets: tuple[str, ...]) -> str:
    """A prefix for one sheet or a 3-D span, quoted (whole) when any part needs it."""
    plain = [sheet_prefix(s) == s + "!" for s in sheets]
    body = ":".join(sheets)
    if all(plain):
        return body + "!"
    return "'" + body.replace("'", "''") + "'!"


def move(
    text: str,
    edit: Edit,
    *,
    host: str | None,
    legacy: bool = True,
    in_name: bool = False,
    absolute_only: bool = False,
    cell: tuple[int, int] | None = None,
) -> str:
    """``text`` (a formula in file form, no ``=``) with its references moved by ``edit``.

    Args:
        text: The formula.
        edit: The structural edit.
        host: The sheet the formula is on, which its references without a sheet read; ``None``
            for a defined name's text, whose references all name their sheet.
        legacy: Whether the formula is a legacy one, where a reference to more than one cell that
            becomes ``#REF!`` outside a function's arguments is written ``_xlfn.SINGLE(...)``.
        in_name: Whether the text is a defined name's, where a reference with a relative part
            is left as written.
        absolute_only: Move a reference on the edit's axis only where it is absolute on that axis
            (a rule's formula, whose relative parts follow its range instead: ``G5>$C5`` with
            column B deleted is ``G5>$B5``; captured); a range needs both ends absolute (not
            captured).
        cell: The formula's cell (row, column, 1-based) on ``host``, which an edit of a table
            needs: a this-row reference reads its row, and a reference naming no table reads the
            table holding the cell.
    """
    tokens = [t for t in tokenize(text) if t.kind is not Kind.END]
    if edit.kind in TABLE_EDITS:
        return _table_edit(text, tokens, edit, host, cell)
    pieces: list[tuple[int, int, str]] = []  # (start, end, replacement) in the text
    if edit.tables or edit.columns:
        pieces.extend(
            (t.pos, t.pos + len(t.text), "#REF!")
            for t in tokens
            if t.kind is Kind.STRUCTURED and _gone(t.text, edit)
        )
    for ref in _references(tokens):
        first, last_tok = tokens[ref.first], tokens[ref.last]
        start, end = first.pos, last_tok.pos + len(last_tok.text)
        sheets = _sheets_of(ref.prefix, host)
        if sheets is None:
            continue
        new = _moved(tokens, ref, sheets, edit, legacy, in_name, absolute_only)
        if new is not None and new != text[start:end]:
            pieces.append((start, end, new))
    out = text
    for start, end, new in sorted(pieces, reverse=True):
        out = out[:start] + new + out[end:]
    return out


def _moved(
    tokens: list[Token],
    ref: _Ref,
    sheets: tuple[str, ...],
    edit: Edit,
    legacy: bool,
    in_name: bool,
    absolute_only: bool = False,
) -> str | None:
    prefix = ref.prefix.text if ref.prefix is not None else ""
    body = [t.text for t in tokens[ref.first + (1 if ref.prefix else 0) : ref.last + 1]]
    if edit.kind == "rename":
        if ref.prefix is None or not any(_same(s, edit.sheet) for s in sheets):
            return None
        renamed = tuple(edit.name if _same(s, edit.sheet) else s for s in sheets)
        return _prefix_text(renamed) + "".join(body)
    if edit.kind == "delete_sheet":
        if ref.prefix is None or not any(_same(s, edit.sheet) for s in sheets):
            return None
        if len(sheets) == 2:
            order = [s.casefold() for s in edit.sheets]
            a, b = (order.index(s.casefold()) for s in sheets)
            gone = order.index(edit.sheet.casefold())
            if gone in (a, b) and a != b:
                a2 = a + 1 if gone == a else a
                b2 = b - 1 if gone == b else b
                kept = edit.sheets[a2 : b2 + 1]
                ends = (
                    (kept[0], kept[-1]) if len(kept) > 1 else (kept[0],)
                )  # not captured: a span left with one sheet
                return _prefix_text(ends) + "".join(body)
            return None  # a sheet inside the span: not moved
        if ref.kind == "other" and tokens[ref.last].kind is Kind.NAME:
            return "[0]!" + body[0]
        return "#REF!"
    if edit.kind in ("copy", "copy_sheet"):
        return None  # a copy moves no reference (captured, structure_copy)
    if edit.kind == "move":
        if len(sheets) != 1 or ref.kind == "other":
            return None  # not captured: a 3-D reference to moved cells is left
        parts = body if ref.kind != "range" else [body[0], body[2]]
        if in_name and _relative(parts):
            return None  # captured: a relative name stays
        if absolute_only and not (_absolute_on(parts, True) and _absolute_on(parts, False)):
            return None  # captured: a rule's relative parts follow its cells instead
        got = _moved_by_move(ref.kind, body, sheets[0], edit, prefix)
        if got is None or got != "":
            return got
        lost = prefix + "#REF!"
        if legacy and not in_name and ref.kind == "range" and not _in_call(tokens, ref.first):
            return f"_xlfn.SINGLE({lost})"
        return lost
    # rows or columns
    if len(sheets) != 1 or not _same(sheets[0], edit.sheet):
        return None
    # captured: a fully relative name stays, absolute ones move; not captured: a mixed one (left)
    if in_name and _relative(body if ref.kind != "range" else [body[0], body[2]]):
        return None
    rows = edit.kind == "rows"
    if absolute_only and not _absolute_on(
        body if ref.kind != "range" else [body[0], body[2]], rows
    ):
        return None
    if ref.kind in ("rows", "columns"):
        if (ref.kind == "rows") != rows or edit.span is not None:
            return None
        new_text = _moved_lines(body[0], edit, MAX_ROW if rows else MAX_COL)
        gone = new_text is None
        new_body = [new_text] if new_text is not None else []
    elif ref.kind in ("cell", "range"):
        cells = [body[0]] if ref.kind == "cell" else [body[0], body[2]]
        moved = _move_cells(cells, edit)
        gone = moved is None
        new_body = (
            [] if moved is None else ([moved[0]] if len(moved) == 1 else [moved[0], ":", moved[1]])
        )
    else:
        return None
    if not gone:
        return prefix + "".join(new_body)
    lost = prefix + "#REF!"
    # captured: an operand at the top level is marked, a function's argument (SUM) is not; not
    # captured: the other contexts, taken by the same rule
    if legacy and not in_name and ref.kind == "range" and not _in_call(tokens, ref.first):
        return f"_xlfn.SINGLE({lost})"
    return lost


def _put(m: re.Match[str], row: int, col: int) -> str:
    """A cell's text at (row, col), its ``$`` marks kept."""
    return f"{m[1]}{_letters(col)}{m[3]}{row}"


def _moved_by_move(kind: str, body: list[str], sheet: str, edit: Edit, prefix: str) -> str | None:
    """A reference under a move of cells: its new text, ``""`` when lost, ``None`` unchanged.

    Captured (``structure_copy``): a reference wholly inside the moved block goes with it, to the
    destination's sheet; a range whose whole edge band (every row, or every column, of it) is
    moved follows with that edge when the move is across the edge, and gives up the band when the
    cells go to another sheet; a reference wholly on cells the block writes over is lost; any
    other is left.
    """
    assert edit.box is not None
    b0, b1, b2, b3 = edit.box
    dr, dc = edit.offset
    same_sheet = _same(edit.sheet, edit.to_sheet)
    source = _same(sheet, edit.sheet)
    over = _same(sheet, edit.to_sheet)
    if not (source or over):
        return None
    # a reference taken to another sheet names it (not captured: one already on that sheet)
    away = prefix if same_sheet else _prefix_text((edit.to_sheet,))
    if kind in ("rows", "columns"):
        a_text, b_text = body[0].split(":")
        ma, mb = _LINE.fullmatch(a_text), _LINE.fullmatch(b_text)
        assert ma
        assert mb
        rows = ma[2].isdigit()
        a = int(ma[2]) if rows else _column(ma[2])
        b = int(mb[2]) if rows else _column(mb[2])
        whole = (b1, b3) == (1, MAX_COL) if rows else (b0, b2) == (1, MAX_ROW)
        lo, hi, d = (b0, b2, dr) if rows else (b1, b3, dc)
        if not whole:
            return None
        if source and lo <= min(a, b) and max(a, b) <= hi:

            def line(m: re.Match[str], v: int) -> str:
                return m[1] + (str(v + d) if rows else _letters(v + d))

            return f"{away}{line(ma, a)}:{line(mb, b)}"
        return None
    parsed = [_CELL.fullmatch(t) for t in ([body[0]] if kind == "cell" else [body[0], body[2]])]
    if not all(parsed):
        return None
    ends = [(int(m[4]), _column(m[2])) for m in parsed if m]
    r1, r2 = min(r for r, _ in ends), max(r for r, _ in ends)
    c1, c2 = min(c for _, c in ends), max(c for _, c in ends)
    box = edit.box

    def text(new: list[tuple[int, int]], pre: str) -> str:
        cells = [_put(m, r, c) for m, (r, c) in zip(parsed, new, strict=True) if m]
        return pre + ":".join(cells)

    if source and box[0] <= r1 and r2 <= box[2] and box[1] <= c1 and c2 <= box[3]:
        return text([(r + dr, c + dc) for r, c in ends], away)
    if source:
        # an edge band moved: the range's end on that side follows, or gives the band up
        new: tuple[int | None, int | None] | None = None
        if b0 <= r1 and r2 <= b2 and b1 <= c1 <= b3 < c2:  # its left columns
            new = (c1 + dc if same_sheet and dr == 0 else b3 + 1 if not same_sheet else None, None)
        elif b0 <= r1 and r2 <= b2 and c1 < b1 <= c2 <= b3:  # its right columns
            new = (None, c2 + dc if same_sheet and dr == 0 else b1 - 1 if not same_sheet else None)
        if new is not None and new != (None, None):
            lo, hi = new[0] if new[0] is not None else c1, new[1] if new[1] is not None else c2
            if lo <= hi:  # not captured: an edge moved past the other is left
                return text([(r, lo if c == c1 else hi) for r, c in ends], prefix)
            return None
        rnew: tuple[int | None, int | None] | None = None
        if b1 <= c1 and c2 <= b3 and b0 <= r1 <= b2 < r2:  # its top rows
            rnew = (r1 + dr if same_sheet and dc == 0 else b2 + 1 if not same_sheet else None, None)
        elif b1 <= c1 and c2 <= b3 and r1 < b0 <= r2 <= b2:  # its bottom rows
            rnew = (None, r2 + dr if same_sheet and dc == 0 else b0 - 1 if not same_sheet else None)
        if rnew is not None and rnew != (None, None):
            lo, hi = rnew[0] if rnew[0] is not None else r1, rnew[1] if rnew[1] is not None else r2
            if lo <= hi:
                return text([(lo if r == r1 else hi, c) for r, c in ends], prefix)
            return None
    if over:
        t0, t1, t2, t3 = edit.target
        written = t0 <= r1 and r2 <= t2 and t1 <= c1 and c2 <= t3
        meets = source and not (r2 < b0 or b2 < r1 or c2 < b1 or b3 < c1)
        if written and not meets:
            return ""
    return None


def copied(text: str, sheet: str, new: str, order: tuple[str, ...]) -> tuple[str, bool]:
    """A defined name's text for the copy ``new`` of ``sheet``, and whether it reads ``sheet``.

    Captured (``structure_copy``): a reference to the sheet reads the copy; a 3-D reference with
    the sheet at an end becomes ``#REF!``; one with the sheet inside its span is kept. ``order``
    is the sheets' order before the copy.
    """
    tokens = [t for t in tokenize(text) if t.kind is not Kind.END]
    folded = [s.casefold() for s in order]
    pieces: list[tuple[int, int, str]] = []
    reads = False
    for ref in _references(tokens):
        if ref.prefix is None:
            continue
        sheets = _sheets_of(ref.prefix, None)
        if not sheets:
            continue
        start = tokens[ref.first].pos
        end = tokens[ref.last].pos + len(tokens[ref.last].text)
        if len(sheets) == 1:
            if _same(sheets[0], sheet):
                reads = True
                pieces.append((start, start + len(ref.prefix.text), _prefix_text((new,))))
            continue
        a, b = sheets[0].casefold(), sheets[-1].casefold()
        if sheet.casefold() in (a, b):
            reads = True
            pieces.append((start, end, "#REF!"))
        elif a in folded and b in folded and sheet.casefold() in folded:
            lo, hi = sorted((folded.index(a), folded.index(b)))
            reads = reads or lo < folded.index(sheet.casefold()) < hi
    out = text
    for s, e, piece in sorted(pieces, reverse=True):
        out = out[:s] + piece + out[e:]
    return out, reads


TABLE_EDITS = frozenset({"convert_table", "rename_table", "rename_column"})


def _table_edit(
    text: str, tokens: list[Token], edit: Edit, host: str | None, cell: tuple[int, int] | None
) -> str:
    """``text`` with its structured references to the edit's table renamed or converted.

    Captured (``structure_table_names``, both platforms): a table's bare name, which a file holds
    as a defined name, and text (``INDIRECT``'s) stay as written. Converted to a range, a
    reference becomes its box with the table's sheet named and every part absolute, but a this-row
    reference's row, which is the formula's own row (the column absolute, the row relative); on a
    row outside the table's data rows, a this-row reference becomes its data rows across the
    table's width, the rows relative.
    """
    from xlrecalc._grammar._structured import box as resolve
    from xlrecalc._grammar._structured import parse_structured

    geometry = edit.geometry
    pieces: list[tuple[int, int, str]] = []
    for t in tokens:
        if t.kind is not Kind.STRUCTURED:
            continue
        spec = parse_structured(t.text)
        if spec is None:
            continue
        if spec.table is None:
            if (
                geometry is None
                or host is None
                or cell is None
                or not _same(host, geometry.sheet)
                or not (
                    geometry.r1 <= cell[0] - 1 <= geometry.r2
                    and geometry.c1 <= cell[1] - 1 <= geometry.c2
                )
            ):
                continue
        elif not _same(spec.table, edit.table):
            continue
        at = t.text.find("[")
        if edit.kind == "rename_table":
            if spec.table is not None:
                pieces.append((t.pos, t.pos + at, edit.name))
            continue
        if edit.kind == "rename_column":
            new = _renamed_columns(t.text[at:], edit.column, edit.name)
            if new != t.text[at:]:
                pieces.append((t.pos + at, t.pos + len(t.text), new))
            continue
        assert geometry is not None, "a conversion needs the table's place"
        box = resolve(spec, {geometry.name.casefold(): geometry}, geometry)
        if box is None:
            pieces.append((t.pos, t.pos + len(t.text), "#REF!"))
            continue
        row = cell[0] if cell is not None else None
        if box.this_row and (row is None or not box.r1 <= row - 1 <= box.r2):
            ends = [f"${_letters(geometry.c1 + 1)}{box.r1 + 1}"]
            ends.append(f"${_letters(geometry.c2 + 1)}{box.r2 + 1}")
        elif box.this_row:
            ends = [f"${_letters(c + 1)}{row}" for c in (box.c1, box.c2)]
        else:
            ends = [f"${_letters(c + 1)}${r + 1}" for r, c in ((box.r1, box.c1), (box.r2, box.c2))]
        new_text = sheet_prefix(geometry.sheet) + ":".join(dict.fromkeys(ends))
        pieces.append((t.pos, t.pos + len(t.text), new_text))
    out = text
    for start, end, new in sorted(pieces, reverse=True):
        out = out[:start] + new + out[end:]
    return out


def _escape_column(name: str) -> str:
    """A column name as a reference writes it: ``'``, ``[``, ``]`` and ``#`` escaped."""
    return "".join("'" + ch if ch in "'[]#" else ch for ch in name)


def _renamed_columns(body: str, old: str, new: str) -> str:
    """A structured reference's brackets with each item naming the column ``old`` naming ``new``.

    ``body`` starts at the first ``[``; an item may carry the typed this-row mark (``[@Old]``).
    """
    out: list[str] = []
    i, n = 0, len(body)
    while i < n:
        if body[i] != "[":
            out.append(body[i])
            i += 1
            continue
        j = i + 1
        while j < n and body[j] not in "[]":
            j += 2 if body[j] == "'" else 1
        if j < n and body[j] == "]":  # an innermost item
            item = body[i + 1 : j]
            mark = "@" if item.startswith("@") else ""
            name = _unescaped(item[len(mark) :]).strip()
            if name.casefold() == old.casefold():
                item = mark + _escape_column(new)
            out.append(f"[{item}]")
            i = j + 1
        else:
            out.append("[")
            i += 1
    return "".join(out)


def _unescaped(text: str) -> str:
    """A column name as written in a reference, its ``'`` escapes undone."""
    return re.sub(r"'(.)", r"\1", text)
