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

from xlrecalc._grammar._sheets import sheet_prefix
from xlrecalc._grammar._tokens import Kind, Token, tokenize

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
    """
    tokens = [t for t in tokenize(text) if t.kind is not Kind.END]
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
