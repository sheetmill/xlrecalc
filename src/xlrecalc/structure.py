"""Structural edits as Excel makes them, on a workbook's parts: bytes in, bytes out.

Inserting or deleting rows or columns, copying or moving a range, renaming, deleting or copying a
sheet, converting a table to a range, renaming a table or a table's column, sorting a range: a
program that writes a workbook's parts itself asks this module for each part's new bytes. Nothing
here opens, reads or writes a package; each function takes a part's XML as stored (UTF-8 bytes) and
returns its new XML, keeping byte for byte the text the edit does not change. A part whose elements
are named with other prefixes than Excel's, as some programs write them (``<x:row>`` for
``<row>``), is edited as the part Excel would write, and what is returned for it has Excel's
prefixes, or is the part as it was where the edit changes nothing in it; a part whose prefixes
cannot be rewritten so (one bound to no namespace, or one of Excel's bound to another namespace
where it is needed) raises ``ValueError``. References move as
Excel moves them, captured from Excel for Mac and Excel for Windows (captures ``structure_edits``,
``structure_objects``, ``structure_more``, ``structure_places``, ``structure_formats``,
``structure_copy``, ``structure_paste``, ``structure_table_names``, ``sort_order``).

An edit is made by its constructors (:meth:`Edit.insert_rows` and its siblings) and applied part
by part, in this order:

1. ``reason = refusal(edit, sheet_xml, tables, pivots)``, with the edited sheet's XML, its table
   parts and its pivot tables' parts. A :class:`Refusal` (its ``code`` and message) means
   Excel refuses the edit or makes none: change nothing. Renaming or deleting a sheet is never
   refused here. For a copy or move to another sheet, pass that sheet's XML as ``destination``;
   for a copy or move, the source sheet's threaded comments and drawing parts, if it has them,
   and for a sheet's copy its threaded comments part; for a table renamed, ``workbook`` (the
   workbook's XML) and ``table_names`` (every table's name).
2. ``made, cells = effective_edit(edit, tables)``, with the edited sheet's table parts (for a
   deleted sheet, that sheet's): the edit as Excel makes it on a sheet with those tables, and the
   cells it then sets. Pass ``made`` to every later step, never ``edit``.
3. For every worksheet part: ``edit_sheet(xml, made, sheet=name, edited=name == edited_sheet,
   cells=cells if edited else None, notes=...)``, ``notes`` the edited sheet's comments part.
   Formulas move on every sheet, cells only on the edited one. When a sheet is deleted, drop its
   part instead (with its relationship, content type and the parts only it uses: the caller's to
   do). A copy or move to another sheet writes its cells there: that sheet's call takes ``source``,
   the source sheet's XML as it was before the edit. For a sheet's copy, the copy's part is
   ``edit_sheet(source_xml, made, sheet=new, edited=False)``, the source sheet's XML given for
   the copy's name (:meth:`Edit.copy_sheet`).
4. For each table part of the edited sheet: ``edit_table(xml, made)``; for an edit of a table
   (:meth:`Edit.convert_to_range`, :meth:`Edit.rename_table`, :meth:`Edit.rename_table_column`),
   for every table part of the workbook, whose formulas may read the table. ``None`` means the
   edit removes the table: drop the part, its relationship and the sheet's ``<tablePart>`` for it.
5. For the edited sheet's drawing, when its rows or columns change or cells move on it: ``sizes =
   sheet_sizes(sheet_xml, styles_xml, platform=...)`` from the sheet's XML before step 3 (pass it to
   the edited sheet's ``edit_sheet`` too, for its OLE objects and controls), then
   ``edit_drawing(xml, made, sizes=sizes)``; for each of its pivot tables, ``edit_pivot_table(xml,
   made)``, whose ``None`` means the edit deletes the table: drop the part and the sheet's
   relationship to it. For every chart of the workbook, each of its references moved with ``move``:
   with xlio's editing layer (from xlio 0.11, ``package = xlio.edit.open(path)``),
   ``package.workbook().chart(part).references`` gives each reference's place (``where``) and
   ``text``, and ``package.chart(part).set_reference(where, text)`` writes the moved text back (xlio
   is the sheetmill project's internal package, whose API may change in any minor release); only the
   references move, where Excel also rewrites a lost series' cached values, writes categories
   reading a deleted sheet as a multi-level reference and, in a chart left with no series reading
   cells, moves the series' title and categories into its extensions (a known deviation,
   ``QUIRKS.md``). xlcraft's edits move them for a whole workbook, and ``edit_chart``, which moved a
   chart part's references, is deprecated. For every pivot cache definition, ``edit_pivot_cache(xml,
   made)``, whatever the edit (a chart or a cache may name the edited sheet from anywhere).
6. For the edited sheet's notes, when its rows or columns change or cells are copied or moved (for a
   copy or move to another sheet, the destination's too, with ``source``): ``edit_notes(xml, made)``
   for its comments part, ``edit_note_shapes(xml, made, sizes=sizes, sheet=name)`` for its legacy
   drawing (the VML part its ``<legacyDrawing>`` names) and ``edit_threaded_comments(xml, made)``
   for its threaded comments part, each found through the sheet's relationships. On every other
   sheet, whatever the edit: ``edit_note_shapes(xml, made, sheet=name)`` for its legacy drawing
   (its controls' links), and on every sheet ``edit_control_properties(xml, made, sheet=name)`` for
   each control's properties part its ``<controls>`` name.
7. ``edit_workbook(workbook_xml, made)``: defined names moved, a sheet renamed or removed; for a
   sheet's copy, ``relationship=`` the id of the workbook's relationship to the copy's part (step
   3, :meth:`Edit.copy_sheet`); for a deleted sheet, ``names_in_use=`` the names local to it that
   the other sheets read (:func:`names_read` on each before step 3), so its unread names go.
8. Drop ``xl/calcChain.xml``: the cells it lists have moved.

:func:`move` moves one formula's references, for a formula the caller holds outside these parts.

Not edited by this module yet (the caller keeps them as they are, or edits them itself): the parts a
deleted sheet or a removed table leaves behind. A copy or move whose new parts this module does not
write is refused with a ``copy.`` code (:class:`Refusal`): a listed gap, the caller's to make; the
new box Excel lays out for a copied note is not reproduced yet.
"""

from __future__ import annotations

import re
import warnings
from collections.abc import Collection, Iterable, Mapping, Sequence
from dataclasses import dataclass

from xlrecalc import _structure
from xlrecalc._grammar import _mover
from xlrecalc._grammar._mover import MAX_COL, MAX_ROW
from xlrecalc._prefixes import DRAWING, PART, VML, Spellings, plain

__all__ = [
    "Edit",
    "Refusal",
    "Sizes",
    "edit_chart",
    "edit_control_properties",
    "edit_drawing",
    "edit_note_shapes",
    "edit_notes",
    "edit_pivot_cache",
    "edit_pivot_table",
    "edit_sheet",
    "edit_table",
    "edit_threaded_comments",
    "edit_workbook",
    "effective_edit",
    "fill_table_column",
    "move",
    "names_read",
    "qualify",
    "refusal",
    "sheet_sizes",
]


class Edit:
    """One structural edit, made by its constructors; immutable, compared by what it does.

    Rows and columns are counted from 1, as Excel numbers them (column A is 1). ``span`` limits an
    edit of rows to the columns from ``span[0]`` to ``span[1]`` (cells shifted down or up, as
    Excel's Insert > Shift cells down does), and an edit of columns to those rows (cells shifted
    right or left); ``None`` is whole rows or columns.
    """

    __slots__ = ("_edit",)
    _edit: _mover.Edit

    def __init__(self) -> None:
        raise TypeError(
            "an Edit is made by its constructors: Edit.insert_rows, Edit.delete_rows, "
            "Edit.insert_columns, Edit.delete_columns, Edit.copy_range, Edit.move_range, "
            "Edit.rename_sheet, Edit.delete_sheet, Edit.copy_sheet, Edit.convert_to_range, "
            "Edit.rename_table, Edit.rename_table_column, Edit.sort"
        )

    @classmethod
    def _of(cls, edit: _mover.Edit) -> Edit:
        made = object.__new__(cls)
        object.__setattr__(made, "_edit", edit)
        return made

    def __setattr__(self, name: str, value: object) -> None:
        raise AttributeError("an Edit is immutable")

    def __delattr__(self, name: str) -> None:
        raise AttributeError("an Edit is immutable")

    def __eq__(self, other: object) -> bool:
        return isinstance(other, Edit) and self._edit == other._edit

    def __hash__(self) -> int:
        return hash(self._edit)

    def __repr__(self) -> str:
        e = self._edit
        if e.kind == "rename":
            return f"Edit.rename_sheet({e.sheet!r}, {e.name!r})"
        if e.kind == "delete_sheet":
            return f"Edit.delete_sheet({e.sheet!r}, {list(e.sheets)!r})"
        if e.kind == "copy_sheet":
            tables = f", tables={dict(e.renames)!r}" if e.renames else ""
            return f"Edit.copy_sheet({e.sheet!r}, {e.name!r}, {list(e.sheets)!r}{tables})"
        if e.kind == "convert_table":
            return f"Edit.convert_to_range({e.sheet!r}, {e.table!r})"
        if e.kind == "rename_table":
            return f"Edit.rename_table({e.sheet!r}, {e.table!r}, {e.name!r})"
        if e.kind == "sort":
            across = ", by_columns=True" if e.across else ""
            return f"Edit.sort({e.sheet!r}, {e.box!r}, {list(e.order)!r}{across})"
        if e.kind == "rename_column":
            return f"Edit.rename_table_column({e.sheet!r}, {e.table!r}, {e.column!r}, {e.name!r})"
        if e.kind in ("copy", "move"):
            verb = "copy_range" if e.kind == "copy" else "move_range"
            to_sheet = "" if e.to_sheet == e.sheet else f", to_sheet={e.to_sheet!r}"
            repeat = "" if e.repeat == (1, 1) else f", repeat={e.repeat!r}"
            tables = f", tables={dict(e.renames)!r}" if e.renames else ""
            return f"Edit.{verb}({e.sheet!r}, {e.box!r}, {e.to!r}{to_sheet}{repeat}{tables})"
        verb = "insert" if e.count > 0 else "delete"
        span = "" if e.span is None else f", span={e.span!r}"
        return f"Edit.{verb}_{e.kind}({e.sheet!r}, {e.at}, {abs(e.count)}{span})"

    @classmethod
    def insert_rows(
        cls, sheet: str, at: int, count: int = 1, span: tuple[int, int] | None = None
    ) -> Edit:
        """``count`` rows inserted on ``sheet`` before row ``at`` (the rows from ``at`` move down).

        Raises:
            ValueError: ``at``, ``count`` or ``span`` outside the sheet's rows and columns.
        """
        return cls._lines(sheet, "rows", at, count, span, insert=True)

    @classmethod
    def delete_rows(
        cls, sheet: str, at: int, count: int = 1, span: tuple[int, int] | None = None
    ) -> Edit:
        """``count`` rows deleted on ``sheet`` from row ``at`` (the rows below move up).

        Raises:
            ValueError: ``at``, ``count`` or ``span`` outside the sheet's rows and columns.
        """
        return cls._lines(sheet, "rows", at, count, span, insert=False)

    @classmethod
    def insert_columns(
        cls, sheet: str, at: int, count: int = 1, span: tuple[int, int] | None = None
    ) -> Edit:
        """``count`` columns inserted on ``sheet`` before column ``at`` (1 is A).

        Raises:
            ValueError: ``at``, ``count`` or ``span`` outside the sheet's rows and columns.
        """
        return cls._lines(sheet, "columns", at, count, span, insert=True)

    @classmethod
    def delete_columns(
        cls, sheet: str, at: int, count: int = 1, span: tuple[int, int] | None = None
    ) -> Edit:
        """``count`` columns deleted on ``sheet`` from column ``at`` (1 is A).

        Raises:
            ValueError: ``at``, ``count`` or ``span`` outside the sheet's rows and columns.
        """
        return cls._lines(sheet, "columns", at, count, span, insert=False)

    @classmethod
    def copy_range(
        cls,
        sheet: str,
        box: tuple[int, int, int, int],
        to: tuple[int, int],
        *,
        to_sheet: str | None = None,
        repeat: tuple[int, int] = (1, 1),
        tables: Mapping[str, str] | None = None,
    ) -> Edit:
        """The cells of ``box`` on ``sheet`` copied with their top-left at ``to``, as Excel pastes.

        Excel's copy and paste of everything: the keyboard's Command-C then Command-V (Ctrl+C,
        Ctrl+V on Windows), and ``Range.Copy`` with a destination, which make the same copy
        (capture ``structure_copy``). ``box`` is (first row, first column, last row, last
        column); ``to`` (row, column) on ``to_sheet``, ``sheet`` itself by default. ``repeat``
        (down, across) pastes the block that many times side by side, as Excel fills a
        destination a whole multiple of the block's size. Formulas copied shift their relative
        parts, as Excel fills them (past the grid ``#REF!``), and no other reference moves. A
        copied part of a legacy array becomes one array over its new cells, its formula the
        array's from the array's first cell to the part's; a copied part of a merge, if more than
        one cell, is merged again (capture ``structure_paste``).

        ``tables`` maps each table the box holds whole to the name its copy takes (the caller
        writes the copy's table part and chooses the name): formulas copied that name the table
        name the copy, as Excel writes a copied table's calculated column and totals (xlio's
        capture ``copies``, both platforms: ``Sales[[#This Row],[Qty]]`` copied with its table
        reads ``Sales3[[#This Row],[Qty]]``). Pass ``"copy.table"`` in :func:`refusal`'s
        ``handled`` then.

        Raises:
            ValueError: ``box``, ``to`` or ``repeat`` outside the sheet's rows and columns, or a
                name in ``tables`` empty.
        """
        return cls._block("copy", sheet, box, to, to_sheet, repeat, _renames(tables))

    @classmethod
    def move_range(
        cls,
        sheet: str,
        box: tuple[int, int, int, int],
        to: tuple[int, int],
        *,
        to_sheet: str | None = None,
    ) -> Edit:
        """The cells of ``box`` on ``sheet`` moved to have their top-left at ``to``, as Excel cuts.

        Excel's cut and paste: the keyboard's Command-X then Command-V (Ctrl+X, Ctrl+V on
        Windows), and ``Range.Cut`` with a destination, which make the same move (capture
        ``structure_copy``). Every reference to the moved cells follows them, on every sheet
        and in names; formulas moved keep their targets; references to the cells written over
        become ``#REF!``. A row the move empties loses its record (capture ``structure_paste``).

        Raises:
            ValueError: ``box`` or ``to`` outside the sheet's rows and columns.
        """
        return cls._block("move", sheet, box, to, to_sheet, (1, 1), ())

    @classmethod
    def _block(
        cls,
        kind: str,
        sheet: str,
        box: tuple[int, int, int, int],
        to: tuple[int, int],
        to_sheet: str | None,
        repeat: tuple[int, int],
        renames: tuple[tuple[str, str], ...],
    ) -> Edit:
        _name(sheet)
        if to_sheet is not None:
            _name(to_sheet)
        r1, c1, r2, c2 = box
        if not all(map(_whole, box)) or not (1 <= r1 <= r2 <= MAX_ROW and 1 <= c1 <= c2 <= MAX_COL):
            raise ValueError(f"box {box!r}: not first row, first column, last row, last column")
        if not all(map(_whole, to)) or not (1 <= to[0] <= MAX_ROW and 1 <= to[1] <= MAX_COL):
            raise ValueError(f"to {to!r}: not a row and a column of the sheet")
        if not all(map(_whole, repeat)) or min(repeat) < 1:
            raise ValueError(f"repeat {repeat!r}: not two counts from 1")
        made = _mover.Edit(
            kind,
            sheet,
            box=(r1, c1, r2, c2),
            to_sheet=sheet if to_sheet is None else to_sheet,
            to=(to[0], to[1]),
            repeat=(repeat[0], repeat[1]),
            renames=renames,
        )
        return cls._of(made)

    @classmethod
    def rename_sheet(cls, sheet: str, new: str) -> Edit:
        """``sheet`` renamed ``new``: every reference to it, in formulas and names, follows.

        The name is taken as given: whether Excel accepts it is the caller's to check.
        """
        _name(sheet)
        _name(new)
        return cls._of(_mover.Edit("rename", sheet, name=new))

    @classmethod
    def delete_sheet(cls, sheet: str, order: Sequence[str]) -> Edit:
        """``sheet`` deleted; ``order`` is the workbook's sheet names in their order.

        References to the sheet become ``#REF!``; a 3-D reference (``Sheet1:Sheet3!A1``) whose
        end is the sheet keeps the sheets left between its ends, which ``order`` tells.

        Raises:
            ValueError: ``sheet`` is not in ``order`` (names compared ignoring case).
        """
        _name(sheet)
        names = tuple(order)
        if sheet.casefold() not in {n.casefold() for n in names}:
            raise ValueError(f"{sheet!r} is not among the sheets {list(names)!r}")
        return cls._of(_mover.Edit("delete_sheet", sheet, sheets=names))

    @classmethod
    def copy_sheet(
        cls, sheet: str, new: str, order: Sequence[str], *, tables: Mapping[str, str] | None = None
    ) -> Edit:
        """``sheet`` copied as ``new``; ``order`` is the sheets' names in order after the copy.

        Excel's ``Worksheet.Copy`` before or after a sheet (capture ``structure_copy``; the copy's
        name, such as ``Data (2)``, and its place are the caller's). No reference elsewhere moves.
        The copy's part is ``edit_sheet(source_xml, edit, sheet=new, edited=False)``: the sheet's
        with its formulas naming the sheet reading the copy (hyperlinks' locations are kept), no
        ignored errors and its merges listed row by row, as Excel's copy writes it (capture
        ``structure_paste``). Its own charts are the sheet's with ``Edit.rename_sheet(sheet, new)``
        applied to each of their references (:func:`move`); :func:`edit_workbook` enters the copy
        and gives it the sheet's names and the workbook's names that read the sheet, each reading
        the copy. ``tables`` maps each of the sheet's tables to the name its copy takes (the caller
        writes the copies' table parts and chooses their names): the copy's formulas naming a table
        name its copy, as a copied range's do (:meth:`copy_range`); without it the sheet's tables
        are :func:`refusal`'s ``copy.table``. A known deviation (``QUIRKS.md``): Excel's copy may
        write runs of formulas alike in R1C1 form as one shared formula where the sheet writes them
        one by one; the copy keeps the sheet's form, which reads the same.

        Raises:
            ValueError: ``sheet`` is not in ``order``, or ``new`` not once in it.
        """
        _name(sheet)
        _name(new)
        names = tuple(order)
        folded = [n.casefold() for n in names]
        if sheet.casefold() not in folded or folded.count(new.casefold()) != 1:
            raise ValueError(f"{list(names)!r} does not hold {sheet!r} and its copy {new!r}")
        made = _mover.Edit("copy_sheet", sheet, name=new, sheets=names, renames=_renames(tables))
        return cls._of(made)

    @classmethod
    def convert_to_range(cls, sheet: str, table: str) -> Edit:
        """The table ``table`` on ``sheet`` converted to a range: Table Design > Convert to Range.

        Every structured reference to the table, in formulas on every sheet, in the table's own
        cells and in defined names, becomes the cells it names: the table's sheet named and every
        part absolute, but a this-row reference's row, which is the formula's own (``S!$C3``),
        as Excel writes them on both platforms (capture ``structure_table_names``). A table's bare
        name, which a file holds as a defined name, and text (``INDIRECT("Tb[Amount]")``) stay as
        they are. :func:`edit_table` returns ``None`` for the table's part: the caller drops it,
        its relationship and the sheet's ``<tablePart>``; the cells keep their values. The table
        style's look in the cells' own formats is the caller's (Excel writes it).

        Raises:
            ValueError: ``sheet`` or ``table`` is empty.
        """
        _name(sheet)
        _table_name(table)
        return cls._of(_mover.Edit("convert_table", sheet, table=table))

    @classmethod
    def rename_table(cls, sheet: str, table: str, new: str) -> Edit:
        """The table ``table`` on ``sheet`` renamed ``new``, as Table Design's Table Name box.

        Every structured reference to the table, on every sheet and in defined names, names it
        ``new``; a bare name and text stay (capture ``structure_table_names``). :func:`refusal`
        refuses a name Excel does not take (``table.name_invalid``) or that a table or a defined
        name has (``table.name_taken``, a rename changing only the case included).

        Raises:
            ValueError: ``sheet``, ``table`` or ``new`` is empty.
        """
        _name(sheet)
        _table_name(table)
        _table_name(new)
        return cls._of(_mover.Edit("rename_table", sheet, table=table, name=new))

    @classmethod
    def rename_table_column(cls, sheet: str, table: str, column: str, new: str) -> Edit:
        """The column ``column`` of the table ``table`` on ``sheet`` renamed ``new``.

        As typing the name into the column's header cell (Excel for Windows) or setting its value
        (Excel for Mac): the header cell holds ``new`` (:func:`effective_edit`'s cells) and every
        structured reference to the column follows, escaped as needed (``Tb[a'''['b']'#]``),
        the table's calculated column formulas included (capture ``structure_table_names``).
        :func:`refusal` refuses another column's name (``table.column_taken``) and an empty one
        (``table.column_empty``), which Excel changes; another case of the column's own name is
        a rename.

        Raises:
            ValueError: ``sheet``, ``table`` or ``column`` is empty, or ``new`` not a text.
        """
        _name(sheet)
        _table_name(table)
        _table_name(column)
        if not isinstance(new, str):
            raise ValueError(f"a column's name is a text: {new!r}")
        return cls._of(_mover.Edit("rename_column", sheet, table=table, column=column, name=new))

    @classmethod
    def sort(
        cls,
        sheet: str,
        box: tuple[int, int, int, int],
        order: Sequence[int],
        *,
        by_columns: bool = False,
    ) -> Edit:
        """The rows of ``box`` on ``sheet`` rearranged, as Excel's Data > Sort leaves them.

        ``box`` is (first row, first column, last row, last column); ``order[i]`` (from 0) is the
        row of the box, counted from its first, that lands at its row ``i``: the order a caller
        works out with :func:`xlrecalc.sort_key`. With ``by_columns`` the box's columns are
        rearranged instead (a sort left to right). Each cell goes with its line, its formula
        re-anchored as a copy re-anchors it: a reference with a relative row follows the line
        (``=A4`` moved from row 3 to row 1 reads ``A2``), an absolute one stays; formulas outside
        the box, references into it from anywhere and defined names do not change (capture
        ``sort_order``, Excel for Mac and Excel for Windows alike). Notes, their boxes and
        threaded comments on cells of the box go with their lines (:func:`edit_notes`,
        :func:`edit_note_shapes`, :func:`edit_threaded_comments`), and so does a hyperlink over
        cells of one line of the box (:func:`edit_sheet`); a link over lines the sort parts, or
        reaching outside the box, stays, as do conditional formats and validations (xlcraft's
        captures ``sort_moves`` and ``sort_more``, both platforms).
        :func:`refusal` refuses a box holding part of a merge (``sort.merged``) or an array
        formula (``sort.array``), which Excel refuses or does not sort.

        Raises:
            ValueError: ``box`` outside the sheet, or ``order`` not a rearrangement of its lines.
        """
        _name(sheet)
        r1, c1, r2, c2 = box
        if not all(map(_whole, box)) or not (1 <= r1 <= r2 <= MAX_ROW and 1 <= c1 <= c2 <= MAX_COL):
            raise ValueError(f"box {box!r}: not first row, first column, last row, last column")
        lines = (c2 - c1 if by_columns else r2 - r1) + 1
        made = tuple(order)
        if not all(map(_whole, made)) or sorted(made) != list(range(lines)):
            raise ValueError(f"order: not a rearrangement of 0 to {lines - 1}")
        return cls._of(
            _mover.Edit("sort", sheet, box=(r1, c1, r2, c2), order=made, across=bool(by_columns))
        )

    @classmethod
    def _lines(
        cls,
        sheet: str,
        kind: str,
        at: int,
        count: int,
        span: tuple[int, int] | None,
        *,
        insert: bool,
    ) -> Edit:
        _name(sheet)
        last, across = (MAX_ROW, MAX_COL) if kind == "rows" else (MAX_COL, MAX_ROW)
        if not (_whole(at) and _whole(count)) or at < 1 or count < 1 or at + count - 1 > last:
            raise ValueError(f"{kind} {at} to {at + count - 1}: outside 1 to {last}")
        if span is not None:
            a, b = span
            if not (_whole(a) and _whole(b)) or not 1 <= a <= b <= across:
                raise ValueError(f"span {span!r}: not from 1 to {across}, first to last")
            span = (a, b)
        return cls._of(_mover.Edit(kind, sheet, at, count if insert else -count, span=span))


def _plain(xml: bytes | None, spellings: Spellings = PART) -> bytes | None:
    return None if xml is None else plain(xml, spellings)


def _kept(xml: bytes, own: bytes, made: bytes) -> bytes:
    """The part as it was where the edit changes nothing in it, its own prefixes kept."""
    return xml if made == own else made


def _renames(tables: Mapping[str, str] | None) -> tuple[tuple[str, str], ...]:
    """A table mapping as the edit holds it: pairs in order, each name checked."""
    pairs = tuple(sorted((tables or {}).items()))
    for old, new in pairs:
        _table_name(old)
        _table_name(new)
    return pairs


def _whole(n: object) -> bool:
    return isinstance(n, int) and not isinstance(n, bool)


def _table_name(name: object) -> None:
    if not isinstance(name, str) or not name:
        raise ValueError(f"a table's or a column's name is a non-empty text: {name!r}")


def _name(sheet: object) -> None:
    if not isinstance(sheet, str) or not sheet:
        raise ValueError(f"a sheet's name is a non-empty text: {sheet!r}")


def effective_edit(edit: Edit, tables: Sequence[bytes]) -> tuple[Edit, dict[str, str | None]]:
    """The edit as Excel makes it on a sheet with these tables, and the cells it then sets.

    Args:
        edit: The edit asked for.
        tables: The edited sheet's table parts (for :meth:`Edit.delete_sheet`, the deleted
            sheet's), each as stored.

    Returns:
        The edit for every later step (:func:`edit_sheet`, :func:`edit_table`,
        :func:`edit_workbook`, :func:`move`), and the cells :func:`edit_sheet` sets on the edited
        sheet afterwards, by reference (``"J31"``): a text written, or ``None`` emptied.
        Captured: deleting every data row of a table keeps its first row, emptied; a table every row
        or column of which is deleted, or on a deleted sheet, is removed, and references to it
        become ``#REF!``, as do references to a deleted table column; a column inserted inside a
        table adds a table column named ``Column1``, written into its header cell; rows inserted at
        a table's totals row grow the ranges that end on its last data row. Cells shifted inside a
        table insert or delete whole table rows (down, up) or table columns (right, left), as
        Excel's table commands do (captures ``structure_tables``, ``structure_table_commands``).
    """
    made, cells = _structure.effective_edit(edit._edit, [plain(t) for t in tables])
    return Edit._of(made), cells


@dataclass(frozen=True, slots=True)
class Refusal:
    """Why Excel makes no such edit: a code to act on and a message to show (``str()``).

    ``code`` is ``<lines>.<what>``: ``rows``, ``columns``, or ``cells`` for cells shifted across
    part of the sheet, then ``legacy_array`` (through part of a legacy array formula), ``off_grid``
    (cells with content pushed past the last row or column) or ``pivot_table``, with any of the
    three; ``cells.auto_filter`` (cells shifted through the sheet's auto filter);
    ``rows.table_header`` (rows deleted through a table's header but not the whole table); or
    ``cells.table`` (cells shifted partly outside a table: starting before it or across its header;
    a range from inside it past its last column inserts table columns instead). A copy's or move's
    is ``range.`` then ``merged`` (a copy onto, or a move of, part of a merge), ``legacy_array``
    (onto, or moving, part of a legacy array) or ``off_grid`` (a target past the grid). ``copy.``
    codes mark a copy or move Excel makes whose new parts this module does not write (a gap, not a
    departure from Excel: the caller makes them, saying so in :func:`refusal`'s ``handled``, or
    refuses): ``copy.table`` (a copied block holding a table, or a copied sheet with tables),
    ``copy.table_growth`` (a paste onto or beside a table, which Excel grows), ``copy.pivot_table``
    (a copied sheet with pivot tables), ``copy.threaded_comments`` (a thread copied, with cells or
    with its sheet, or moved to another sheet), ``copy.hyperlink`` (a hyperlink to a file or address
    going to another sheet), ``copy.drawing`` (a drawing anchored in the cells, copied, or moved to
    another sheet) and ``copy.conditional_format`` (a conditional format or validation left reading
    another sheet, which Excel writes in its x14 form).

    A table renamed (:meth:`Edit.rename_table`) is refused with ``table.name_invalid`` (a cell or
    an R1C1 reference, a space, a leading digit or any character but letters, digits, ``_``,
    ``.`` and a backslash, more than 255 characters) or ``table.name_taken`` (another table's
    name, a defined name of any scope, or the table's own in another case, ignoring case): Excel's
    name box leaves the table as it was, or silently takes another name. A column renamed
    (:meth:`Edit.rename_table_column`) is refused with ``table.column_taken`` (another column's
    name, ignoring case: Excel renames that column ``Name2``) or ``table.column_empty`` (Excel
    names the column ``Column1``).

    A sort (:meth:`Edit.sort`) is refused with ``sort.merged`` (a merge meeting the sorted cells:
    Excel asks for merges of one size, and this module sorts none) or ``sort.array`` (an array
    formula among them).
    """

    code: str
    message: str

    def __str__(self) -> str:
        return self.message


def refusal(
    edit: Edit,
    sheet_xml: bytes,
    /,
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
) -> Refusal | None:
    """Why Excel makes no such edit on this sheet, or ``None`` when it makes it.

    ``handled`` are ``copy.`` codes whose parts the caller makes itself (a copied table's part,
    with :meth:`Edit.copy_range`'s ``tables``; a thread copied; a drawing copied or moved): the
    edit is not refused for them, and the other checks still apply.

    Args:
        edit: The edit asked for.
        sheet_xml: The edited sheet's XML.
        tables: The sheet's table parts.
        pivots: The sheet's pivot tables' parts.
        destination: For a copy or move to another sheet, that sheet's XML.
        destination_tables: That sheet's table parts.
        threaded_comments: For a copy or move, or a sheet's copy, the source sheet's threaded
            comments part.
        drawing: For a copy or move, the source sheet's drawing part.
        workbook: For a table renamed, ``xl/workbook.xml``, whose defined names a table's name
            may not take.
        table_names: For a table renamed, the names of every table of the workbook.
        handled: ``copy.`` codes whose parts the caller makes itself (above).

    Captured: an insertion through a legacy array (not at its first row or column), through a pivot
    table, or one that pushes a cell with content off the grid is refused; a deletion of part of a
    legacy array, of part of a pivot table (its location with the report filters' cells above it:
    xlcraft's capture ``overwrites``), or of rows through a table's header row but not the whole
    table is not made (Excel for Windows refuses it; Excel for Mac makes no change for some, without
    a message). A deletion that takes a whole pivot table, which Excel makes, deleting the table, is
    not refused: :func:`edit_pivot_table` gives ``None`` for it. Cells shifted inside a table follow
    Excel's table commands, the range giving the count (captures ``structure_tables``,
    ``structure_table_commands``): down, Insert Table Rows Above; right, Insert Table Columns to the
    Left; up, Delete Table Rows; left, Delete Table Columns (:func:`effective_edit` gives the edit
    as made). A range from inside the table past its last column inserts as many table columns
    (captured); cells partly outside the table otherwise are refused. A table renamed or a column
    renamed (capture ``structure_table_names``, both platforms): see :class:`Refusal`'s ``table.``
    codes.

    Raises:
        ValueError: The table an edit of a table names is not among ``tables``, or its column not
            in it; a code in ``handled`` not a ``copy.`` code.
    """
    for code in handled:
        if not (isinstance(code, str) and code.startswith("copy.")):
            raise ValueError(f"handled: {code!r} is not a copy. code")
    got = _structure.refusal(
        edit._edit,
        plain(sheet_xml),
        [plain(t) for t in tables],
        [plain(p) for p in pivots],
        destination=_plain(destination),
        destination_tables=[plain(t) for t in destination_tables],
        threaded_comments=_plain(threaded_comments),
        drawing=_plain(drawing, DRAWING),
        workbook=_plain(workbook),
        table_names=table_names,
        handled=frozenset(handled),
    )
    return None if got is None else Refusal(*got)


def fill_table_column(
    sheet_xml: bytes, table_xml: bytes, cell: str, formula: str, /, *, sheet: str
) -> tuple[bytes, bytes] | None:
    """A formula entered in a table's cell filling its column, as Excel fills calculated columns.

    Excel's "Fill formulas in tables to create calculated columns" (on by default; capture
    ``structure_table_names``, both platforms, typed and through the object model): a formula
    entered in a data row of a table, in a column whose other data cells are empty or in a
    calculated column, fills every data cell of the column, each reading its own row, and becomes
    the column's calculated column formula, stored in its first data row's form. A formula naming
    no structured reference is written as one shared formula over the column, as Excel writes it;
    one naming a structured reference, plainly in each cell. The filled cells have no value: the
    caller computes them (``xlrecalc``). With the option off, or where this returns ``None``,
    Excel sets the one cell.

    Args:
        sheet_xml: The sheet's XML.
        table_xml: The part of the table holding ``cell``.
        cell: The cell the formula is entered in (``"F4"``).
        formula: The formula in file form, as :func:`xlrecalc.file_formula` gives it; a
            structured reference naming no table, or this table in another spelling, is stored as
            Excel stores it (``Tb[[#This Row],[Amount]]``).
        sheet: The sheet's name.

    Returns:
        The sheet's and the table's new XML, or ``None``: ``cell`` is not in a data row of the
        table, or its column holds something in another data row and is not a calculated
        column (a header, a total row, values or a text), and only the cell is set.
    """
    sheet_plain, table_plain = plain(sheet_xml), plain(table_xml)
    got = _structure.fill_table_column(sheet_plain, table_plain, cell, formula, sheet)
    if got is None:
        return None
    return _kept(sheet_xml, sheet_plain, got[0]), _kept(table_xml, table_plain, got[1])


def qualify(formula: str, tables: Iterable[tuple[str, bytes]], /, *, sheet: str, cell: str) -> str:
    """A formula's file form completed as Excel stores it, for a formula entered in ``cell``.

    Excel stores every structured reference naming its table, in the table's own spelling of its
    name, its columns and its row parts: ``[@Amount]*2`` entered in the table ``Tb`` is stored as
    ``Tb[[#This Row],[Amount]]*2``, ``sales[amount]`` as ``Sales[Amount]``, and a typed bare
    table name as ``Tb[]`` (capture ``structured_refs``, typed and through the object model, and
    ``structure_table_names``, both platforms). A reference to a table the workbook lacks is left
    as written. The result is what :func:`fill_table_column` and a cell's ``<f>`` take.

    Args:
        formula: The formula in file form, as :func:`xlrecalc.file_formula` gives it.
        tables: Every table part of the workbook, each with its sheet's name:
            ``(sheet, table_xml)`` pairs.
        sheet: The sheet the formula is entered on.
        cell: The cell it is entered in (``"E4"``), whose table a reference naming none reads.

    Raises:
        ValueError: A structured reference naming no table where ``cell`` is in none, which Excel
            refuses, or ``cell`` not a cell's address.
    """
    if not re.fullmatch(r"\$?[A-Za-z]{1,3}\$?\d+", cell):
        raise ValueError(f"not a cell's address: {cell!r}")
    plain_tables = [(name, plain(xml)) for name, xml in tables]
    return _structure.qualify_formula(formula, plain_tables, sheet, cell.replace("$", "").upper())


def move(
    text: str,
    edit: Edit,
    *,
    host: str | None,
    legacy: bool = True,
    in_name: bool = False,
    cell: str | None = None,
) -> str:
    """A formula's references moved by ``edit``.

    Args:
        text: The formula as a file stores it (no leading ``=``, ``_xlfn.`` prefixes written).
        edit: The edit as made (:func:`effective_edit`'s).
        host: The sheet the formula is on, which its references without a sheet name read;
            ``None`` for a formula on no sheet (a workbook-level defined name's).
        legacy: Whether the formula is a legacy one (not a dynamic array), as Excel moves an
            implicit intersection in it.
        in_name: Whether the text is a defined name's, where a reference with a relative part
            does not move.
        cell: The formula's cell on ``host`` (``"E4"``), for an edit of a table: a this-row
            reference converted to a range reads the formula's own row (``S!$C4``), and a
            structured reference naming no table reads the table holding the cell. Without it, a
            this-row reference converted becomes the table's data rows across its width, the rows
            relative (``S!$B3:$G5``), as Excel converts one on a row outside the table (capture
            ``structure_table_names``), and one naming no table is left as written.

    Returns:
        The formula with its references moved, the rest of its text as it was.

    Raises:
        ValueError: ``cell`` is not a cell's address.
    """
    at = None
    if cell is not None:
        found = re.fullmatch(r"\$?([A-Za-z]{1,3})\$?(\d+)", cell)
        if found is None:
            raise ValueError(f"not a cell's address: {cell!r}")
        column = 0
        for ch in found[1].upper():
            column = column * 26 + ord(ch) - 64
        at = (int(found[2]), column)
        if not (1 <= at[0] <= MAX_ROW and 1 <= column <= MAX_COL):
            raise ValueError(f"not a cell of the grid: {cell!r}")
    if edit._edit.kind == "sort":  # no reference moves
        return text
    return _mover.move(text, edit._edit, host=host, legacy=legacy, in_name=in_name, cell=at)


def edit_sheet(
    xml: bytes,
    edit: Edit,
    /,
    *,
    sheet: str,
    edited: bool,
    cells: Mapping[str, str | None] | None = None,
    source: bytes | None = None,
    notes: bytes | None = None,
    sizes: Sizes | None = None,
) -> bytes:
    """A worksheet's XML after ``edit``.

    Args:
        xml: The worksheet part.
        edit: The edit as made (:func:`effective_edit`'s).
        sheet: This sheet's name; for a sheet's copy (:meth:`Edit.copy_sheet`), the copy's name,
            with ``xml`` the source sheet's part: the copy's part.
        edited: Whether this is the edited sheet: there cells, merges, hyperlinks' cells, column
            widths and the dimension move; on every sheet formulas, array and shared formulas,
            conditional formats and data validation move. As Excel saves the sheet (capture
            ``structure_rows``): a row the edit empties goes unless it has a height or style of its
            own, the dimension is the box of the cells left, a row cells shifted into takes the
            sheet's default descent, and a merge cut by shifted cells is unmerged, its empty covered
            cells' records gone. On the edited sheet its own auto filter, its filtered columns and
            its page breaks move too (capture ``structure_sheet``), and its ignored errors (their
            pieces in Excel's order, capture ``structure_paste``) and protected ranges; a shared
            formula's member whose references cells shifted across part of the sheet change is
            written plainly; rows inserted take the custom height of the row above them (capture
            ``structure_notes``). On every sheet, sparklines' data and date axes move, a sparkline
            whose data is deleted staying without data; on the edited sheet their cells, a sparkline
            whose cell is deleted going, and the new cells after a sparkline's given one each
            (captures ``structure_ranges``, ``structure_sparklines``); its cell watches, scenarios'
            input cells and web publish items' sources too (capture ``structure_extras``), and its
            own sort state, its range and conditions as references (capture ``structure_sort``), and
            its frozen panes' split; its views' cells and selections, and its custom views, are kept
            as Excel keeps them (capture ``structure_views``).
        cells: On the edited sheet, the cells :func:`effective_edit` gave, set after the move.
        source: For a copy or move to another sheet, on the destination sheet: the source
            sheet's XML as it was before the edit.
        notes: On the edited sheet, its comments part (its notes) as it was before the edit: a
            row that holds a note after cells shifted across a span keeps, or gets, an empty
            record, as Excel saves it (capture ``structure_notes``).
        sizes: On the edited sheet, its sizes before the edit (:func:`sheet_sizes`): its OLE
            objects' and controls' anchors are placed through them, as :func:`edit_drawing`
            places a drawing's; without, rows and columns are counted alike.

    A copy or move (capture ``structure_copy``) writes its block over the target on the destination
    sheet, cells, merges, hyperlinks, conditional formats and validation with it, and a move empties
    the block's cells on the source sheet. A formula filled over a range, in the file once, stays
    with every cell (capture ``structure_shared``): the next cell left holds it when its first cell
    is pasted over or moved, cells moved have their own written out, and copies share a new one. A
    copy's spill copied with its cells is blocked by them, a merge the target meets is unmerged, and
    the cells written over lose their conditional formats (or validation) only when the block
    carries some; Excel's order of the ranges a rule is left with is kept. Sparklines go with their
    cells (capture ``structure_sparklines``): a copy makes a new group of each group it copies from,
    data and dates read from the new cells; a move keeps them in their group, and drops them on
    another sheet; a sparkline written over goes.
    """
    own = plain(xml)
    made = _structure.edit_sheet(
        own,
        edit._edit,
        sheet=sheet,
        edited=edited,
        cells=cells,
        source=_plain(source),
        notes=_plain(notes),
        sizes=None if sizes is None else sizes._sizes,
    )
    return _kept(xml, own, made)


def edit_workbook(
    xml: bytes,
    edit: Edit,
    /,
    *,
    relationship: str | None = None,
    names_in_use: Collection[str] | None = None,
) -> bytes:
    """``xl/workbook.xml`` after ``edit``: defined names moved, a sheet renamed, removed or copied.

    A deleted sheet's entry goes, with its print titles and print area. ``names_in_use`` holds the
    names local to the deleted sheet that the formulas left in the workbook read as ``sheet!name``:
    :func:`names_read` finds them in a worksheet, called on each sheet but the deleted one. Left
    ``None``, every other local name of the sheet becomes the workbook's. Given, such a name stays
    as the workbook's, its references to the sheet ``#REF!``, when it is in ``names_in_use`` or
    another name that stays reads it (a chain of the sheet's own names, one kept reading another, is
    followed, not captured). The sheet's other local names are deleted, as Excel deletes them
    (capture ``structure_names``).

    A sheet's copy (:meth:`Edit.copy_sheet`) is entered where the edit's order puts it, with the
    next free ``sheetId`` and ``relationship``, the id of the workbook's relationship to the copy's
    part (required then); names local to a later sheet, and the active and first tabs, keep their
    sheets. The sheet's own names are copied to the copy, and the workbook's names that read the
    sheet become the copy's, each reading the copy; a 3-D reference with the sheet at an end becomes
    ``#REF!`` there, one with the sheet inside its span is kept (capture ``structure_copy``).
    """
    if edit._edit.kind == "sort":  # only the sorted cells move
        return xml
    own = plain(xml)
    made = _structure.edit_workbook(own, edit._edit, relationship, names_in_use)
    return _kept(xml, own, made)


def names_read(xml: bytes, sheet: str, /) -> set[str]:
    """The names local to ``sheet`` that a worksheet's formulas read (``sheet!name``), as written.

    For :func:`edit_workbook`'s ``names_in_use`` when ``sheet`` is deleted: read in every other
    worksheet's XML, before the edit. Read: each cell's formula, conditional format rules and data
    validations, those of the extensions too. Formulas in other parts (charts, tables, pivot caches)
    are the caller's to add.
    """
    return _structure.names_read(plain(xml), sheet)


def edit_table(xml: bytes, edit: Edit, /) -> bytes | None:
    """A table part of the edited sheet after ``edit``, or ``None`` when the edit removes it.

    Returns:
        The table's new XML: its range moved (growing with rows inserted inside it or at its
        totals row), its autoFilter over its header and data rows, a deleted totals row gone,
        deleted columns' table columns removed and inserted ones added. ``None``: the caller drops
        the part, its relationship and the sheet's ``<tablePart>`` for it.
    """
    if edit._edit.kind == "sort":  # only the sorted cells move
        return xml
    own = plain(xml)
    made = _structure.edit_table(own, edit._edit)
    return None if made is None else _kept(xml, own, made)


def edit_notes(xml: bytes, edit: Edit, /, *, source: bytes | None = None) -> bytes:
    """The edited sheet's comments part (its notes, ``xl/commentsN.xml``) after ``edit``.

    Each note moves with its cell, shifted cells included, and goes with a deleted cell; a sort
    moves the notes on cells of its box with their lines. Renaming or deleting a sheet leaves the
    part as it is (a deleted sheet's part goes with the sheet).

    A copy or move (capture ``structure_copy``): the block's notes go with their cells (copied,
    for a copy) and a note on a cell written over goes. For a copy or move to another sheet, call
    it on the source sheet's part, then on the destination's with ``source``, the source's part as
    it was before (an empty comments part where the destination has none).
    """
    own = plain(xml)
    return _kept(xml, own, _structure.edit_comments(own, edit._edit, _plain(source)))


def edit_note_shapes(
    xml: bytes,
    edit: Edit,
    /,
    *,
    source: bytes | None = None,
    sizes: Sizes | None = None,
    sheet: str | None = None,
) -> bytes:
    """A sheet's legacy drawing (the VML part of its notes' boxes and its controls) after ``edit``.

    ``sheet`` names the sheet the part belongs to; without it, the part is the edited sheet's. On
    the edited sheet each note's shape follows its cell and its box moves as far as the cell, its
    size kept, stopping at the grid's top or left edge; a deleted cell's shape goes. An OLE
    object's or a control's shape is placed as its anchor is (:func:`edit_sheet`), through
    ``sizes`` (the sheet's before the edit, :func:`sheet_sizes`) when given. With ``sheet``, on
    any sheet, the controls' links (``FmlaLink``, ``FmlaRange``...) move as references read on
    that sheet, a deleted cell's or sheet's to ``#REF!`` (capture ``structure_controls``). Other
    shapes are kept as they are. A sort moves the notes' shapes on cells of its box with their
    lines, their boxes as far, and nothing else.

    A copy or move: each note's shape follows its cell, its box moved as far (captured for a
    move; Excel gives a copied note a new box, which is not reproduced yet); ``source`` as for
    :func:`edit_notes`. A shape copied, or moved to another sheet, takes a new id of the block of
    1024 the part declares (``o:idmap``), as Excel numbers each drawing's shapes.
    """
    own = plain(xml, VML)
    made = _structure.edit_vml(
        own,
        edit._edit,
        _plain(source, VML),
        sizes=None if sizes is None else sizes._sizes,
        host=sheet,
    )
    return _kept(xml, own, made)


def edit_control_properties(xml: bytes, edit: Edit, /, *, sheet: str) -> bytes:
    """A form control's properties part (``xl/ctrlProps/ctrlPropN.xml``) after ``edit``.

    Its links (``fmlaLink``, ``fmlaRange``, ``fmlaGroup``, ``fmlaTxbx``) move as references read
    on ``sheet``, the sheet holding the control, a deleted cell's or sheet's to ``#REF!``
    (capture ``structure_controls``, both platforms). Call it for every sheet's controls,
    whatever the edit.
    """
    if edit._edit.kind == "sort":  # only the sorted cells move
        return xml
    return _structure.edit_control_properties(xml, edit._edit, sheet)


def edit_threaded_comments(xml: bytes, edit: Edit, /, *, source: bytes | None = None) -> bytes:
    """The edited sheet's threaded comments part after ``edit``.

    Each comment moves with its cell, shifted cells included, and goes with a deleted cell,
    its replies too; a sort moves those on cells of its box with their lines. Excel keeps a note
    beside each threaded comment: edit it with :func:`edit_notes` and :func:`edit_note_shapes`.

    Cells moved on their sheet take their threads along; a thread on a cell written over goes.
    Threads copied, or moved to another sheet, are not written here: :func:`refusal` refuses
    such an edit (``copy.threaded_comments``) when given the threaded comments part; with
    ``source``, the part is returned as it is.
    """
    if source is not None:
        return xml
    own = plain(xml)
    return _kept(xml, own, _structure.edit_threaded_comments(own, edit._edit))


class Sizes:
    """A sheet's row heights and column widths on one platform, made by :func:`sheet_sizes`.

    Excel for Mac lays rows and columns out in whole points and Excel for Windows in whole
    pixels, so where a drawing's one-cell anchor ends after an edit depends on the platform
    viewing the file.
    """

    __slots__ = ("_sizes",)
    _sizes: _structure.Sizes

    def __init__(self) -> None:
        raise TypeError("Sizes are made by sheet_sizes(sheet_xml, styles_xml, platform=...)")

    @classmethod
    def _of(cls, sizes: _structure.Sizes) -> Sizes:
        made = object.__new__(cls)
        object.__setattr__(made, "_sizes", sizes)
        return made

    def __setattr__(self, name: str, value: object) -> None:
        raise AttributeError("Sizes are immutable")


def sheet_sizes(
    sheet_xml: bytes, styles_xml: bytes | None = None, /, *, platform: object = None
) -> Sizes:
    """A sheet's row heights and column widths, for :func:`edit_drawing`.

    As ``xlformat.SheetGrid`` walks them to place a drawing: each line in whole device units of the
    platform (pixels on Windows, points on the Mac), a row's height cut to them, not rounded, and
    a hidden row or column taking no space.

    Args:
        sheet_xml: The edited sheet's XML before the edit.
        styles_xml: ``xl/styles.xml``, whose Normal font sets the column units and the default
            row height; ``None`` for a workbook without one (Calibri 11).
        platform: ``"windows"`` (the default) or ``"mac"``, or an ``xlformat.Platform``: the
            Excel that will view the file.
    """
    from xlrecalc._sheet_sizes import sheet_sizes as measure

    return Sizes._of(measure(plain(sheet_xml), _plain(styles_xml), platform=platform))


def edit_drawing(xml: bytes, edit: Edit, /, *, sizes: Sizes | None = None) -> bytes:
    """The edited sheet's drawing part (its pictures', shapes' and charts' anchors) after ``edit``.

    A two-cell anchor moves and resizes, each corner on its own; a one-cell anchor, and a
    two-cell one Excel moves without sizing (``editAs="oneCell"``), moves with its top-left
    corner and keeps its size: with ``sizes``, its other corner is placed as that platform's
    Excel places it; without, rows and columns are counted alike. An absolute anchor stays.
    Cells shifted across part of the sheet move an anchor only when its columns (for cells shifted
    up or down; rows for left or right) lie within the shifted ones, as whole rows or columns
    would (capture ``structure_controls``).
    """
    if edit._edit.kind == "sort":  # only the sorted cells move
        return xml
    own = plain(xml, DRAWING)
    made = _structure.edit_drawing(own, edit._edit, sizes=None if sizes is None else sizes._sizes)
    return _kept(xml, own, made)


def edit_chart(xml: bytes, edit: Edit, /) -> bytes:
    """A chart part after ``edit``, whichever sheet it is on: its series' references moved.

    Deprecated, to be removed in 1.0: it warns (``DeprecationWarning``). To edit whole workbooks,
    use `xlcraft <https://github.com/sheetmill/xlcraft>`_, which moves their charts' references with
    each edit. To move a chart part's references yourself, use xlio's editing layer, from xlio 0.11:
    with ``package = xlio.edit.open(path)``, ``package.workbook().chart(part).references`` gives
    each reference's place (``where``) and ``text``, :func:`move` moves the text, and
    ``package.chart(part).set_reference(where, text)`` writes it back. xlio is the sheetmill
    project's internal package: it is not intended for direct use, and its API may change in any
    minor release.

    A renamed sheet is renamed in them (quoted as the name needs) and a deleted sheet's
    references become ``#REF!``. A known deviation (``QUIRKS.md``): Excel also rewrites the
    cached values of a series whose references are lost, writes its categories reading a deleted
    sheet as a multi-level reference (capture ``structure_paste``), and, in a chart left with no
    series that reads cells, moves the series' title and categories into its extensions.
    """
    warnings.warn(
        "structure.edit_chart is deprecated and will be removed in 1.0: edit the workbook with "
        "xlcraft, or move each reference with structure.move through xlio.edit (from xlio 0.11)",
        DeprecationWarning,
        stacklevel=2,
    )
    if edit._edit.kind == "sort":  # only the sorted cells move
        return xml
    own = plain(xml, DRAWING)
    return _kept(xml, own, _structure.edit_chart(own, edit._edit))


def edit_pivot_table(xml: bytes, edit: Edit, /) -> bytes | None:
    """A pivot table part of the edited sheet after ``edit``, or ``None`` when the edit deletes it.

    Returns:
        The table's new XML: its place moved by rows or columns inserted or deleted above or
        before it (its location may be one cell). ``None``: the edit deletes the table, as Excel
        does, by deleting its sheet, or rows, columns or cells that take all of its cells (its
        location and its report filters' cells above it; xlcraft's capture ``overwrites``). The
        caller drops the part and the sheet's relationship to it, as for :func:`edit_table`. The
        function leaves the pivot cache the table read to the caller, since other tables may share
        it. An edit through part of it is refused (:func:`refusal`).
    """
    if edit._edit.kind == "sort":  # only the sorted cells move
        return xml
    own = plain(xml)
    made = _structure.edit_pivot_table(own, edit._edit)
    return None if made is None else _kept(xml, own, made)


def edit_pivot_cache(xml: bytes, edit: Edit, /) -> bytes:
    """A pivot cache definition after ``edit``, whichever sheet its source is on.

    Its source range moves as a reference when its sheet is edited, a renamed sheet is renamed
    in it, and a deleted sheet's source is left as it is. A source given by a defined name
    follows the name (:func:`edit_workbook`).
    """
    if edit._edit.kind == "sort":  # only the sorted cells move
        return xml
    own = plain(xml)
    return _kept(xml, own, _structure.edit_pivot_cache(own, edit._edit))
