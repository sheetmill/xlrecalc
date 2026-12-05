"""Structural edits as Excel makes them, on a workbook's parts: bytes in, bytes out.

Inserting or deleting rows or columns, renaming or deleting a sheet: a program that writes a
workbook's parts itself asks this module for each part's new bytes. Nothing here opens, reads or
writes a package; each function takes a part's XML as stored (UTF-8 bytes) and returns its new
XML, keeping byte for byte the text the edit does not change. References move as Excel moves
them, captured from Excel for Mac and Excel for Windows (captures ``structure_edits``,
``structure_objects``, ``structure_more``, ``structure_places``, ``structure_formats``).

An edit is made by its constructors (:meth:`Edit.insert_rows` and its siblings) and applied part
by part, in this order:

1. ``reason = refusal(edit, sheet_xml, tables, pivots)``, with the edited sheet's XML, its table
   parts and its pivot tables' parts. A :class:`Refusal` (its ``code`` and message) means
   Excel refuses the edit or makes none: change nothing. Renaming or deleting a sheet is never
   refused here.
2. ``made, cells = effective_edit(edit, tables)``, with the edited sheet's table parts (for a
   deleted sheet, that sheet's): the edit as Excel makes it on a sheet with those tables, and the
   cells it then sets. Pass ``made`` to every later step, never ``edit``.
3. For every worksheet part: ``edit_sheet(xml, made, sheet=name, edited=name == edited_sheet,
   cells=cells if edited else None)``. Formulas move on every sheet, cells only on the edited
   one. When a sheet is deleted, drop its part instead (with its relationship, content type and
   the parts only it uses: the caller's to do).
4. For each table part of the edited sheet: ``edit_table(xml, made)``. ``None`` means the edit
   removes the table: drop the part, its relationship and the sheet's ``<tablePart>`` for it.
5. For the edited sheet's notes, when its rows or columns change: ``edit_notes(xml, made)`` for
   its comments part, ``edit_note_shapes(xml, made)`` for its legacy drawing (the VML part its
   ``<legacyDrawing>`` names) and ``edit_threaded_comments(xml, made)`` for its threaded
   comments part, each found through the sheet's relationships.
6. ``edit_workbook(workbook_xml, made)``: defined names moved, a sheet renamed or removed.
7. Drop ``xl/calcChain.xml``: the cells it lists have moved.

:func:`move` moves one formula's references, for a formula the caller holds outside these parts.

Not edited by this module yet (the caller keeps them as they are, or edits them itself):
drawings (the anchors of pictures, shapes and charts on the edited sheet), charts' series
references (a renamed or deleted sheet in a series, rows or columns moved under it), pivot
tables' places and pivot caches' sources, and the parts a deleted sheet or a removed table
leaves behind.
"""

from __future__ import annotations

from collections.abc import Mapping, Sequence
from dataclasses import dataclass

from xlrecalc import _structure
from xlrecalc._grammar import _mover
from xlrecalc._grammar._mover import MAX_COL, MAX_ROW

__all__ = [
    "Edit",
    "Refusal",
    "edit_note_shapes",
    "edit_notes",
    "edit_sheet",
    "edit_table",
    "edit_threaded_comments",
    "edit_workbook",
    "effective_edit",
    "move",
    "refusal",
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
            "Edit.insert_columns, Edit.delete_columns, Edit.rename_sheet, Edit.delete_sheet"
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


def _whole(n: object) -> bool:
    return isinstance(n, int) and not isinstance(n, bool)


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
        Captured: deleting every data row of a table keeps its first row, emptied; a table every
        row or column of which is deleted, or on a deleted sheet, is removed, and references to it
        become ``#REF!``, as do references to a deleted table column; a column inserted inside a
        table adds a table column named ``Column1``, written into its header cell; rows inserted
        at a table's totals row grow the ranges that end on its last data row.
    """
    made, cells = _structure.effective_edit(edit._edit, tables)
    return Edit._of(made), cells


@dataclass(frozen=True, slots=True)
class Refusal:
    """Why Excel makes no such edit: a code to act on and a message to show (``str()``).

    ``code`` is ``<lines>.<what>``: ``rows``, ``columns``, or ``cells`` for cells shifted across
    part of the sheet, then ``legacy_array`` (through part of a legacy array formula),
    ``off_grid`` (cells with content pushed past the last row or column), ``pivot_table``,
    ``table_header`` (rows deleted through a table's header but not the whole table) or ``table``
    (cells shifted through a table).
    """

    code: str
    message: str

    def __str__(self) -> str:
        return self.message


def refusal(
    edit: Edit, sheet_xml: bytes, /, tables: Sequence[bytes] = (), pivots: Sequence[bytes] = ()
) -> Refusal | None:
    """Why Excel makes no such edit on this sheet, or ``None`` when it makes it.

    Args:
        edit: The edit asked for.
        sheet_xml: The edited sheet's XML.
        tables: The sheet's table parts.
        pivots: The sheet's pivot tables' parts.

    Captured: an insertion through a legacy array (not at its first row or column), through a pivot
    table, or one that pushes a cell with content off the grid is refused; a deletion of part of
    a legacy array, of rows through a pivot table, or of rows through a table's header row but not
    the whole table is not made (Excel for Windows refuses it; Excel for Mac makes no change for
    some, without a message). Cells shifted through a table are refused here.
    """
    got = _structure.refusal(edit._edit, sheet_xml, tables, pivots)
    return None if got is None else Refusal(*got)


def move(
    text: str, edit: Edit, *, host: str | None, legacy: bool = True, in_name: bool = False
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

    Returns:
        The formula with its references moved, the rest of its text as it was.
    """
    return _mover.move(text, edit._edit, host=host, legacy=legacy, in_name=in_name)


def edit_sheet(
    xml: bytes,
    edit: Edit,
    /,
    *,
    sheet: str,
    edited: bool,
    cells: Mapping[str, str | None] | None = None,
) -> bytes:
    """A worksheet's XML after ``edit``.

    Args:
        xml: The worksheet part.
        edit: The edit as made (:func:`effective_edit`'s).
        sheet: This sheet's name.
        edited: Whether this is the edited sheet: there cells, merges, hyperlinks' cells,
            column widths and the dimension move; on every sheet formulas, array and shared
            formulas, conditional formats and data validation move.
        cells: On the edited sheet, the cells :func:`effective_edit` gave, set after the move.
    """
    return _structure.edit_sheet(xml, edit._edit, sheet=sheet, edited=edited, cells=cells)


def edit_workbook(xml: bytes, edit: Edit, /) -> bytes:
    """``xl/workbook.xml`` after ``edit``: defined names moved, a sheet renamed or removed.

    A deleted sheet's entry goes, with its print titles and print area; its other defined names
    become the workbook's.
    """
    return _structure.edit_workbook(xml, edit._edit)


def edit_table(xml: bytes, edit: Edit, /) -> bytes | None:
    """A table part of the edited sheet after ``edit``, or ``None`` when the edit removes it.

    Returns:
        The table's new XML: its range moved (growing with rows inserted inside it or at its
        totals row), its autoFilter over its header and data rows, a deleted totals row gone,
        deleted columns' table columns removed and inserted ones added. ``None``: the caller drops
        the part, its relationship and the sheet's ``<tablePart>`` for it.
    """
    return _structure.edit_table(xml, edit._edit)


def edit_notes(xml: bytes, edit: Edit, /) -> bytes:
    """The edited sheet's comments part (its notes, ``xl/commentsN.xml``) after ``edit``.

    Each note moves with its cell, shifted cells included, and goes with a deleted cell. Renaming
    or deleting a sheet leaves the part as it is (a deleted sheet's part goes with the sheet).
    """
    return _structure.edit_comments(xml, edit._edit)


def edit_note_shapes(xml: bytes, edit: Edit, /) -> bytes:
    """The edited sheet's legacy drawing (the VML part of its notes' boxes) after ``edit``.

    Each note's shape follows its cell and its box moves as far as the cell, its size kept,
    stopping at the grid's top or left edge; a deleted cell's shape goes. Other shapes in the
    part are kept as they are.
    """
    return _structure.edit_vml(xml, edit._edit)


def edit_threaded_comments(xml: bytes, edit: Edit, /) -> bytes:
    """The edited sheet's threaded comments part after ``edit``.

    Each comment moves with its cell, shifted cells included, and goes with a deleted cell,
    its replies too. Excel keeps a note beside each threaded comment: edit it with
    :func:`edit_notes` and :func:`edit_note_shapes`.
    """
    return _structure.edit_threaded_comments(xml, edit._edit)
