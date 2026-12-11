"""Cells of a formula filled over a range, pasted over, copied and moved: ``structure_shared``.

    uv run python -m capture.structure_shared_probe run          # Excel for Mac: every edit
    uv run python -m capture.structure_shared_probe base OUT     # write the base workbook only
    uv run python -m capture.structure_shared_probe job JOB OUT  # Windows: write the job
    uv run python -m capture.structure_shared_probe read JOB_DIR RESULT  # Windows: the capture

Excel keeps a formula filled over a range once, in the range's first cell; the others point to it
(``t="shared"``). The base (``build``): on sheet ``S``, numbers in A1:A12 and D1:F1, and three such
formulas, written as Excel writes them: B2:B9 down a column (``A2*2``), D3:F3 along a row
(``D1+1``) and H2:I5 as a block (``$A2+H$1``). Each edit (``EDITS``) is made on a fresh open and
saved, by ``capture/structure_paste_probe.py``'s means, and recorded as it records its own.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

from capture.structure_paste_probe import COLUMNS, Edit, Probe, items
from capture.structure_paste_probe import main as _main

NAME = "structure_shared"


def _edit(name: str, op: str, source: str, to: str, question: str, to_sheet: str = "S") -> Edit:
    return Edit(name, op, "S", source, to_sheet, to, question)


EDITS: tuple[Edit, ...] = (
    _edit("none", "none", "-", "-", "the base as Excel saves it, unedited"),
    # pasted over
    _edit("over_first", "copy", "A12", "B2", "a number copied onto the first cell"),
    _edit("over_first_two", "copy", "A11:A12", "B2", "two numbers onto the first two"),
    _edit("over_middle", "copy", "A12", "B5", "a number onto a later cell"),
    _edit("over_last", "copy", "A12", "B9", "a number onto the last cell"),
    _edit("over_but_last", "copy", "A1:A7", "B2", "numbers onto all but the last"),
    _edit("over_row_first", "copy", "A12", "D3", "onto the first cell of a row's formula"),
    _edit("over_block_first", "copy", "A12", "H2", "onto the first cell of a block's"),
    _edit("over_block_row", "copy", "A11:A12", "H2", "onto the first column's first two cells"),
    _edit("move_over_first", "cut", "A12", "B2", "a number moved onto the first cell"),
    # copied elsewhere
    _edit("copy_later", "copy", "B4", "M3", "a later cell copied"),
    _edit("copy_later_two", "copy", "B4:B5", "M3", "two later cells copied"),
    _edit("copy_later_fill", "copy", "B4", "M3:M6", "a later cell copied over four"),
    _edit("copy_first", "copy", "B2", "M3", "the first cell copied"),
    _edit("copy_first_three", "copy", "B2:B4", "M3", "the first three cells copied"),
    _edit("copy_all", "copy", "B2:B9", "M3", "all copied"),
    _edit("copy_later_sheet", "copy", "B4:B6", "M3", "later cells copied to a sheet", "T"),
    _edit("copy_row_later", "copy", "E3:F3", "M3", "later cells of a row's formula copied"),
    _edit("copy_block_later", "copy", "H3:I4", "M3", "the middle of a block copied"),
    _edit("copy_later_first", "copy", "B5:B6", "B2", "later cells copied onto the first two"),
    _edit("copy_first_down", "copy", "B2:B3", "B8", "the first two copied onto the last"),
    # moved
    _edit("move_first", "cut", "B2", "M2", "the first cell moved away"),
    _edit("move_first_two", "cut", "B2:B3", "M8", "the first two moved away"),
    _edit("move_later", "cut", "B5", "M2", "a later cell moved away"),
    _edit("move_later_two", "cut", "B5:B6", "M2", "two later cells moved away"),
    _edit("move_last", "cut", "B9", "M2", "the last cell moved away"),
    _edit("move_all", "cut", "B2:B9", "M3", "all moved"),
    _edit("move_later_first", "cut", "B5:B6", "B2", "later cells moved onto the first two"),
    _edit("move_first_down", "cut", "B2", "B5", "the first cell moved onto a later one"),
    _edit("move_first_sheet", "cut", "B2", "M3", "the first cell moved to a sheet", "T"),
    _edit("move_later_sheet", "cut", "B4:B6", "M3", "later cells moved to a sheet", "T"),
    _edit("move_all_sheet", "cut", "B2:B9", "M3", "all moved to a sheet", "T"),
    _edit("move_row_first", "cut", "D3", "M3", "the first cell of a row's formula moved"),
    _edit("move_block_first", "cut", "H2:I2", "M3", "a block's first row moved"),
    _edit("move_read_first", "cut", "A2", "M2", "the cell the first formula reads moved"),
    _edit("move_read_later", "cut", "A5", "M5", "the cell a later formula reads moved"),
    _edit("move_read_with_first", "cut", "A2:B2", "M2", "the first cell and the one it reads"),
    # deleted and shifted
    _edit("row_first", "delete_up", "2:2", "-", "the first cell's row deleted"),
    _edit("cells_first", "delete_up", "B2", "-", "the first cell deleted, the others up"),
    _edit("left_first", "delete_left", "B2", "-", "the first cell deleted, its row left"),
    _edit("right_first", "insert_right", "B2", "-", "a cell inserted at the first one"),
    _edit("down_first", "insert_down", "B2", "-", "a cell inserted above, the column down"),
)  # fmt: skip


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import openpyxl

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t = wb.create_sheet("T")
    for r in range(1, 13):
        s.cell(r, 1, float(r))
        t.cell(r, 1, float(100 + r))
    for c in range(4, 7):
        s.cell(1, c, float(c * 10))
    s["H1"], s["I1"] = 1000.0, 2000.0
    for area, first in (("B2:B9", "A2*2"), ("D3:F3", "D1+1"), ("H2:I5", "$A2+H$1")):
        for row in s[area]:
            for cell in row:
                cell.value = f"=SHARED({area},{first})"
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    name = "xl/worksheets/sheet1.xml"
    seen: list[str] = []

    def shared(m: re.Match[str]) -> str:
        area, first = m.groups()
        if area in seen:
            return f'<f t="shared" si="{seen.index(area)}"/>'
        seen.append(area)
        return f'<f t="shared" ref="{area}" si="{len(seen) - 1}">{first}</f>'

    xml = re.sub(r"<f>SHARED\(([A-Z0-9:]+),(.*?)\)</f>", shared, parts[name].decode())
    assert len(seen) == 3
    parts[name] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


SHARED = Probe(
    NAME,
    EDITS,
    build,
    items,
    "capture/structure_shared_probe.py",
    f"probe {NAME}: cells of filled formulas pasted over, copied, moved and deleted",
    COLUMNS,
)


def main(argv: list[str] | None = None) -> None:
    """``capture/structure_paste_probe.py``'s actions on this probe."""
    _main(argv, SHARED, __doc__)


if __name__ == "__main__":
    main()
