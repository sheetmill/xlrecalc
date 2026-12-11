"""Sparklines without data, and dated ones, under structural edits: ``structure_sparklines``.

    uv run python -m capture.structure_sparklines_probe run          # Excel for Mac: every edit
    uv run python -m capture.structure_sparklines_probe base OUT     # write the base workbook only
    uv run python -m capture.structure_sparklines_probe job JOB OUT  # Windows: write the job
    uv run python -m capture.structure_sparklines_probe read JOB_DIR RESULT  # Windows: the capture

A sparkline without data is an ``x14:sparkline`` with no ``xm:f``; a group with a date axis names
its dates in an ``xm:f`` of its own, before its sparklines. The base (``build``): on ``S`` numbers
in B2:E5 and dates in B7:E7; a group of sparklines at F2:F5, each over its row's B:E but F3, which
has no data; one without data alone in its group at H2; a group with a date axis over B7:E7 at
J2:J3; one over ``T!B5:E5`` at L4. On ``T``, whose numbers are in B5:E5, a group of a sparkline over
``S!B2:E2`` at B2 and one without data at B3. Each edit (``EDITS``) is made on a fresh open and
saved, by ``capture/structure_paste_probe.py``'s means; ``items`` records every group.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

from capture.structure_paste_probe import Edit, Probe, _attrs, _rels, _unescape
from capture.structure_paste_probe import main as _main
from capture.structure_ranges_probe import _group, _sparklines

NAME = "structure_sparklines"


def _edit(
    name: str, op: str, sheet: str, source: str, to: str, question: str, to_sheet: str = ""
) -> Edit:
    return Edit(name, op, sheet, source, to_sheet or sheet, to, question)


EDITS: tuple[Edit, ...] = (
    _edit("none", "none", "S", "-", "-", "the base as Excel saves it, unedited"),
    _edit("row_above", "insert_down", "S", "1:1", "-", "a row inserted above everything"),
    _edit("row_at", "insert_down", "S", "3:3", "-", "a row inserted after H2 and at F3"),
    _edit("row_after", "insert_down", "S", "4:4", "-", "a row inserted after F3"),
    _edit("row_gone", "delete_up", "S", "3:3", "-", "the row of F3 deleted"),
    _edit("row_data", "delete_up", "S", "2:2", "-", "the data of T's sparkline deleted"),
    _edit("rows_gone", "delete_up", "S", "2:5", "-", "all the data and the sparklines deleted"),
    _edit("column_at", "insert_right", "S", "F:F", "-", "a column inserted before F"),
    _edit("column_after", "insert_right", "S", "I:I", "-", "a column inserted after H2"),
    _edit("column_gone", "delete_left", "S", "H:H", "-", "the column of H2 deleted"),
    _edit("columns_data", "delete_left", "S", "B:E", "-", "every column of data deleted"),
    _edit("column_inside", "insert_right", "S", "C:C", "-", "a column inserted inside the data"),
    _edit("dates_row", "insert_down", "S", "6:6", "-", "a row inserted above the dates"),
    _edit("dates_gone", "delete_up", "S", "7:7", "-", "the dates deleted"),
    _edit("cells_after", "insert_down", "S", "F4:F4", "-", "a cell inserted below F3"),
    _edit("cells_gone", "delete_up", "S", "F3:F3", "-", "F3 deleted, the cells below moved up"),
    _edit("cells_data", "delete_up", "S", "B2:E2", "-", "the cells F2 and T's B2 read deleted"),
    _edit("renamed", "rename", "S", "New S", "-", "the sheet renamed"),
    _edit("sheet_gone", "delete_sheet", "T", "-", "-", "the sheet L4 reads deleted"),
    _edit("source_gone", "delete_sheet", "S", "-", "-", "the sheet T's B2 reads deleted"),
    # copies and moves (cut and paste) of sparklines' cells and of their data
    _edit("copy_one", "copy", "S", "F2", "F10", "a sparkline copied"),
    _edit("copy_none", "copy", "S", "F3", "F11", "one without data copied"),
    _edit("copy_group", "copy", "S", "F2:F5", "G10", "a whole group copied"),
    _edit("copy_dated", "copy", "S", "J2", "J10", "one of a dated group copied"),
    _edit("copy_over", "copy", "S", "F2", "F3", "one copied onto another of its group"),
    _edit("copy_plain", "copy", "S", "B2", "H2", "a plain cell copied onto one"),
    _edit("copy_to", "copy", "S", "F2:F3", "F2", "copied to the other sheet", "T"),
    _edit("cut_one", "cut", "S", "F2", "F10", "a sparkline moved"),
    _edit("cut_group", "cut", "S", "F2:F5", "G10", "a whole group moved"),
    _edit("cut_data", "cut", "S", "B2:E2", "B12", "the data of F2, J2 and T's B2 moved"),
    _edit("cut_part", "cut", "S", "C2:D2", "C12", "part of that data moved"),
    _edit("cut_dates", "cut", "S", "B7:E7", "B14", "a date axis's dates moved"),
    _edit("cut_plain", "cut", "S", "B2", "H2", "a plain cell moved onto one"),
    _edit("cut_to", "cut", "S", "F2:F3", "F2", "moved to the other sheet", "T"),
    _edit("cut_other", "cut", "T", "B5:E5", "B9", "the data on another sheet of L4 moved"),
)


def build(path: Path) -> None:
    """The base workbook (openpyxl's, the sparklines added to its sheets' XML)."""
    import openpyxl

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t = wb.create_sheet("T")
    for c in range(2, 6):
        for r in range(2, 6):
            s.cell(r, c, float(r * 10 + c))
        s.cell(7, c, 45000.0 + c * c).number_format = "yyyy-mm-dd"
        t.cell(5, c, float(c))
    wb.save(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    rows = [(f"S!B{r}:E{r}" if r != 3 else "", f"F{r}") for r in range(2, 6)]
    dated = _group([("S!B2:E2", "J2"), ("S!B3:E3", "J3")])
    groups = {
        "sheet1": [rows, [("", "H2")], [("S!B2:E2", "J2")], [("T!B5:E5", "L4")]],
        "sheet2": [[("S!B2:E2", "B2"), ("", "B3")]],
    }
    for sheet, pairs in groups.items():
        name = f"xl/worksheets/{sheet}.xml"
        block = _sparklines(pairs).replace("<xm:f></xm:f>", "")
        block = block.replace(_group([("S!B2:E2", "J2")]), dated)
        block = block.replace(
            dated,
            dated.replace("<x14:sparklineGroup ", '<x14:sparklineGroup dateAxis="1" ').replace(
                "<x14:sparklines>", "<xm:f>S!B7:E7</xm:f><x14:sparklines>"
            ),
        )
        xml = parts[name].decode("utf-8")
        parts[name] = xml.replace("</worksheet>", block + "</worksheet>").encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def items(path: Path) -> list[tuple[str, str, str, str]]:
    """Each sheet's groups of sparklines, in the file's order."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    rels = _rels(parts, "xl/workbook.xml")
    out: list[tuple[str, str, str, str]] = []

    def data(text: str) -> str:
        found = re.search(r"<xm:f>(.*?)</xm:f>", text, re.S)
        return "none" if found is None else _unescape(found[1])

    for m in re.finditer(r"<sheet\b([^>]*)/>", parts["xl/workbook.xml"].decode()):
        sheet = _attrs(m[1])
        xml = parts[rels[sheet["id"]]].decode("utf-8")
        blocks = re.findall(r"<x14:sparklineGroups\b.*?(?:/>|</x14:sparklineGroups>)", xml, re.S)
        out.append(("extension", sheet["name"], "sparklineGroups", str(len(blocks))))
        groups = re.finditer(r"<x14:sparklineGroup\b([^>]*)>(.*?)</x14:sparklineGroup>", xml, re.S)
        for k, g in enumerate(groups, 1):
            head, _, lines = g[2].partition("<x14:sparklines>")
            dated = _attrs(g[1]).get("dateAxis", "0")
            out.append(("group", sheet["name"], str(k), f"dateAxis={dated}|{data(head)}"))
            for s in re.finditer(r"<x14:sparkline>(.*?)</x14:sparkline>", lines, re.S):
                at = re.search(r"<xm:sqref>(.*?)</xm:sqref>", s[1], re.S)
                cell = "none" if at is None else at[1]
                out.append(("sparkline", sheet["name"], f"{k}:{cell}", data(s[1])))
    return out


SPARKLINES = Probe(
    NAME,
    EDITS,
    build,
    items,
    "capture/structure_sparklines_probe.py",
    f"probe {NAME}: structural edits on sheets with sparklines without data and with dates",
    [
        "# columns: edit, kind, sheet, key, value; kind result: saved, or refused with Excel's",
        "#   error number and message; extension: how many lists of groups the sheet holds; group:",
        "#   key its place, value its dateAxis and the dates' range; sparkline: key group:cell,",
        "#   value its data; none: not written",
    ],
)


def main(argv: list[str] | None = None) -> None:
    """``capture/structure_paste_probe.py``'s actions on this probe."""
    _main(argv, SPARKLINES, __doc__)


if __name__ == "__main__":
    main()
