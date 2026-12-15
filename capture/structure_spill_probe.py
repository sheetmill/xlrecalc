"""Rows, columns and cells inserted or deleted through a dynamic array's spill: ``structure_spill``.

    uv run python -m capture.structure_spill_probe run          # Excel for Mac: every edit
    uv run python -m capture.structure_spill_probe base OUT     # write the base workbook only
    uv run python -m capture.structure_spill_probe job JOB OUT  # Windows: write the job
    uv run python -m capture.structure_spill_probe read JOB_DIR RESULT  # Windows: the capture

Whether Excel makes an edit through a dynamic array's spill range, as it refuses one through part
of a legacy array formula, and what the array then holds. The base (``build``): on ``S``, numbers
in A2:A5 and E10:H10, ``=A2:A5*10`` at C2 spilling down C2:C5, ``=E10:H10*10`` at E12 spilling
across E12:H12, the cells around them empty, both entered as dynamic arrays (``cm``) through
xlrecalc's ``set_formula``. Each edit (``EDITS``) is made on a fresh open and saved, by
``capture/structure_paste_probe.py``'s means; ``items`` records each formula as Excel writes it and
the values of rows 1 to 14, columns A to J.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

from capture.structure_paste_probe import Edit, Probe, _attrs, _rels, _unescape
from capture.structure_paste_probe import main as _main

NAME = "structure_spill"


def _edit(name: str, op: str, source: str, question: str) -> Edit:
    return Edit(name, op, "S", source, "S", "-", question)


EDITS: tuple[Edit, ...] = (
    _edit("none", "none", "-", "the base as Excel saves it, unedited"),
    _edit("row_inside", "insert_down", "3:3", "a row inserted through the spill C2:C5"),
    _edit("rows_inside", "insert_down", "3:4", "two rows inserted through it"),
    _edit("row_at_anchor", "insert_down", "2:2", "a row inserted at the anchor's row"),
    _edit("row_after", "insert_down", "6:6", "a row inserted just past the spill"),
    _edit("row_deleted", "delete_up", "4:4", "a row of the spill deleted"),
    _edit("row_anchor_deleted", "delete_up", "2:2", "the anchor's row deleted"),
    _edit("cell_inside", "insert_down", "C3:C3", "a cell inserted inside the spill, cells down"),
    _edit("cell_deleted", "delete_up", "C4:C4", "a cell of the spill deleted, cells up"),
    _edit("cells_across", "insert_down", "B3:D3", "cells across the spill inserted, cells down"),
    _edit("column_inside", "insert_right", "F:F", "a column inserted through the spill E12:H12"),
    _edit("column_deleted", "delete_left", "G:G", "a column of the spill deleted"),
    _edit("cell_right", "insert_right", "F12:F12", "a cell inserted inside it, cells right"),
    _edit("cell_left", "delete_left", "G12:G12", "a cell of it deleted, cells left"),
)


def build(path: Path) -> None:
    """The base workbook: openpyxl's values, the two dynamic arrays set by xlrecalc."""
    import openpyxl

    import xlrecalc

    wb = openpyxl.Workbook()
    s = wb.active
    assert s is not None
    s.title = "S"
    for r in range(2, 6):
        s.cell(r, 1, float(r))
    for c in range(5, 9):
        s.cell(10, c, float(c))
    plain = path.with_name(path.stem + "_plain.xlsx")
    wb.save(plain)
    engine = xlrecalc.load(plain)
    engine.set_formula("S!C2", "=A2:A5*10")
    engine.set_formula("S!E12", "=E10:H10*10")
    engine.save(path)
    plain.unlink()


_CELL = re.compile(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)


def items(path: Path) -> list[tuple[str, str, str, str]]:
    """Each formula on ``S`` as written (``t``, ``ref``, ``cm``, text), and each value in A1:J14."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    rels = _rels(parts, "xl/workbook.xml")
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<sheet\b([^>]*)/>", parts["xl/workbook.xml"].decode()):
        sheet = _attrs(m[1])
        if sheet["name"] != "S":
            continue
        xml = parts[rels[sheet["id"]]].decode("utf-8")
        for c in _CELL.finditer(xml):
            col, row, head, body = c[1], int(c[2]), _attrs(c[3]), c[4] or ""
            where = f"{col}{row}"
            f = re.search(r"<f\b([^>]*?)(?:/>|>(.*?)</f>)", body, re.S)
            if f is not None:
                fa = _attrs(f[1])
                shape = ",".join(f"{k}={fa[k]}" for k in ("t", "ref") if k in fa)
                if "cm" in head:
                    shape += ",cm"
                out.append(("formula", "S", where, f"{shape}|{_unescape(f[2] or '')}"))
            v = re.search(r"<v>(.*?)</v>", body, re.S)
            if row <= 14 and len(col) == 1 and col <= "J" and v is not None:
                kind = head.get("t", "n")
                out.append(("value", "S", where, f"{kind}|{_unescape(v[1])}"))
    return out


SPILL = Probe(
    NAME,
    EDITS,
    build,
    items,
    "capture/structure_spill_probe.py",
    f"probe {NAME}: rows, columns and cells inserted or deleted through a dynamic array's spill",
    [
        "# columns: edit, kind, sheet, key, value; kind result: saved, or refused with Excel's",
        "#   error number and message; formula: key the cell, value its t, ref and cm (a dynamic",
        "#   array's metadata) and its text; value: key the cell, value its type and value",
    ],
)


def main(argv: list[str] | None = None) -> None:
    """``capture/structure_paste_probe.py``'s actions on this probe."""
    _main(argv, SPILL, __doc__)


if __name__ == "__main__":
    main()
