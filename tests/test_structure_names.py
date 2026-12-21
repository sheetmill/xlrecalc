"""A deleted sheet's local names (``structure.edit_workbook``'s ``names_in_use``) against Excel's
copies on both platforms (capture ``structure_names``).

The probe's base is built, its sheet ``X`` deleted through the public structure API, the names the
other sheets read found with ``names_read``, and the defined names and sheet ``A``'s formulas
compared with Excel's (formulas by their text: nothing is recalculated here).
"""

from __future__ import annotations

import re
import zipfile
from collections import defaultdict
from pathlib import Path

import pytest
from capture import structure_names_probe as probe

from xlrecalc import structure

pytest.importorskip("openpyxl")  # the probe builds its base with it

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("mac", "windows")


def _rows(platform: str) -> dict[str, set[tuple[str, ...]]]:
    name = f"{probe.NAME}.tsv"
    path = CAPTURES / (name if platform == "mac" else f"windows/{name}")
    out: dict[str, set[tuple[str, ...]]] = defaultdict(set)
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            edit, kind, *rest = line.split("\t")
            if kind == "formula":  # its text: the value is Excel's recalculation
                rest[-1] = rest[-1].split(" = ")[0]
            if kind != "result":
                out[edit].add((kind, *rest))
    return out


def _deleted(tmp_path: Path, names_in_use: bool) -> set[tuple[str, ...]]:
    base = tmp_path / "base.xlsx"
    probe.build(base)
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"]
    order = [m.decode() for m in re.findall(rb'<sheet\b[^>]*?\bname="([^"]*)"', book)]
    sheets = {s: f"xl/worksheets/sheet{k}.xml" for k, s in enumerate(order, 1)}
    edit = structure.Edit.delete_sheet("X", order)
    used: set[str] = set()
    for s, part in sheets.items():
        if s != "X":
            used |= structure.names_read(parts[part], "X")
    new = structure.edit_workbook(book, edit, names_in_use=used if names_in_use else None)
    a = structure.edit_sheet(parts[sheets["A"]], edit, sheet="A", edited=False).decode()
    left = [s for s in order if s != "X"]
    out: set[tuple[str, ...]] = set()
    for m in re.finditer(r"<definedName\b([^>]*)>(.*?)</definedName>", new.decode(), re.S):
        local = re.search(r'localSheetId="(\d+)"', m.group(1))
        name = re.search(r'\bname="([^"]*)"', m.group(1))
        assert name is not None
        out.add(("name", "book" if local is None else left[int(local[1])], name[1], m.group(2)))
    for m in re.finditer(r'<c r="(A\d+)"[^>]*>(.*?)</c>', a, re.S):
        f = re.search(r"<f>([^<]*)</f>", m.group(2))
        out.add(("formula", "A", m.group(1), f.group(1) if f else "-"))
    return out


@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_deleted_sheets_names_stay_only_where_read(platform: str, tmp_path: Path) -> None:
    assert _deleted(tmp_path, names_in_use=True) == _rows(platform)["del_x"]


def test_without_names_in_use_every_local_name_stays(tmp_path: Path) -> None:
    rows = _deleted(tmp_path, names_in_use=False)
    got = {r[2] for r in rows if r[0] == "name" and r[1] == "book"}
    assert got == {"wbRef", "wbX", "xUsed", "xFree", "xSelf", "xByName", "xOther"}


def test_names_read_finds_the_sheets_names_in_every_formula() -> None:
    xml = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        b'<sheetData><row r="1"><c r="A1"><f>\'My X\'!a+x!B+Y!c+SUM(X!A1)</f></c>'
        b'<c r="A2"><f t="shared" ref="A2:A3" si="0">X!d&amp;"X!e"</f></c>'
        b'<c r="A3"><f t="shared" si="0"/></c></row></sheetData>'
        b'<conditionalFormatting sqref="A1"><cfRule type="expression" priority="1">'
        b"<formula>X!f</formula></cfRule></conditionalFormatting>"
        b'<dataValidations count="1"><dataValidation sqref="A1"><formula1>X:Z!g</formula1>'
        b"<formula2>X!h</formula2></dataValidation></dataValidations></worksheet>"
    )
    assert structure.names_read(xml, "X") == {"B", "d", "f", "h"}
    assert structure.names_read(xml, "my x") == {"a"}
