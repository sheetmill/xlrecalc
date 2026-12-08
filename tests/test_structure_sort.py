"""``structure.Edit.sort``: Data > Sort's rearrangement of a sheet's cells (capture
``sort_order``, Excel for Mac and Excel for Windows).

The probe's workbook is sorted part by part, its order worked out with ``xlrecalc.sort_key``, and
each recorded cell's formula and value compared with Excel's sorted copy.
"""

from __future__ import annotations

import ast
import re
import zipfile
from pathlib import Path

import pytest

import xlrecalc
from xlrecalc.structure import (
    Edit,
    edit_note_shapes,
    edit_notes,
    edit_sheet,
    edit_threaded_comments,
    edit_workbook,
    move,
    refusal,
)

CAPTURES = Path(__file__).with_name("captures")


def _captured(platform: str) -> dict[tuple[str, str], tuple[object, object]]:
    path = CAPTURES / ("sort_order.tsv" if platform == "mac" else "windows/sort_order.tsv")
    lines = path.read_text(encoding="utf-8").splitlines()
    rows = [line.split("\t") for line in lines if not line.startswith("#")]
    out = {}
    for r in rows:
        f = ast.literal_eval(r[2])
        out[(r[0], r[1])] = (None if f == "-" else f[0], ast.literal_eval(r[4]))
    return out


def _sheet_parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        book = z.read("xl/workbook.xml").decode()
        names = re.findall(r'<sheet\b[^>]*?name="([^"]+)"', book)
        return {n: z.read(f"xl/worksheets/sheet{k}.xml") for k, n in enumerate(names, 1)}


def _cells(xml: bytes) -> dict[str, tuple[str | None, str | None]]:
    out = {}
    for m in re.finditer(r'<c r="([A-Z]+\d+)"[^>]*?(?:/>|>(.*?)</c>)', xml.decode(), re.S):
        body = m.group(2) or ""
        f = re.search(r"<f>(.*?)</f>", body)
        v = re.search(r"<v>(.*?)</v>", body) or re.search(r"<t>(.*?)</t>", body)
        out[m.group(1)] = (
            f.group(1).replace("&quot;", '"') if f else None,
            v.group(1) if v else None,
        )
    return out


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_formulas_move_as_excel_moves_them(tmp_path: Path, platform: str) -> None:
    pytest.importorskip("openpyxl")
    from capture.sort_probe import FORMULAS, build

    build(tmp_path / "base.xlsx")
    xml = _sheet_parts(tmp_path / "base.xlsx")["f"]
    keys = [FORMULAS[f"A{k}"] for k in range(1, 6)]
    order = sorted(range(5), key=lambda k: xlrecalc.sort_key(keys[k], platform=platform))
    edit = Edit.sort("f", (1, 1, 5, 8), order)
    assert refusal(edit, xml) is None
    got = _cells(edit_sheet(xml, edit, sheet="f", edited=True))
    want = _captured(platform)
    for (sheet, ref), (formula, value) in want.items():
        if sheet != "f":
            continue
        g_formula, g_value = got.get(ref, (None, None))
        assert g_formula == formula, ref
        if formula is None:
            assert (float(g_value) if g_value else None) == value, ref


def test_nothing_else_changes() -> None:
    edit = Edit.sort("S", (1, 1, 3, 2), [2, 0, 1])
    assert move("S!A1+A2", edit, host="T") == "S!A1+A2"
    other = (
        b'<worksheet><sheetData><row r="1"><c r="A1"><f>S!A1</f></c></row></sheetData></worksheet>'
    )
    assert edit_sheet(other, edit, sheet="T", edited=False) == other
    book = (
        b'<workbook><definedNames><definedName name="n">S!$A$1</definedName></definedNames>'
        b"</workbook>"
    )
    assert edit_workbook(book, edit) == book


def test_shared_formulas_are_written_plainly() -> None:
    xml = (
        b'<worksheet><sheetData><row r="1"><c r="A1"><v>2</v></c><c r="B1"><f t="shared" '
        b'ref="B1:B3" si="0">A1*2</f></c></row><row r="2"><c r="A2"><v>1</v></c><c r="B2">'
        b'<f t="shared" si="0"/></c></row><row r="3"><c r="A3"><v>3</v></c><c r="B3"><f '
        b't="shared" si="0"/></c></row></sheetData></worksheet>'
    )
    edit = Edit.sort("S", (1, 1, 2, 2), [1, 0])
    got = _cells(edit_sheet(xml, edit, sheet="S", edited=True))
    assert got["A1"] == (None, "1")
    assert got["B1"][0] == "A1*2"
    assert got["B2"][0] == "A2*2"
    assert got["B3"][0] == "A3*2"  # outside the box, written plainly where it is


def test_what_it_refuses() -> None:
    merged = b'<worksheet><sheetData/><mergeCells><mergeCell ref="A2:B2"/></mergeCells></worksheet>'
    found = refusal(Edit.sort("S", (1, 1, 3, 2), [0, 1, 2]), merged)
    assert found is not None
    assert found.code == "sort.merged"
    array = (
        b'<worksheet><sheetData><row r="1"><c r="A1"><f t="array" ref="A1">1</f></c></row>'
        b"</sheetData></worksheet>"
    )
    found = refusal(Edit.sort("S", (1, 1, 2, 1), [1, 0]), array)
    assert found is not None
    assert found.code == "sort.array"
    with pytest.raises(ValueError, match="rearrangement"):
        Edit.sort("S", (1, 1, 3, 1), [0, 0, 1])
    assert repr(Edit.sort("S", (1, 1, 1, 3), [2, 1, 0], by_columns=True)) == (
        "Edit.sort('S', (1, 1, 1, 3), [2, 1, 0], by_columns=True)"
    )


# xlcraft's captures sort_moves and sort_more (Excel for Mac and Excel for Windows alike): the
# list A1:D6 sorted by Qty (B: 30, 10, 50, 20, 40) ascending under its header row.
_QTY_ORDER = [1, 3, 0, 4, 2]
_LINKS = (
    b'<worksheet><sheetData><row r="2"><c r="B2"><v>30</v></c></row></sheetData><hyperlinks>'
    b'<hyperlink ref="A4" r:id="rId1"/><hyperlink ref="A4:A5" r:id="rId2"/>'
    b'<hyperlink ref="C2:D2" r:id="rId3"/></hyperlinks></worksheet>'
)


def _links(xml: bytes) -> list[str]:
    return re.findall(r'<hyperlink ref="([^"]*)"', xml.decode())


@pytest.mark.parametrize(
    ("box", "links"),
    [
        ((2, 1, 6, 4), ["A6", "A4:A5", "C4:D4"]),  # the whole list
        ((2, 2, 6, 4), ["A4", "A4:A5", "C4:D4"]),  # column A left out
    ],
)
def test_links_of_one_line_go_with_it(box: tuple[int, int, int, int], links: list[str]) -> None:
    """A link on a cell of the box, or over cells of one of its rows, goes with the row; one
    over rows the sort parts (A4:A5), or outside the box, stays."""
    edit = Edit.sort("S", box, _QTY_ORDER)
    assert _links(edit_sheet(_LINKS, edit, sheet="S", edited=True)) == links


def test_notes_and_threads_go_with_their_rows() -> None:
    edit = Edit.sort("S", (2, 2, 6, 4), _QTY_ORDER)
    notes = (
        b'<comments><commentList><comment ref="B3" authorId="0"><text><t>n</t></text></comment>'
        b'<comment ref="A3" authorId="0"><text><t>out</t></text></comment></commentList></comments>'
    )
    assert re.findall(rb'ref="(\w+)"', edit_notes(notes, edit)) == [b"B2", b"A3"]
    threads = (
        b'<ThreadedComments><threadedComment ref="B3" id="{1}"><text>t</text></threadedComment>'
        b"</ThreadedComments>"
    )
    assert b'ref="B2"' in edit_threaded_comments(threads, edit)
    shape = (
        b'<xml xmlns:x="urn:schemas-microsoft-com:office:excel"><v:shape id="_x0000_s1025">'
        b'<x:ClientData ObjectType="Note"><x:Anchor>2, 15, 1, 10, 4, 15, 5, 4</x:Anchor>'
        b"<x:Row>2</x:Row><x:Column>1</x:Column></x:ClientData></v:shape></xml>"
    )
    moved = edit_note_shapes(shape, edit)
    assert b"<x:Row>1</x:Row>" in moved
    assert b"<x:Column>1</x:Column>" in moved
    assert b"<x:Anchor>2, 15, 0, 10, 4, 15, 4, 4</x:Anchor>" in moved  # the box as far
