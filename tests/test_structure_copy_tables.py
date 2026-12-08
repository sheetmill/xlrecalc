"""Copies that hold a whole table: formulas copied name the copy (xlio's capture ``copies``).

Excel for Mac and Excel for Windows, by keys and by the object model alike: copying ``Sales``
(A1:C6, a calculated column and a totals row) gives a table its copy names (``Sales3`` there:
the name is the caller's), and the copied calculated column and total name it; a copied part of
the table names ``Sales`` still. Rows below are those of xlio's ``tests/captures/copies.tsv``.
"""

from __future__ import annotations

import re

import pytest

from xlrecalc.structure import Edit, edit_sheet, refusal

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
CALC = "Sales[[#This Row],[Qty]]*2"
DATA = (
    f'<worksheet xmlns="{NS}"><sheetData>'
    '<row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>Qty'
    '</t></is></c><c r="C1" t="inlineStr"><is><t>Double</t></is></c></row>'
    + "".join(
        f'<row r="{k}"><c r="A{k}" t="inlineStr"><is><t>n{k}</t></is></c><c r="B{k}"><v>{k}</v>'
        f'</c><c r="C{k}"><f>{CALC}</f><v>{2 * k}</v></c></row>'
        for k in range(2, 6)
    )
    + '<row r="6"><c r="B6"><f>SUBTOTAL(109,Sales[Qty])</f><v>14</v></c></row>'
    "</sheetData></worksheet>"
).encode()
OTHER = f'<worksheet xmlns="{NS}"><sheetData/></worksheet>'.encode()
TABLE = (
    f'<table xmlns="{NS}" id="1" name="Sales" displayName="Sales" ref="A1:C6" '
    'totalsRowCount="1"><autoFilter ref="A1:C5"/><tableColumns count="3"><tableColumn id="1" '
    'name="Name"/><tableColumn id="2" name="Qty" totalsRowFunction="sum"/><tableColumn id="3" '
    f'name="Double"><calculatedColumnFormula>{CALC}</calculatedColumnFormula></tableColumn>'
    "</tableColumns></table>"
).encode()


def _formulas(xml: bytes) -> dict[str, str]:
    found = re.findall(r'<c r="([A-Z]+\d+)"[^>]*>(?:(?!</c>).)*?<f>(.*?)</f>', xml.decode(), re.S)
    return dict(found)


def _expected(*rows: tuple[str, str]) -> dict[str, str]:
    base = {f"C{k}": CALC for k in range(2, 6)} | {"B6": "SUBTOTAL(109,Sales[Qty])"}
    return base | dict(rows)


def test_a_table_copied_on_its_sheet() -> None:
    edit = Edit.copy_range("Data", (1, 1, 6, 3), (13, 1), tables={"Sales": "Sales3"})
    assert refusal(edit, DATA, [TABLE]).code == "copy.table"  # type: ignore[union-attr]
    assert refusal(edit, DATA, [TABLE], handled={"copy.table"}) is None
    got = _formulas(edit_sheet(DATA, edit, sheet="Data", edited=True))
    copy = "Sales3[[#This Row],[Qty]]*2"
    assert got == _expected(
        *((f"C{k}", copy) for k in range(14, 18)), ("B18", "SUBTOTAL(109,Sales3[Qty])")
    )


def test_a_table_copied_to_another_sheet() -> None:
    edit = Edit.copy_range(
        "Data", (1, 1, 6, 3), (2, 2), to_sheet="Other", tables={"Sales": "Sales3"}
    )
    assert refusal(edit, DATA, [TABLE], destination=OTHER, handled={"copy.table"}) is None
    assert _formulas(edit_sheet(DATA, edit, sheet="Data", edited=True)) == _expected()
    there = _formulas(edit_sheet(OTHER, edit, sheet="Other", edited=False, source=DATA))
    copy = "Sales3[[#This Row],[Qty]]*2"
    assert there == {f"D{k}": copy for k in range(3, 7)} | {"C7": "SUBTOTAL(109,Sales3[Qty])"}


def test_part_of_a_table_copied_names_the_table() -> None:
    edit = Edit.copy_range("Data", (2, 1, 3, 3), (20, 1))
    assert refusal(edit, DATA, [TABLE]) is None
    got = _formulas(edit_sheet(DATA, edit, sheet="Data", edited=True))
    assert got == _expected(("C20", CALC), ("C21", CALC))


def test_a_sheet_copied_with_its_table() -> None:
    edit = Edit.copy_sheet("Data", "Data (2)", ["Data", "Data (2)"], tables={"Sales": "Sales2"})
    assert refusal(edit, DATA, [TABLE]).code == "copy.table"  # type: ignore[union-attr]
    assert refusal(edit, DATA, [TABLE], handled={"copy.table"}) is None
    got = _formulas(edit_sheet(DATA, edit, sheet="Data (2)", edited=False))
    assert got["C2"] == "Sales2[[#This Row],[Qty]]*2"
    assert got["B6"] == "SUBTOTAL(109,Sales2[Qty])"
    assert repr(edit) == (
        "Edit.copy_sheet('Data', 'Data (2)', ['Data', 'Data (2)'], tables={'Sales': 'Sales2'})"
    )


def test_handled_takes_copy_codes_only() -> None:
    edit = Edit.copy_range("Data", (1, 1, 6, 3), (13, 1))
    with pytest.raises(ValueError, match=r"is not a copy\. code"):
        refusal(edit, DATA, [TABLE], handled={"range.merged"})
    with pytest.raises(ValueError, match="non-empty text"):
        Edit.copy_range("Data", (1, 1, 6, 3), (13, 1), tables={"Sales": ""})


def test_threads_and_drawings_the_caller_copies() -> None:
    threads = b'<ThreadedComments><threadedComment ref="A2" id="{1}"/></ThreadedComments>'
    drawing = (
        b'<xdr:wsDr xmlns:xdr="d"><xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col>'
        b"<xdr:colOff>0</xdr:colOff><xdr:row>1</xdr:row></xdr:from></xdr:twoCellAnchor></xdr:wsDr>"
    )
    edit = Edit.copy_range("Data", (2, 1, 3, 3), (20, 1))
    assert refusal(edit, DATA, threaded_comments=threads).code == "copy.threaded_comments"  # type: ignore[union-attr]
    assert refusal(edit, DATA, drawing=drawing).code == "copy.drawing"  # type: ignore[union-attr]
    both = {"copy.threaded_comments", "copy.drawing"}
    assert refusal(edit, DATA, threaded_comments=threads, drawing=drawing, handled=both) is None
