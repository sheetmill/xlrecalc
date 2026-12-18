"""Copies, moves and structural edits on Excel's own save of a base (capture ``structure_paste``).

The base is the unedited save of ``capture/structure_paste_probe.py``'s workbook, as Excel for
each platform wrote it (committed, stripped). Each edit is made part by part
(``tests/test_structure.py``'s ``apply``; a sheet's copy by the glue below) and read back with the
probe's recorder: every row record, dimension, cell (its format as what it applies, its type,
value and formula with its attributes), merge, ignored error range in the file's order and chart
series must be what Excel saved, but a formula cell's cached value, a legacy array's other cells'
values, a chart's caches and a shared formula's group number (``si``), which are a
recalculation's and a writer's.
"""

from __future__ import annotations

import re
import zipfile
from collections import defaultdict
from pathlib import Path

import pytest
from capture.structure_paste_probe import EDITS, items

from tests.test_structure import _sheet_parts, apply
from tests.test_structure_copy import _box
from xlrecalc import structure
from xlrecalc._grammar._mover import Edit
from xlrecalc._structure import refusal

pytestmark = pytest.mark.filterwarnings(
    "ignore:structure.edit_chart is deprecated:DeprecationWarning"
)  # its results are still tested here

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("mac", "windows")


def _rows(path: Path) -> dict[str, list[tuple[str, ...]]]:
    out: dict[str, list[tuple[str, ...]]] = defaultdict(list)
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            edit, *rest = line.split("\t")
            out[edit].append(tuple(rest))
    return out


ROWS = {
    "mac": _rows(CAPTURES / "structure_paste.tsv"),
    "windows": _rows(CAPTURES / "windows" / "structure_paste.tsv"),
}
BASES = {
    "mac": CAPTURES / "structure_paste_base.xlsx",
    "windows": CAPTURES / "windows" / "structure_paste_base.xlsx",
}
_SHIFTS = {"insert_down": (True, 1), "insert_right": (False, 1)}
_SHIFTS |= {"delete_up": (True, -1), "delete_left": (False, -1)}


def to_edit(e) -> Edit | None:
    """The probe's edit as the mover's; ``None`` for the unedited save and a sheet's copy."""
    if e.op in ("copy", "cut"):
        box = _box(e.source)
        kind = "copy" if e.op == "copy" else "move"
        to = _box(e.to)[:2]
        return Edit(kind, e.sheet, box=box, to_sheet=e.to_sheet, to=to, repeat=(1, 1))
    if e.op == "delete_sheet":
        return structure.Edit.delete_sheet(e.sheet, ["S", "T", "U"])._edit
    if e.op in _SHIFTS:
        rows, sign = _SHIFTS[e.op]
        whole_columns = re.fullmatch(r"[A-Z]+:[A-Z]+", e.source) is not None
        first, last = (f"{x}1" for x in e.source.split(":")) if whole_columns else ("", "")
        r1, c1, r2, c2 = _box(f"{first}:{last}") if whole_columns else _box(e.source)
        whole_rows = c1 == 1 and c2 == 16_384
        if rows:
            span = None if whole_rows else (c1, c2)
            count, at = r2 - r1 + 1, r1
        else:
            span = None if whole_columns else (r1, r2)
            count, at = c2 - c1 + 1, c1
        made = Edit("rows" if rows else "columns", e.sheet, at=at, count=sign * count, span=span)
        return made
    return None


def _key(row: tuple[str, ...]) -> tuple[str, ...]:
    """A recorded item as compared: a formula cell's value and a group's number dropped."""
    kind, sheet, key, value = row
    if kind == "cell":
        fmt, t, v, *formula, extra = value.split("|")  # a formula: its attributes and its text
        if any(formula):
            v = ""  # a recalculation's
            formula[0] = re.sub(r",?si=\d+", "", formula[0])
        return kind, sheet, key, "|".join((fmt, t, v, *formula, extra))
    if kind == "series":
        return kind, sheet, key, re.sub(r"\[[^\]]*\]", "", value)  # caches: a recalculation's
    return row


def _keys(rows) -> set[tuple[str, ...]]:
    """The items as compared, the values of a legacy array's other cells dropped too (a
    recalculation's)."""
    arrays = [
        (sheet, _box(m[1]))
        for kind, sheet, _, value in rows
        if kind == "cell" and (m := re.search(r"\|t=array,ref=([A-Z0-9:]+)\|", value))
    ]
    out = set()
    for row in rows:
        kind, sheet, key, value = _key(row)
        if kind == "cell" and re.fullmatch(r"[A-Z]+\d+", key):
            r, c = _box(key)[:2]
            if any(s == sheet and b[0] <= r <= b[2] and b[1] <= c <= b[3] for s, b in arrays):
                fmt, t, _, *rest = value.split("|")
                value = "|".join((fmt, t, "", *rest))
        out.add((kind, sheet, key, value))
    return out


def _excel(platform: str, edit: str) -> set[tuple[str, ...]]:
    return _keys([r for r in ROWS[platform][edit] if r[0] != "result"])


def _ours(path: Path) -> set[tuple[str, ...]]:
    return _keys(items(path))


def _copy_sheet(base: Path, out: Path, sheet: str, new: str, order: list[str]) -> None:
    """``base`` with ``sheet`` copied as ``new``: the caller's glue, a plain zip (as
    ``tests/test_structure_copy.py``'s, with the copy's drawing and charts copied)."""
    made = structure.Edit.copy_sheet(sheet, new, order)
    sheets = _sheet_parts(base)
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    source = sheets[sheet]
    part = "xl/worksheets/sheet99.xml"
    rename = structure.Edit.rename_sheet(sheet, new)
    parts[part] = structure.edit_sheet(parts[source], made, sheet=new, edited=False)
    rels = source.replace("worksheets/", "worksheets/_rels/") + ".rels"
    text = parts[rels].decode()
    for target in re.findall(r'Target="../drawings/(drawing\d+\.xml)"', text):
        drawing = f"xl/drawings/{target}"
        parts["xl/drawings/drawing99.xml"] = parts[drawing]
        drels = parts[drawing.replace("drawings/", "drawings/_rels/") + ".rels"].decode()
        for chart in re.findall(r'Target="../charts/(chart\d+\.xml)"', drels):
            parts["xl/charts/chart99.xml"] = structure.edit_chart(
                parts[f"xl/charts/{chart}"], rename
            )
            drels = drels.replace(chart, "chart99.xml")
        parts["xl/drawings/_rels/drawing99.xml.rels"] = drels.encode()
        text = text.replace(target, "drawing99.xml")
    parts[part.replace("worksheets/", "worksheets/_rels/") + ".rels"] = text.encode()
    book_rels = (
        parts["xl/_rels/workbook.xml.rels"]
        .decode()
        .replace(
            "</Relationships>",
            '<Relationship Id="rIdCopy" Target="worksheets/sheet99.xml" Type="http://schemas.'
            'openxmlformats.org/officeDocument/2006/relationships/worksheet"/></Relationships>',
        )
    )
    parts["xl/_rels/workbook.xml.rels"] = book_rels.encode()
    parts["xl/workbook.xml"] = structure.edit_workbook(
        parts["xl/workbook.xml"], made, relationship="rIdCopy"
    )
    with zipfile.ZipFile(out, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)


# Items not reproduced, (edit, item): strict, each must still differ, on both platforms.
NOT_REPRODUCED: set[tuple[str, tuple[str, ...]]] = {
    # known deviation: A chart series that loses its references
    # Excel writes a categories reference to a deleted sheet as a multi-level reference
    ("del_sheet_u", ("series", "T", "1.1", "tx:strRef=#REF! cat:strRef=#REF! val:numRef=#REF!")),
    (
        "del_sheet_u",
        ("series", "T", "1.1", "tx:strRef=#REF! cat:multiLvlStrRef=#REF! val:numRef=#REF!"),
    ),
    # known deviation: A sheet's copy keeps its formulas' form
    # Not seen here: Excel's copy may write a run of formulas alike in R1C1 form, written one by
    # one on the sheet, as one shared formula; ours keeps the sheet's form.
    # Excel's own save of this base already shares such runs (the unedited save's B21:B26,
    # C30:H30, J21:K23), so the copy's form equals the sheet's.
}
MADE = [e for e in EDITS if e.id != "none" and e.op != "copy_sheet"]


def test_the_base_is_excels_unedited_save():
    for platform in PLATFORMS:
        assert _ours(BASES[platform]) == _excel(platform, "none")


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("edit", MADE, ids=lambda e: e.id)
def test_the_edits_are_excels(platform, edit, tmp_path):
    result = ROWS[platform][edit.id][0][3]
    made = to_edit(edit)
    assert made is not None
    base = BASES[platform]
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet_part = _sheet_parts(base)[edit.sheet]
    got = refusal(made, parts[sheet_part])
    if not result.startswith("saved"):
        assert got is not None
        assert got[0] == "range.merged", got
        return
    assert got is None, got
    out = tmp_path / "edited.xlsx"
    apply(base, out, made, platform=platform)
    ours, excel = _ours(out), _excel(platform, edit.id)
    listed = {k for e, k in NOT_REPRODUCED if e == edit.id}
    wrong = (ours ^ excel) - listed
    assert sorted(wrong) == []
    assert listed <= ours ^ excel, "a listed item now matches: remove it"


@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_sheets_copy_is_excels(platform, tmp_path):
    out = tmp_path / "copied.xlsx"
    _copy_sheet(BASES[platform], out, "S", "S (2)", ["S", "S (2)", "T", "U"])
    ours, excel = _ours(out), _excel(platform, "s_copy")
    listed = {k for e, k in NOT_REPRODUCED if e == "s_copy"}
    assert sorted((ours ^ excel) - listed) == []
    assert listed <= ours ^ excel, "a listed item now matches: remove it"


def test_a_shape_copied_to_another_sheet_takes_an_id_of_its_drawings_block():
    """Excel numbers each drawing's shapes in the block of 1024 its ``o:idmap`` declares."""
    source = (
        b'<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:'
        b'office:office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout '
        b'v:ext="edit"><o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shape '
        b'id="_x0000_s1025" type="#_x0000_t202"><x:ClientData ObjectType="Note"><x:Anchor>1, 15, '
        b"0, 2, 3, 15, 4, 1</x:Anchor><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData>"
        b"</v:shape></xml>"
    )
    there = source.replace(b'data="1"', b'data="3"').replace(b"_x0000_s1025", b"_x0000_s3073")
    made = structure.Edit.copy_range("S", (2, 2, 2, 2), (5, 5), to_sheet="T")
    new = structure.edit_note_shapes(there, made, source=source)
    assert re.findall(rb'id="_x0000_s(\d+)"', new) == [b"3073", b"3074"]


def test_a_sheets_copy_with_threads_is_refused_as_a_gap():
    threads = b'<ThreadedComments><threadedComment ref="A1" id="{1}"/></ThreadedComments>'
    made = structure.Edit.copy_sheet("S", "S (2)", ["S", "S (2)"])
    got = structure.refusal(made, b"<worksheet/>", threaded_comments=threads)
    assert got is not None
    assert got.code == "copy.threaded_comments"
    assert structure.refusal(made, b"<worksheet/>") is None
