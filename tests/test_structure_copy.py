"""Ranges copied and moved (``xlrecalc._structure``) against Excel's copies (``structure_copy``).

The base of ``capture/structure_probe.py`` is edited part by part (``tests/test_structure.py``'s
``apply``) and read back with the probes' own recorders. Every reference-bearing item and every
cell record of the sheets written must equal what Excel saved for the same copy or move, for every
item whose starting value is Excel's unedited save's; a formula cell's value and a text's place in
the shared strings are a recalculation's and a writer's, not compared.
"""

from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path

import pytest
from capture.structure_copy_probe import EDITS, cells
from capture.structure_probe import record

from tests.test_structure import _as_excel_writes, _keyed, apply
from xlrecalc._grammar._mover import Edit
from xlrecalc._structure import refusal

pytestmark = pytest.mark.filterwarnings(
    "ignore:structure.edit_chart is deprecated:DeprecationWarning"
)  # its results are still tested here

pytest.importorskip("openpyxl")  # the probe builds its base with it

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("mac", "windows")


@pytest.fixture(scope="module")
def bases(tmp_path_factory) -> dict[str, Path]:
    """The base as each platform's Excel saves it: on Windows its notes' boxes as Windows lays
    them out (its unedited save)."""
    import zipfile

    from capture.structure_probe import build

    out = {}
    for platform in PLATFORMS:
        path = tmp_path_factory.mktemp(f"structure_copy_{platform}") / "base.xlsx"
        build(path)
        _as_excel_writes(path)
        box = next(r[3] for r in ROWS[platform]["none"] if r[0] == "note_vml")
        with zipfile.ZipFile(path) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        for name in [n for n in parts if n.endswith(".vml")]:
            parts[name] = parts[name].replace(b"1, 6, 0, 2, 3, 8, 4, 1", box.encode())
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in parts.items():
                z.writestr(name, data)
        out[platform] = path
    return out


def _rows(path: Path) -> dict[str, list[tuple[str, ...]]]:
    out: dict[str, list[tuple[str, ...]]] = defaultdict(list)
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            edit, *rest = line.split("\t")
            out[edit].append(tuple(rest))
    return out


ROWS = {
    "mac": _rows(CAPTURES / "structure_copy.tsv"),
    "windows": _rows(CAPTURES / "windows" / "structure_copy.tsv"),
}


def _cell(text: str) -> tuple[int, int]:
    m = re.fullmatch(r"([A-Z]+)(\d+)", text)
    assert m
    col = 0
    for ch in m[1]:
        col = col * 26 + ord(ch) - 64
    return int(m[2]), col


def _box(text: str) -> tuple[int, int, int, int]:
    if re.fullmatch(r"\d+:\d+", text):
        a, b = map(int, text.split(":"))
        return a, 1, b, 16_384
    first, _, last = text.partition(":")
    return (*_cell(first), *_cell(last or first))


def to_edit(op: str, sheet: str, source: str, to_sheet: str, to: str) -> Edit:
    """The probe's edit as the mover's: a destination range a multiple of the block repeats it."""
    box, dest = _box(source), _box(to)
    h, w = box[2] - box[0] + 1, box[3] - box[1] + 1
    repeat = ((dest[2] - dest[0] + 1) // h, (dest[3] - dest[1] + 1) // w)
    kind = "copy" if op.startswith("copy") else "move"
    return Edit(kind, sheet, box=box, to_sheet=to_sheet, to=dest[:2], repeat=max(repeat, (1, 1)))


def _key(rows) -> dict[tuple[str, ...], str]:
    out = _keyed(rows)
    formulas = {(w, ref) for k, w, ref, _ in rows if k == "formula"}
    for kind, where, ref, value in rows:
        if kind != "cell":
            continue
        style, kind_of, _ = value.split("|", 2)
        if (where, ref) in formulas:
            value = "formula"
        elif kind_of in ("t=s", "t=inlineStr", "t=str"):
            value = f"{style}|t=s"
        out["cell", where, ref] = value
    return out


RANGES = [
    (platform, e)
    for platform in PLATFORMS
    for e in EDITS
    if e.op in ("copy", "cut")
    and ROWS[platform][e.id][0][3].split()[0] == "saved"
    and e.id != "m_array_part"
]

# Items not reproduced, (edit, key): strict, each must still differ, on both platforms.
NOT_REPRODUCED = {
    # a copied note's box: Excel lays out a new one, not the source's moved
    ("c_band", ("note_vml", "S", "39,4")),
    ("c_band", ("note_vml", "S", "41,1")),
    # a whole table copied makes a new table part; a paste beside a table grows it
    ("c_table", ("table", "S", "Tb_3")),
    ("c_over_table", ("table", "S", "Tb")),
    ("c_over_table", ("cell", "S", "L30")),  # the grown table's new header
    # a rule left naming another sheet is written as an x14 rule
    ("m_to_sheet", ("cf", "S", "C5:H10")),
    ("m_to_sheet", ("cf_x14", "S", "C5:H10")),
    # a moved dynamic array spills again on recalculation (its range and its cells' values)
    ("m_spill", ("formula", "dyn")),
    *(("m_spill", ("cell", "S", f"Z{r}")) for r in range(6, 11)),
}
# Copies and moves Excel makes whose new parts this module does not write: refused with a code
GAPS = {
    "c_table": "copy.table",
    "c_over_table": "copy.table_growth",
    "m_to_sheet": "copy.conditional_format",
}
# Items of another sheet's notes part, which the test's glue does not create
GLUE = {("m_to_sheet", ("note", "U", "C7")), ("m_to_sheet", ("note_vml", "U", "6,2"))}


def _starting(base: Path, platform: str) -> set[tuple[str, ...]]:
    ours = _key(record(base) + cells(base, {"S", "T", "U"}))
    excel = _key(ROWS[platform]["none"])
    return {k for k in ours.keys() | excel.keys() if ours.get(k) != excel.get(k)}


@pytest.mark.parametrize(("platform", "edit"), RANGES, ids=lambda x: getattr(x, "id", x))
def test_copies_and_moves_are_excels(platform, edit, bases, tmp_path):
    made = to_edit(edit.op, edit.sheet, edit.source, edit.to_sheet, edit.to)
    out = tmp_path / "edited.xlsx"
    base = bases[platform]
    apply(base, out, made, platform=platform)
    skip = _starting(base, platform)
    dr, dc = made.offset
    for k in list(skip):  # a cell the base starts otherwise is copied or moved otherwise too
        if k[0] == "cell":
            r, c = _cell(k[2])
            skip.add(("cell", made.to_sheet, f"{_letters(c + dc)}{r + dr}"))
    ours = _key(record(out) + cells(out, {edit.sheet, edit.to_sheet}))
    excel = _key([r for r in ROWS[platform][edit.id] if r[0] != "result"])
    wrong = sorted(
        (k, ours.get(k), excel.get(k))
        for k in ours.keys() | excel.keys()
        if k not in skip and ours.get(k) != excel.get(k)
    )
    listed = {k for e, k in NOT_REPRODUCED | GLUE if e == edit.id}
    assert [w for w in wrong if w[0] not in listed] == []
    assert {w[0] for w in wrong} >= listed, "a listed item now matches: remove it"


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


@pytest.mark.parametrize(
    ("platform", "edit"),
    [(p, e) for p in PLATFORMS for e in EDITS if e.op in ("copy", "cut")],
    ids=lambda x: getattr(x, "id", x),
)
def test_refusals_are_excels(platform, edit, bases):
    import zipfile

    from tests.test_structure import _sheet_parts

    made = to_edit(edit.op, edit.sheet, edit.source, edit.to_sheet, edit.to)
    from capture.structure_probe import _rels

    base = bases[platform]
    parts = _sheet_parts(base)
    with zipfile.ZipFile(base) as z:
        every = {n: z.read(n) for n in z.namelist()}
    related = _rels(every, parts[edit.sheet]).values()
    tables = [every[r] for r in related if "/tables/" in r]
    drawing = next((every[r] for r in related if re.search(r"/drawing\d+\.xml$", r)), None)
    other = parts[edit.to_sheet] != parts[edit.sheet]
    got = refusal(
        made,
        every[parts[edit.sheet]],
        tables,
        destination=every[parts[edit.to_sheet]] if other else None,
        drawing=drawing,
    )
    if edit.id in GAPS:  # Excel makes it; its new parts are the caller's
        assert got is not None
        assert got[0] == GAPS[edit.id]
        return
    rows = ROWS[platform]
    result = rows[edit.id][0][3].split()[0]
    unchanged = {r for r in rows[edit.id] if r[0] != "result"} == {
        r for r in rows["none"] if r[0] != "result"
    }
    excel_makes_it = result == "saved" and not unchanged
    assert (got is None) == excel_makes_it, got


@pytest.mark.parametrize(
    ("platform", "edit"),
    [(p, e) for p in PLATFORMS for e in EDITS if e.op.endswith("_keys")],
    ids=lambda x: getattr(x, "id", x),
)
def test_the_keyboard_and_the_object_model_agree(platform, edit):
    twin = next(
        e.id
        for e in EDITS
        if e.op == edit.op.removesuffix("_keys") and e.source == edit.source and e.to == edit.to
    )
    assert set(ROWS[platform][edit.id]) == set(ROWS[platform][twin])


SHEET_COPIES = [e for e in EDITS if e.op == "copy_sheet"]


def _copy_sheet(base: Path, out: Path, edit, rows) -> tuple[str, list[str]]:
    """``base`` with a sheet copied as Excel names and places it: the caller's glue, a plain zip.

    The copy's part is the sheet's own, renamed, with its relationships; the workbook part is
    edited.
    """
    import zipfile

    from tests.test_structure import _sheet_parts
    from xlrecalc import structure

    order = _orders(rows[edit.id][0][3])
    new = next(s for s in order if s not in ("S", "T", "U", "W", "E"))
    made = structure.Edit.copy_sheet(edit.sheet, new, order)
    sheets = _sheet_parts(base)
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    source = sheets[edit.sheet]
    part = "xl/worksheets/sheet99.xml"
    parts[part] = structure.edit_sheet(parts[source], made, sheet=new, edited=False)
    rels = source.replace("worksheets/", "worksheets/_rels/") + ".rels"
    if rels in parts:
        parts[part.replace("worksheets/", "worksheets/_rels/") + ".rels"] = parts[rels]
    book_rels = parts["xl/_rels/workbook.xml.rels"].decode()
    book_rels = book_rels.replace(
        "</Relationships>",
        '<Relationship Id="rIdCopy" Target="worksheets/sheet99.xml" Type="http://schemas.'
        'openxmlformats.org/officeDocument/2006/relationships/worksheet"/></Relationships>',
    )
    parts["xl/_rels/workbook.xml.rels"] = book_rels.encode()
    parts["xl/workbook.xml"] = structure.edit_workbook(
        parts["xl/workbook.xml"], made, relationship="rIdCopy"
    )
    with zipfile.ZipFile(out, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return new, order


def _orders(result: str) -> list[str]:
    """The sheets' order a result row gives (``saved`` then the names, one space apart)."""
    names = result.split(" ")[1:]
    out: list[str] = []
    for word in names:  # a copy's name holds a space: "S (2)"
        if word.startswith("(") and out:
            out[-1] += " " + word
        else:
            out.append(word)
    return out


@pytest.mark.parametrize(
    ("platform", "edit"),
    [(p, e) for p in PLATFORMS for e in SHEET_COPIES],
    ids=lambda x: getattr(x, "id", x),
)
def test_sheet_copies_are_excels(platform, edit, bases, tmp_path):
    out = tmp_path / "copied.xlsx"
    base = bases[platform]
    new, _ = _copy_sheet(base, out, edit, ROWS[platform])
    ours = record(out)
    excel = [r for r in ROWS[platform][edit.id] if r[0] != "result"]
    start = {r for r in record(base) if r[0] == "name"} ^ {
        r for r in ROWS[platform]["none"] if r[0] == "name"
    }

    def kept(rows, kinds):
        return {r for r in rows if r[0] in kinds and r not in start}

    assert kept(ours, ("name", "sheets")) == kept(excel, ("name", "sheets"))
    # the copy's formulas are the sheet's as they were
    assert {(r[2], r[3]) for r in ours if r[:2] == ("formula", new)} == {
        (r[2], r[3]) for r in excel if r[:2] == ("formula", new)
    }


@pytest.mark.parametrize("platform", PLATFORMS)
def test_a_copied_sheets_charts_read_the_copy(platform, bases):
    import zipfile

    from xlrecalc import structure

    rename = structure.Edit.rename_sheet("S", "S (2)")
    with zipfile.ZipFile(bases[platform]) as z:
        charts = [
            z.read(n) for n in sorted(z.namelist()) if re.fullmatch(r"xl/charts/chart\d+\.xml", n)
        ]
    got = set()
    for xml in charts:
        text = structure.edit_chart(xml, rename).decode()
        got |= set(re.findall(r"<(?:\w+:)?f>(.*?)</(?:\w+:)?f>", text))
    excel = {r[3] for r in ROWS[platform]["s_after"] if r[:2] == ("series", "S (2)")}
    assert excel
    assert excel <= got


def test_the_parts_not_written_here_are_refused_with_a_code():
    from xlrecalc import structure

    sheet = (
        b'<worksheet xmlns:r="r"><sheetData/><hyperlinks>'
        b'<hyperlink ref="B2" r:id="rId1"/></hyperlinks></worksheet>'
    )
    threads = b'<ThreadedComments><threadedComment ref="B3" id="{1}"/></ThreadedComments>'
    copy = structure.Edit.copy_range("S", (2, 2, 3, 3), (10, 2))
    away = structure.Edit.move_range("S", (2, 2, 3, 3), (10, 2), to_sheet="T")
    got = structure.refusal(copy, sheet, threaded_comments=threads)
    assert got is not None
    assert got.code == "copy.threaded_comments"
    got = structure.refusal(away, sheet, destination=b"<worksheet><sheetData/></worksheet>")
    assert got is not None
    assert got.code == "copy.hyperlink"
    table = b'<table name="T1" displayName="T1" ref="A1:B3"><tableColumns/></table>'
    sheet_copy = structure.Edit.copy_sheet("S", "S (2)", ["S", "S (2)"])
    got = structure.refusal(sheet_copy, sheet, [table])
    assert got is not None
    assert got.code == "copy.table"
