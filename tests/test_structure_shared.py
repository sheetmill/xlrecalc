"""Cells of filled formulas pasted over, copied, moved and deleted (capture ``structure_shared``).

A formula filled over a range is in the file once, in the range's first cell (``t="shared"``). Each
edit of the capture is made part by part on Excel's own save of the base and must give what Excel
saved; and random edits of sheets holding such formulas must leave every cell the formula it has
where each is written out.
"""

from __future__ import annotations

import dataclasses
import random
import re
import zipfile
from collections import Counter, defaultdict

import pytest
from capture.structure_shared_probe import EDITS

from tests import test_structure_paste as paste
from tests.test_structure import apply
from tests.test_structure_copy import _box
from xlrecalc import structure
from xlrecalc._structure import _CELLS, _F, _attr, _letters, _pos, _shared_groups, _unescape
from xlrecalc._structure import translate as _translate

CAPTURES = paste.CAPTURES
PLATFORMS = paste.PLATFORMS
ROWS = {
    "mac": paste._rows(CAPTURES / "structure_shared.tsv"),
    "windows": paste._rows(CAPTURES / "windows" / "structure_shared.tsv"),
}
BASES = {
    "mac": CAPTURES / "structure_shared_base.xlsx",
    "windows": CAPTURES / "windows" / "structure_shared_base.xlsx",
}


def test_the_base_is_excels_unedited_save():
    for platform in PLATFORMS:
        rows = [r for r in ROWS[platform]["none"] if r[0] != "result"]
        assert paste._ours(BASES[platform]) == paste._keys(rows)


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("edit", [e for e in EDITS if e.id != "none"], ids=lambda e: e.id)
def test_the_edits_are_excels(platform, edit, tmp_path):
    made = paste.to_edit(edit)
    assert made is not None
    if edit.op == "copy":  # a destination of several times the source
        (r1, c1, r2, c2), (a1, b1, a2, b2) = _box(edit.source), _box(edit.to)
        down, across = (a2 - a1 + 1) // (r2 - r1 + 1), (b2 - b1 + 1) // (c2 - c1 + 1)
        made = dataclasses.replace(made, repeat=(max(down, 1), max(across, 1)))
    out = tmp_path / "edited.xlsx"
    apply(BASES[platform], out, made, platform=platform)
    excel = paste._keys([r for r in ROWS[platform][edit.id] if r[0] != "result"])
    assert sorted(paste._ours(out) ^ excel) == []
    with zipfile.ZipFile(out) as z:  # no number is two groups'
        for name in z.namelist():
            if name.startswith("xl/worksheets/sheet"):
                firsts = re.findall(r'<f t="shared" ref="[^"]*" si="(\d+)"', z.read(name).decode())
                assert len(firsts) == len(set(firsts))


# Random edits: shared formulas against the same written out ----------------------------------

_NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'


def _sheet(cells: dict[tuple[int, int], str]) -> bytes:
    rows = defaultdict(list)
    for (r, c), body in sorted(cells.items()):
        rows[r].append(f'<c r="{_letters(c)}{r}">{body}</c>')
    data = "".join(f'<row r="{r}">{"".join(made)}</row>' for r, made in sorted(rows.items()))
    return f"<worksheet {_NS}><sheetData>{data}</sheetData></worksheet>".encode()


def _formulas(xml: bytes) -> dict[object, object]:
    """Each cell's formula, a shared one's read from its group's first cell as Excel reads it."""
    text, out, firsts = xml.decode(), {}, Counter()
    groups = _shared_groups(text)
    for m in _CELLS.finditer(text):
        at, f = _pos(_attr(m.group(1), "r") or ""), _F.search(m.group(3) or "")
        if f is None:
            continue
        if _attr(f.group(1), "t") != "shared":
            out[at] = _unescape(f.group(3) or "")
            continue
        group = groups[_attr(f.group(1), "si") or ""]
        firsts[_attr(f.group(1), "si")] += _attr(f.group(1), "ref") is not None
        (r, c), (top, left) = at, group.master
        out[at] = _translate(group.text, top - 1, left - 1, r - 1, c - 1) if group.text else "LOST"
    assert set(firsts.values()) <= {1}, firsts  # each group has its one first cell
    return out


def _filled(pick: random.Random) -> tuple[bytes, bytes]:
    """A sheet with one or two filled ranges: kept once each, and written out."""
    shared = {(r, c): f"<v>{r * c}</v>" for r in range(1, 15) for c in range(1, 9)}
    plain = dict(shared)
    for si in range(pick.choice([1, 1, 2])):
        top, left = pick.randint(1, 9), pick.randint(2, 5)
        height, width = pick.choice([(5, 1), (4, 2), (1, 2), (3, 1), (1, 3)])
        before, after = _letters(left - 1), _letters(left + 1)
        text = pick.choice(
            [f"A{top}*2", f"$A$1+{before}{top}", f"SUM(A{top}:B{top + 1})", f"{after}{top}+1",
             f"Other!B{top}*2"]
        )  # fmt: skip
        box = [(r, c) for r in range(top, top + height) for c in range(left, left + width)]
        if any("shared" in shared[at] for at in box):
            continue
        ref = f"{_letters(left)}{top}:{_letters(left + width - 1)}{top + height - 1}"
        for r, c in box:
            own = _translate(text, top - 1, left - 1, r - 1, c - 1)
            plain[(r, c)] = f"<f>{own}</f><v>1</v>"
            shared[(r, c)] = f'<f t="shared" si="{si}"/><v>1</v>'
        shared[box[0]] = f'<f t="shared" ref="{ref}" si="{si}">{text}</f><v>1</v>'
    return _sheet(shared), _sheet(plain)


def _random_edit(pick: random.Random) -> structure.Edit:
    made = structure.Edit
    r, c, down, across = (pick.randint(1, n) for n in (10, 6, 4, 3))
    box, to = (r, c, r + down - 1, c + across - 1), (pick.randint(1, 11), pick.randint(1, 8))
    where = {"to_sheet": pick.choice([None, None, "Other"])}
    span = pick.choice([None, (pick.randint(1, 3), pick.randint(3, 6))])
    kind = pick.choice(["copy", "move", "copy", "move", "rows", "columns", "sort", "sheet"])
    if kind == "copy":
        repeat = pick.choice([(1, 1), (1, 1), (2, 1), (1, 2)])
        return made.copy_range("Data", box, to, repeat=repeat, **where)
    if kind == "move":
        return made.move_range("Data", box, to, **where)
    if kind == "rows":
        return pick.choice([made.insert_rows, made.delete_rows])("Data", r, down, span)
    if kind == "columns":
        return pick.choice([made.insert_columns, made.delete_columns])("Data", c, across, span)
    if kind == "sort":
        order = list(range(down))
        pick.shuffle(order)
        return made.sort("Data", box, order)
    return pick.choice(
        [made.rename_sheet("Other", "New"), made.delete_sheet("Other", ["Data", "Other"])]
    )


def _agree(seeds: range) -> None:
    for seed in seeds:
        pick = random.Random(seed)
        data, other = _filled(pick), _filled(pick)
        edit = _random_edit(pick)
        kept, written = (
            {
                name: _formulas(
                    structure.edit_sheet(
                        xml, edit, sheet=name, edited=name == "Data",
                        source=data[k] if name == "Other" else None,
                    )
                )
                for name, xml in (("Data", data[k]), ("Other", other[k]))
            }
            for k in (0, 1)
        )  # fmt: skip
        assert kept == written, (seed, edit)


def test_random_edits_keep_every_formula():
    _agree(range(1500))


@pytest.mark.slow
def test_many_random_edits_keep_every_formula():
    _agree(range(1500, 60_000))


def test_text_written_over_a_first_cell_leaves_the_others_their_formula():
    from xlrecalc._structure import _Formula, _set_cells

    xml = _filled(random.Random(0))[0].decode()
    group = _shared_groups(xml)["0"]
    (r, c), *rest = sorted(group.members)
    before = _formulas(xml.encode())
    for text in ("a title", None, _Formula("1+1")):
        after = _formulas(_set_cells(xml, {f"{_letters(c)}{r}": text}).encode())
        assert {at: after[at] for at in rest} == {at: before[at] for at in rest}
        assert after.get((r, c)) == ("1+1" if isinstance(text, _Formula) else None)


def test_a_group_without_its_first_cell_is_left_as_it_is():
    """A file a program broke: there is no formula to read, and nothing is made up."""
    lone = '<f t="shared" si="0"/><v>4</v>'
    xml = _sheet({(1, 1): "<v>1</v>", (3, 2): lone, (4, 2): lone})
    for edit in (
        structure.Edit.copy_range("Data", (3, 2, 4, 2), (3, 5)),
        structure.Edit.move_range("Data", (3, 2, 3, 2), (8, 5)),
    ):
        new = structure.edit_sheet(xml, edit, sheet="Data", edited=True)
        assert b"<v>4</v>" in new
        assert b' ref="' not in new
