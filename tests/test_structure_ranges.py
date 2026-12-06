"""A sheet's sparklines, ignored errors and protected ranges, and its notes' boxes and rows,
after structural edits (``xlrecalc._structure``) against Excel's copies on both platforms
(captures ``structure_ranges``, ``structure_notes``).

The probes' bases are edited part by part (``tests/test_structure.py``'s ``apply``) and read back
with the probes' recorders. A range is compared by its cells, not by the order Excel lists its
pieces in; a sparkline by its cell and its data, not by its group's place.
"""

from __future__ import annotations

import re
from collections import defaultdict
from pathlib import Path

import pytest
from capture import structure_notes_probe as notes_probe
from capture import structure_ranges_probe as ranges_probe

from tests.test_mover import to_edit
from tests.test_structure import apply
from xlrecalc._structure import _cells_of, edit_vml

pytest.importorskip("openpyxl")  # the probes build their bases with it

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = ("mac", "windows")


def _rows(name: str, platform: str) -> dict[str, list[tuple[str, ...]]]:
    path = CAPTURES / (f"{name}.tsv" if platform == "mac" else f"windows/{name}.tsv")
    out: dict[str, list[tuple[str, ...]]] = defaultdict(list)
    for line in path.read_text("utf-8").splitlines():
        if not line.startswith("#"):
            edit, *rest = line.split("\t")
            out[edit].append(tuple(rest))
    return out


def _ranges(rows) -> set[tuple[str, ...]]:
    out = set()
    for kind, sheet, key, value in rows:
        if kind == "sparkline":
            out.add((kind, sheet, key.split(":", 1)[1], value))
        elif kind in ("ignored_error", "protected_range"):
            out.add((kind, sheet, key, str(sorted(_cells_of(value)))))
    return out


@pytest.fixture(scope="module")
def ranges_base(tmp_path_factory) -> Path:
    path = tmp_path_factory.mktemp("structure_ranges") / "base.xlsx"
    ranges_probe.build(path)
    return path


@pytest.mark.parametrize(
    ("platform", "edit"),
    [(p, e) for p in PLATFORMS for e in ranges_probe.EDITS if e.id != "none"],
    ids=lambda x: getattr(x, "id", x),
)
def test_sheet_ranges_are_excels(platform, edit, ranges_base, tmp_path):
    rows = _rows("structure_ranges", platform)
    assert _ranges(ranges_probe.range_items(ranges_base)) == _ranges(rows["none"])
    out = tmp_path / "edited.xlsx"
    apply(ranges_base, out, to_edit(edit.op, edit.sheet, edit.target), platform=platform)
    assert _ranges(ranges_probe.range_items(out)) == _ranges(rows[edit.id])


@pytest.mark.parametrize(
    ("platform", "edit"),
    [(p, e) for p in PLATFORMS for e in notes_probe.EDITS if e.id != "none"],
    ids=lambda x: getattr(x, "id", x),
)
def test_note_boxes_and_rows_are_excels(platform, edit, tmp_path):
    rows = _rows("structure_notes", platform)
    made = to_edit(edit.op, edit.sheet, edit.target)
    # each note's box, as Excel laid it out, moved
    shapes = "".join(
        f'<v:shape id="s{k}"><x:ClientData ObjectType="Note"><x:Anchor>{v}</x:Anchor>'
        f"<x:Row>{key.split(',')[0]}</x:Row><x:Column>{key.split(',')[1]}</x:Column>"
        "</x:ClientData></v:shape>"
        for k, (kind, _, key, v) in enumerate(rows["none"])
        if kind == "note_anchor"
    )
    got = edit_vml(f"<xml>{shapes}</xml>".encode(), made).decode()
    ours = {
        (f"{r},{c}", a.strip())
        for a, r, c in re.findall(
            r"<x:Anchor>(.*?)</x:Anchor><x:Row>(\d+)</x:Row><x:Column>(\d+)</x:Column>", got
        )
    }
    assert ours == {(key, v) for kind, _, key, v in rows[edit.id] if kind == "note_anchor"}
    # the sheet's row records (its notes are Excel's, given as a comments part; its cells the
    # probe's)
    import zipfile

    from xlrecalc._structure import edit_sheet

    base = tmp_path / "base.xlsx"
    notes_probe.build(base)
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = "xl/worksheets/sheet1.xml"
    if platform == "windows":  # Windows saves the 8-point row as 8.1 (its unedited save)
        parts[sheet] = parts[sheet].replace(b'ht="8"', b'ht="8.1"')
    cells = [
        (int(key.split(",")[0]) + 1, int(key.split(",")[1]) + 1)
        for kind, _, key, _ in rows["none"]
        if kind == "note_anchor"
    ]
    comments = "".join(f'<comment ref="{_letter(c)}{r}"/>' for r, c in cells)
    notes = f"<comments><commentList>{comments}</commentList></comments>".encode()
    with zipfile.ZipFile(base, "w") as z:
        for part, data in parts.items():
            z.writestr(part, data)
    xml = parts[sheet]
    start = {r for r in notes_probe.note_items(base) if r[0] == "row"} ^ {
        r for r in rows["none"] if r[0] == "row"
    }
    assert not start
    parts[sheet] = edit_sheet(xml, made, sheet="S", edited=True, notes=notes)
    out = tmp_path / "edited.xlsx"
    with zipfile.ZipFile(out, "w") as z:
        for part, data in parts.items():
            z.writestr(part, data)
    excel = {r for r in rows[edit.id] if r[0] == "row"}
    assert {r for r in notes_probe.note_items(out) if r[0] == "row"} == excel


def _letter(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


@pytest.fixture(scope="module")
def extras_base(tmp_path_factory) -> Path:
    from capture import structure_extras_probe as extras_probe

    path = tmp_path_factory.mktemp("structure_extras") / "base.xlsx"
    extras_probe.build(path)
    return path


def _extras_edits():
    from capture import structure_extras_probe as extras_probe

    return [(p, e) for p in PLATFORMS for e in extras_probe.EDITS if e.id != "none"]


@pytest.mark.parametrize(("platform", "edit"), _extras_edits(), ids=lambda x: getattr(x, "id", x))
def test_watches_scenarios_and_published_ranges_are_excels(platform, edit, extras_base, tmp_path):
    from capture import structure_extras_probe as extras_probe

    rows = _rows("structure_extras", platform)
    assert set(extras_probe.extra_items(extras_base)) == {
        r for r in rows["none"] if r[0] != "result"
    }
    out = tmp_path / "edited.xlsx"
    apply(extras_base, out, to_edit(edit.op, edit.sheet, edit.target), platform=platform)
    assert set(extras_probe.extra_items(out)) == {r for r in rows[edit.id] if r[0] != "result"}


@pytest.mark.parametrize("platform", PLATFORMS)
def test_sort_states_are_excels(platform, tmp_path):
    """The base here is Excel's own save of its sort (the ``none`` edit's sort state, put into
    the probe's plain base), each edit then made on it."""
    import zipfile

    from capture import structure_sort_probe as sort_probe

    rows = _rows("structure_sort", platform)
    state = next(r for r in rows["none"] if r[0] == "sort_state")[3]
    cond = next(r for r in rows["none"] if r[0] == "sort_condition")[3]
    base = tmp_path / "base.xlsx"
    sort_probe.build(base)
    with zipfile.ZipFile(base) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = "xl/worksheets/sheet1.xml"
    sort = f'<sortState ref="{state}"><sortCondition ref="{cond}"/></sortState>'
    parts[sheet] = parts[sheet].replace(b"</sheetData>", b"</sheetData>" + sort.encode(), 1)
    with zipfile.ZipFile(base, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    for edit in sort_probe.EDITS[1:]:
        out = tmp_path / f"{edit.id}.xlsx"
        apply(base, out, to_edit(edit.op, edit.sheet, edit.target), platform=platform)
        want = {r for r in rows[edit.id] if r[0] != "result"}
        assert set(sort_probe.sort_items(out)) == want, edit.id


@pytest.mark.parametrize("platform", PLATFORMS)
def test_views_are_excels(platform, tmp_path):
    """A sheet's view and custom views: every item but the pane's scrolled top left cell."""
    from capture import structure_views_probe as views_probe

    rows = _rows("structure_views", platform)
    base = tmp_path / "base.xlsx"
    views_probe.build(base)

    def items(found):
        return {r for r in found if r[0] != "result" and r[2] != "pane"} | {
            (r[0], r[2], r[3].split(" split ")[1]) for r in found if r[2] == "pane"
        }

    assert items(views_probe.view_items(base)) == items(rows["none"])
    for edit in views_probe.EDITS[1:]:
        out = tmp_path / f"{edit.id}.xlsx"
        apply(base, out, to_edit(edit.op, edit.sheet, edit.target), platform=platform)
        assert items(views_probe.view_items(out)) == items(rows[edit.id]), edit.id


# Known deviation (QUIRKS.md): rows inserted below a row fitted to its text; Excel moves some
# boxes below them as if each new row had the fitted row's height. Strict: each must still differ.
NOTE_FIT_DEVIATIONS = {"3,2", "6,2", "9,4"}


def test_note_boxes_below_a_fitted_row_are_a_known_deviation():
    rows = _rows("note_fit", "windows")
    before = [(k, v) for kind, _, k, v in rows["none"] if kind == "note_anchor"]
    shapes = "".join(
        f'<v:shape id="s{n}"><x:ClientData ObjectType="Note"><x:Anchor>{v}</x:Anchor>'
        f"<x:Row>{k.split(',')[0]}</x:Row><x:Column>{k.split(',')[1]}</x:Column>"
        "</x:ClientData></v:shape>"
        for n, (k, v) in enumerate(before)
    )
    got = edit_vml(f"<xml>{shapes}</xml>".encode(), to_edit("insert_down", "Data", "2:3")).decode()
    ours = {
        f"{r},{c}": a.strip()
        for a, r, c in re.findall(
            r"<x:Anchor>(.*?)</x:Anchor><x:Row>(\d+)</x:Row><x:Column>(\d+)</x:Column>", got
        )
    }
    excel = {k: v for kind, _, k, v in rows["ins_rows"] if kind == "note_anchor"}
    assert ours.keys() == excel.keys()
    assert {k for k in ours if ours[k] != excel[k]} == NOTE_FIT_DEVIATIONS
