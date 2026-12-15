"""Dynamic arrays spilling over merged cells and tables, against Excel (``spill_blocks``).

Excel for Mac and Excel for Windows calculated the probe's workbook and saved it; every anchor's
value and spill range in their copies must be the engine's, on the probe's own workbook.
"""

from __future__ import annotations

import ast
from pathlib import Path

import pytest
from capture.spill_blocks_probe import CASES, build

import xlrecalc

pytest.importorskip("openpyxl")  # the probe builds its workbook with it

CAPTURES = Path(__file__).parent / "captures"


def _anchors(path: Path) -> dict[str, tuple[object, str]]:
    """Each anchor's value as Excel shows it (a blocked spill, ``#SPILL!``) and its range."""
    out = {}
    for line in path.read_text("utf-8").splitlines():
        parts = line.split("\t")
        if parts[0] != "cell" or parts[5] != "array":
            continue
        address, kind, value, *_, ref, _cm, vm = parts[1:]
        shown = "#SPILL!" if kind == "e" and vm else ast.literal_eval(value)
        out[address] = (float(shown) if kind == "n" else shown, ref)
    return out


@pytest.fixture(scope="module")
def book(tmp_path_factory: pytest.TempPathFactory) -> xlrecalc.Workbook:
    path = tmp_path_factory.mktemp("spill_blocks") / "base.xlsx"
    build(path)
    return xlrecalc.load(path)


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", CASES, ids=lambda c: c[0])
def test_a_spill_is_blocked_where_excels_is(platform: str, case: tuple[str, str, str], book):
    folder = CAPTURES if platform == "mac" else CAPTURES / "windows"
    value, ref = _anchors(folder / "spill_blocks.tsv")[case[0]]
    got = book.value(f"probe!{case[0]}")
    assert (got.text if isinstance(got, xlrecalc.ErrorValue) else got) == value
    last = ref.split(":")[-1]  # the spill's last cell holds a number where it spills
    assert ref == case[0] or isinstance(book.value(f"probe!{last}"), float)


def _with_merge(data: bytes, ref: str) -> bytes:
    """The package with a merged range added to its first sheet, as an editor writes one, and
    the calculation id of the Excel that saved ``overwrites``' base (191029), so that opening
    keeps the cached values rather than computing every formula of an older calculation."""
    import io
    import zipfile

    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as zin, zipfile.ZipFile(out, "w") as zout:
        for item in zin.infolist():
            part = zin.read(item)
            if item.filename == "xl/worksheets/sheet1.xml":
                text = part.decode()
                assert "<mergeCells" not in text
                merge = f'<mergeCells count="1"><mergeCell ref="{ref}"/></mergeCells>'
                part = text.replace("</sheetData>", "</sheetData>" + merge, 1).encode()
            elif item.filename == "xl/workbook.xml":
                text = part.decode()
                assert 'calcId="124519"' in text
                part = text.replace('calcId="124519"', 'calcId="191029"').encode()
            zout.writestr(item, part)
    return out.getvalue()


@pytest.mark.parametrize("recalc_on_load", ["off", "excel", "full"])
def test_a_merge_made_over_a_saved_spill_blocks_it_in_every_opening_mode(
    recalc_on_load: str, tmp_path: Path
) -> None:
    """A merge made inside a spill the file holds with its values blocks it once its anchor is
    computed again, as Excel shows after the merge (xlcraft's capture ``overwrites``, case
    ``spill_merge_inside``: the anchor ``#SPILL!``, and a formula reading it). The sheet's merges
    are read while the file is open, whatever the opening mode."""
    import io

    import openpyxl

    book = openpyxl.Workbook()
    sheet = book.active
    assert sheet is not None
    sheet.title = "Data"
    for row, value in enumerate([1, 2, 3], 2):
        sheet[f"D{row}"] = value
    sheet["N3"] = "=L2*3"
    book.save(tmp_path / "plain.xlsx")
    engine = xlrecalc.load(tmp_path / "plain.xlsx")
    engine.set_formula("Data!L2", "=D2:D4*10")
    engine.save(tmp_path / "spilled.xlsx", full_calc_on_load=False)  # as Excel saves
    merged = _with_merge((tmp_path / "spilled.xlsx").read_bytes(), "L3:L4")
    engine = xlrecalc.load(io.BytesIO(merged), recalc_on_load=recalc_on_load)  # type: ignore[arg-type]
    engine.mark_changed("Data!L3")
    engine.recalculate()
    spill = xlrecalc.ErrorValue.SPILL
    assert engine.values("Data!L2:L4") == [[spill], [None], [None]]
    assert engine.value("Data!N3") == spill


def _plain_with_merge(path: Path) -> None:
    """A workbook with no dynamic array, values in D2:D4 and a merge over L3:L4 (as openpyxl
    writes it, a full calculation on opening)."""
    import openpyxl

    book = openpyxl.Workbook()
    sheet = book.active
    assert sheet is not None
    sheet.title = "Data"
    for row, value in enumerate([1, 2, 3], 2):
        sheet[f"D{row}"] = value
    sheet.merge_cells("L3:L4")
    book.save(path)


@pytest.mark.parametrize("from_path", [True, False])
def test_a_spill_set_after_loading_is_blocked_by_a_merge_the_load_did_not_read(
    from_path: bool, tmp_path: Path
) -> None:
    """The sheet held no dynamic array, so loading read no merge there: the first spill on it
    reads them from the file the workbook keeps (a path or the bytes read), as spill_blocks
    shows Excel blocking it."""
    import io

    path = tmp_path / "merged.xlsx"
    _plain_with_merge(path)
    engine = xlrecalc.load(path if from_path else io.BytesIO(path.read_bytes()))
    engine.set_formula("Data!L2", "=D2:D4*10")
    assert engine.values("Data!L2:L4") == [[xlrecalc.ErrorValue.SPILL], [None], [None]]
    engine.set_formula("Data!B2", "=D2:D4*10")  # no merge in its way
    assert engine.values("Data!B2:B4") == [[10.0], [20.0], [30.0]]
    assert not engine.report.uncomputed


def test_a_spill_whose_merges_are_in_a_changed_file_is_reported(tmp_path: Path) -> None:
    """The file changed since loading: its merges may not be the loaded workbook's, so the
    spill is reported uncomputed, not judged against them."""
    import openpyxl

    path = tmp_path / "merged.xlsx"
    _plain_with_merge(path)
    engine = xlrecalc.load(path)
    other = openpyxl.Workbook()
    assert other.active is not None
    other.active["A1"] = "another workbook"
    other.save(path)
    engine.set_formula("Data!L2", "=D2:D4*10")
    assert engine.values("Data!L3:L4") == [[None], [None]]  # evaluated: nothing spilled
    where = xlrecalc.CellRef("Data", 2, 12)
    assert where in engine.report.uncomputed
    [label] = [k for k in engine.report.unsupported if "changed since loading" in k]
    assert engine.report.reasons[label] == "partial"


def test_a_loaders_spill_on_a_sheet_whose_merges_were_not_read_is_reported(
    tmp_path: Path,
) -> None:
    """A Loader's workbook keeps no file: once it is closed, a sheet's merges not read then are
    unknown, and a spill there is reported uncomputed."""
    import xlio

    path = tmp_path / "merged.xlsx"
    _plain_with_merge(path)
    with xlio.open(path) as book:
        loader = xlrecalc.Loader(book)
        for sheet in book.sheets:
            for _ in loader.cells(sheet):
                pass
        engine = loader.finish()
    engine.set_formula("Data!L2", "=D2:D4*10")
    assert engine.values("Data!L3:L4") == [[None], [None]]  # evaluated: nothing spilled
    assert xlrecalc.CellRef("Data", 2, 12) in engine.report.uncomputed
    assert any("a Loader's closed file" in k for k in engine.report.unsupported)
