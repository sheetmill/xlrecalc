"""Binary workbooks (``.xlsb``) against the ``.xlsx`` Excel saved of the same workbook.

``tests/captures/binary_twins.tar.xz`` (cells, formulas, names, tables, arrays) and
``binary_pivots.tar.xz`` (pivot tables, slicers) hold 180 workbooks, each saved by Excel for Mac in
both formats in one session; ``windows_twins.tar.xz`` holds 179 of the same, saved by Excel for
Windows. They are xlio's captures of those names.
"""

from __future__ import annotations

import datetime as dt
import io
import struct
import tarfile
import zipfile
from collections.abc import Iterator
from pathlib import Path

import pytest
import xlio

import xlrecalc
from tests.watchdog import bounded
from xlrecalc import CellRef, LimitError, PackageError, ReadLimits

CAPTURES = Path(__file__).with_name("captures")
NOW = dt.datetime(2026, 12, 25, 12)
SUITES = {"binary_twins": 42, "binary_pivots": 138, "windows_twins": 179}


def _names(suite: str) -> list[str]:
    with tarfile.open(CAPTURES / f"{suite}.tar.xz") as archive:
        return sorted(Path(n).stem for n in archive.getnames() if n.endswith(".xlsb"))


CASES = [f"{suite}/{name}" for suite in SUITES for name in _names(suite)]


@pytest.fixture(scope="module")
def files(tmp_path_factory: pytest.TempPathFactory) -> Path:
    folder = tmp_path_factory.mktemp("binary")
    for suite in SUITES:
        with tarfile.open(CAPTURES / f"{suite}.tar.xz") as archive:
            members = [m for m in archive.getmembers() if m.isfile()]
            for member in members:
                member.name = f"{suite}/{Path(member.name).name}"
            archive.extractall(folder, members, filter="data")
    return folder


def _pair(files: Path, case: str, **options: object) -> tuple[xlrecalc.Workbook, ...]:
    platform = "windows" if case.startswith("windows") else "mac"
    return tuple(
        xlrecalc.load(files / f"{case}.{kind}", platform=platform, now=NOW, **options)  # type: ignore[arg-type]
        for kind in ("xlsx", "xlsb")
    )


def _cells(book: xlio.Workbook) -> Iterator[tuple[CellRef, xlio.Cell]]:
    for sheet in book.sheets:
        if sheet.kind == "worksheet":
            for cell in sheet.cells():
                yield CellRef(sheet.name, cell.row, cell.column), cell


def _said(value: object) -> str:
    """A result as text; a formula that asks for the file's name gives each its own."""
    return repr(value).replace(".xlsb", ".xlsx")


def test_every_pair_is_here() -> None:
    assert {suite: len(_names(suite)) for suite in SUITES} == SUITES


@pytest.mark.parametrize("mode", ["excel", "full", "off"])
@pytest.mark.parametrize("case", CASES)
def test_values_formulas_and_report_are_the_xlsx_files(files: Path, case: str, mode: str) -> None:
    one, other = _pair(files, case, recalc_on_load=mode)
    assert other.sheet_names == one.sheet_names
    with xlio.open(files / f"{case}.xlsx") as book:
        cells = [ref for ref, _ in _cells(book)]
    for _ in ("as loaded", "recalculated"):
        for ref in cells:
            assert _said(other.value(ref)) == _said(one.value(ref)), ref
            assert other.formula(ref) == one.formula(ref), ref
            assert other.status(ref) == one.status(ref), ref
        assert _said(other.report) == _said(one.report)
        one.recalculate(full=mode == "full")
        other.recalculate(full=mode == "full")


@pytest.mark.parametrize("case", CASES)
def test_the_opening_rule_decides_the_same(files: Path, case: str) -> None:
    decided = []
    for kind in ("xlsx", "xlsb"):
        path = files / f"{case}.{kind}"
        for saving in (False, True):
            check = xlrecalc.RecalcCheck(path, saving=saving)
            with xlio.open(path) as book:
                for _, cell in _cells(book):
                    if cell.formula is not None and check.result is None:
                        marked = cell.formula.attributes.get("ca") == "1"
                        cached = cell.value is not None
                        check.add(cell.formula.text, cached=cached, ca=marked)
            decided.append(check.finish())
    assert decided[:2] == decided[2:]


def _asked(files: Path, case: str) -> list[str]:
    """Formulas over what the workbook names: its names, its tables, its pivot tables."""
    out = []
    with xlio.open(files / f"{case}.xlsx") as book:
        for name in book.defined_names:
            if name.sheet is None and not name.hidden and not name.name.startswith("_xl"):
                out += [f"=COUNTA({name.name})", f"=SUM({name.name})"]
        for sheet in book.sheets:
            if sheet.kind != "worksheet":
                continue
            for table in sheet.tables:
                out += [f"=ROWS({table.name}[#All])", f"=COUNTA({table.name}[#Headers])"]
                out += [f"=COUNTA({table.name}[{c.name}])" for c in table.columns
                        if c.name.isalnum()]  # fmt: skip
            for pivot in sheet.pivot_tables:
                place = f"'{sheet.name}'!{pivot.location.ref.partition(':')[0]}"
                for data in pivot.data_fields:
                    asked = f'=GETPIVOTDATA("{data.name}",{place}'
                    out.append(asked + ")")
                    for field in pivot.row_fields[:1]:
                        if field >= 0:
                            held = pivot.cache.fields[field]
                            out += [f'{asked},"{held.name}","{item}")' for item in held.items[:4]
                                    if isinstance(item, str) and '"' not in item]  # fmt: skip
    return out


def _answers(files: Path, case: str, asked: list[str]) -> list[list[str]]:
    out = []
    for book in _pair(files, case):
        sheet = book.sheet_names[0]
        refs = [CellRef(sheet, 5000 + k, 200) for k in range(len(asked))]
        for ref, formula in zip(refs, asked, strict=True):
            book.set_formula(ref, formula)
        book.recalculate()
        out.append([_said((book.value(ref), book.status(ref))) for ref in refs])
    return out


def test_names_tables_and_pivot_tables_answer_the_same(files: Path) -> None:
    answered = dict.fromkeys(("COUNTA", "SUM", "ROWS", "GETPIVOTDATA"), 0)
    for case in CASES:
        asked = _asked(files, case)
        if not asked:
            continue
        one, other = _answers(files, case, asked)
        assert other == one, case
        for formula, answer in zip(asked, one, strict=True):
            answered[formula[1 : formula.index("(")]] += "ErrorValue" not in answer
    assert answered == ANSWERED


ANSWERED = {"COUNTA": 136, "SUM": 18, "ROWS": 18, "GETPIVOTDATA": 120}
"""How many of the formulas give a value, not an error, in both files."""


@pytest.mark.parametrize("suite", ["binary_twins", "windows_twins"])
def test_array_formulas_spill_the_same(files: Path, suite: str) -> None:
    one, other = _pair(files, f"{suite}/arrays", recalc_on_load="full")
    with xlio.open(files / suite / "arrays.xlsb") as book:
        anchors = [
            (ref, cell.formula.ref)
            for ref, cell in _cells(book)
            if cell.formula is not None and cell.formula.kind == "array"
        ]
    assert len(anchors) >= 15
    for ref, box in anchors:
        area = f"'{ref.sheet}'!{box}"
        assert other.values(area) == one.values(area), ref
        assert other.formula(ref) == one.formula(ref)


# Writing ------------------------------------------------------------------------------------------

REFUSED = r"a binary workbook \(\.xlsb\) is read, not written: load\(\) gives its values"


def test_what_writes_refuses_a_binary_workbook(files: Path, tmp_path: Path) -> None:
    path = tmp_path / "book.xlsb"
    path.write_bytes((files / "binary_twins" / "cells.xlsb").read_bytes())
    before = path.read_bytes()
    out = tmp_path / "out.xlsx"
    for target in (None, out):
        with pytest.raises(PackageError, match=REFUSED):
            xlrecalc.recalculate(path, target)
        for source in (path, io.BytesIO(before)):
            book = xlrecalc.load(source)
            with pytest.raises(PackageError, match=REFUSED):
                book.save(target or path)
    assert path.read_bytes() == before
    assert sorted(p.name for p in tmp_path.iterdir()) == ["book.xlsb"]


def test_it_is_refused_before_anything_is_computed(
    files: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    def ran(*_: object, **__: object) -> None:
        raise AssertionError("computed")

    monkeypatch.setattr("xlrecalc._engine.Engine.recalculate", ran)
    with pytest.raises(PackageError, match=REFUSED):
        xlrecalc.recalculate(files / "binary_twins" / "cells.xlsb")


@pytest.mark.parametrize("kind", ["xls", "ods"])
def test_a_format_not_known_is_read_and_not_written(
    files: Path, tmp_path: Path, monkeypatch: pytest.MonkeyPatch, kind: str
) -> None:
    path = tmp_path / "book"
    path.write_bytes((files / "binary_twins" / "cells.xlsx").read_bytes())
    opened = xlio.open

    def of_another_format(*args: object, **kwargs: object) -> xlio.Workbook:
        book = opened(*args, **kwargs)  # type: ignore[arg-type]
        book.format = kind  # type: ignore[assignment]
        return book

    monkeypatch.setattr(xlio, "open", of_another_format)
    book = xlrecalc.load(path)
    said = rf"a workbook \(\.{kind}\) is read, not written"
    with pytest.raises(PackageError, match=said):
        book.save(tmp_path / "out.xlsx")
    with pytest.raises(PackageError, match=said):
        xlrecalc.recalculate(path)


def test_the_file_decides_not_its_name(files: Path, tmp_path: Path) -> None:
    named = tmp_path / "named.xlsx"
    named.write_bytes((files / "binary_twins" / "cells.xlsb").read_bytes())
    with pytest.raises(PackageError, match=REFUSED):
        xlrecalc.recalculate(named)
    plain = tmp_path / "plain.xlsb"
    plain.write_bytes((files / "binary_twins" / "cells.xlsx").read_bytes())
    xlrecalc.recalculate(plain)
    xlrecalc.load(plain).save()


# Limits -------------------------------------------------------------------------------------------


def _record(kind: int, data: bytes = b"") -> bytes:
    head = bytes([kind]) if kind < 0x80 else bytes([kind & 0x7F | 0x80, kind >> 7])
    size, left = b"", len(data)
    while True:
        size += bytes([left & 0x7F | (0x80 if left > 0x7F else 0)])
        left >>= 7
        if not left:
            return head + size + data


def _text(value: str) -> bytes:
    return struct.pack("<I", len(value)) + value.encode("utf-16-le")


def _formula(tokens: bytes) -> bytes:
    return struct.pack("<I", len(tokens)) + tokens + struct.pack("<I", 0)


def _growing(source: Path, target: Path, cells: int) -> tuple[int, int]:
    """A workbook of formulas that add a name of 255 letters 200 times; its sheet's size and the
    size of the formulas' text: 5 bytes of the file become 256 characters."""
    none = struct.pack("<I", 0xFFFFFFFF)
    long = _record(39, struct.pack("<IBI", 0, 0, 0xFFFFFFFF) + _text("n" * 255)
                   + _formula(b"\x1e\1\0") + none)  # fmt: skip
    tokens = b"\x43\x01\0\0\0" * 200 + b"\x42\xc8\x04\0"
    held = b"".join(
        _record(0, struct.pack("<IIH", row, 0, 300) + bytes(3) + struct.pack("<I", 0))
        + b"".join(
            _record(9, struct.pack("<IIdH", column, 0, 0.0, 0) + _formula(tokens))
            for column in range(100)
        )
        for row in range(cells // 100)
    )
    sheet = _record(129) + _record(145) + held + _record(146) + _record(130)
    with zipfile.ZipFile(source) as old, zipfile.ZipFile(target, "w", zipfile.ZIP_DEFLATED) as new:
        for name in old.namelist():
            data = old.read(name)
            if name == "xl/worksheets/sheet1.bin":
                data = sheet
            elif name == "xl/workbook.bin":
                end = data.index(_record(144)) + len(_record(144))  # after the sheets
                data = data[:end] + long + data[end:]
            new.writestr(name, data)
    return len(sheet), 200 * 256 * cells


@bounded
def test_what_a_part_becomes_counts_against_the_limits(files: Path, tmp_path: Path) -> None:
    path = tmp_path / "growing.xlsb"
    stored, said = _growing(files / "binary_twins" / "cells.xlsb", path, 400)
    assert stored < 500_000 < 20_000_000 < said
    assert path.stat().st_size < 50_000
    book = xlrecalc.load(path, recalc_on_load="full")
    assert book.value(CellRef(book.sheet_names[0], 1, 1)) == 200.0
    for limits in (ReadLimits(max_part_bytes=1_000_000), ReadLimits(max_total_bytes=1_000_000)):
        with pytest.raises(LimitError):
            xlrecalc.load(path, limits=limits)


@bounded(limit=1 << 30)
def test_an_untrusted_file_stops_at_its_limit(files: Path, tmp_path: Path) -> None:
    path = tmp_path / "growing.xlsb"
    stored, said = _growing(files / "binary_twins" / "cells.xlsb", path, 5300)
    limit = ReadLimits.UNTRUSTED.max_part_bytes
    assert stored < limit / 30 < limit < said
    with pytest.raises(LimitError, match=str(limit)):
        xlrecalc.load(path, limits=ReadLimits.UNTRUSTED)
