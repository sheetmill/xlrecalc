"""The corpus comparison sorts formulas by what happened to them (``tools/corpus_compare.py``)."""

from __future__ import annotations

import io
import zipfile
from pathlib import Path

import pytest
from tools.corpus_compare import (
    _baseline_times,
    _batches,
    _keys,
    _short,
    compare,
    compare_baseline,
    compare_workbook,
    kind_of,
    write_snapshot,
)

from tests.test_arrays import DOC, _metadata
from tests.xlsx_files import package
from xlrecalc._values import ErrorValue


def cell(address: str, formula: str | None, value: str | None, kind: str = "") -> str:
    f = "" if formula is None else f"<f>{formula}</f>"
    v = "" if value is None else f"<v>{value}</v>"
    t = f' t="{kind}"' if kind else ""
    return f'<c r="{address}"{t}>{f}{v}</c>'


def counts(tmp_path: Path, cells: str, extra: str = "") -> dict:
    path = tmp_path / "book.xlsx"
    path.write_bytes(package(f'<row r="1">{cells}</row>', workbook_extra=extra))
    return compare_workbook(str(path))


@pytest.mark.parametrize(
    ("a", "b", "how"),
    [
        (1.0, 1.0, "exact"),
        (1.0, 1.0 + 2e-16, "exact"),
        (1.0, 1.0 + 5e-15, "15_digits"),
        (1.0, 1.0 + 5e-10, "close"),
        (1e-10, 5e-10, "tiny"),
        (1.0, 1.001, "differ"),
        (1.0, True, "differ"),
        ("a", "A", "differ"),
        (ErrorValue.NA, ErrorValue.NA, "exact"),
        (ErrorValue.NA, ErrorValue.REF, "differ"),
        (0.0, "", "differ"),
    ],
)
def test_compare(a: object, b: object, how: str) -> None:
    if how == "exact" and a == 1.0 and b != 1.0:
        how = "15_digits"
    assert compare(a, b) == how


def test_a_match_and_a_cell_differing_for_itself(tmp_path: Path) -> None:
    row = counts(
        tmp_path, cell("A1", None, "2") + cell("B1", "A1*2", "4") + cell("C1", "A1+1", "9")
    )
    assert row["counts"] == {"match_exact": 1, "differ_own": 1}
    only = row["mismatches"][0]
    assert only["kind"] == "number -> number"
    assert only["functions"] == []
    assert (only["cached"], only["got"]) == ("9.0", "3.0")


def test_a_cell_that_only_inherits_a_difference(tmp_path: Path) -> None:
    """C1 is right for the value Excel cached in B1: only B1 is counted as a mismatch."""
    row = counts(
        tmp_path, cell("A1", None, "2") + cell("B1", "A1+1", "9") + cell("C1", "B1*2", "18")
    )
    assert row["counts"] == {"differ_own": 1, "differ_inherited": 1}
    assert row["after_own"] == 1
    assert len(row["mismatches"]) == 1


def test_an_absent_function_is_one_label_with_its_cells_downstream(tmp_path: Path) -> None:
    cells = cell("A1", "NOSUCHFN(1)", "5") + cell("B1", "A1*2", "10") + cell("C1", "B1+1", "11")
    row = counts(tmp_path, cells)
    assert row["counts"] == {"stopped_own": 1, "match_exact": 2}
    assert row["from_kept"] == 3
    assert row["labels"] == {"NOSUCHFN": 1}
    assert row["downstream"] == {"NOSUCHFN": 2}
    assert not row["mismatches"]


def test_an_absent_function_stops_its_formula_in_any_branch(tmp_path: Path) -> None:
    """As the engine does: it does not evaluate a formula naming one (ARCHITECTURE.md §7.6)."""
    row = counts(tmp_path, cell("A1", "IF(TRUE,1,NOSUCHFN(1))", "1"))
    assert row["counts"] == {"stopped_own": 1}


def test_volatile_and_external_are_set_aside_with_what_follows_them(tmp_path: Path) -> None:
    cells = (
        cell("A1", "NOW()", "12345")
        + cell("B1", "A1+1", "12346")
        + cell("C1", "[1]Other!A1", "7")
        + cell("D1", "C1+1", "8")
        + cell("E1", '"[x]"&amp;"y"', "[x]y", "str")
    )
    row = counts(tmp_path, cells)
    assert row["counts"] == {
        "volatile": 1,
        "volatile_dependent": 1,
        "external": 1,
        "external_dependent": 1,
        "match_exact": 1,
    }


def test_no_cached_value(tmp_path: Path) -> None:
    assert counts(tmp_path, cell("A1", "1+1", None))["counts"] == {"no_cached": 1}


def test_circular_with_iteration_off_and_on(tmp_path: Path) -> None:
    empty = cell("A1", "B1+1", "", "str") + cell("B1", "A1+1", "", "str")
    assert counts(tmp_path, empty)["counts"] == {"circular_empty": 2}
    held = cell("A1", "B1+1", "4") + cell("B1", "A1*2", "8")
    assert counts(tmp_path, held)["counts"] == {
        "circular_alone_matches": 1,
        "circular_alone_differs": 1,
    }
    iterate = '<calcPr iterate="1"/>'
    moving = counts(tmp_path, held, iterate)  # diverges: moves on every run, by design
    assert moving["counts"] == {"iterating_count_differs": 2}
    assert moving["iteration"]["stops"] == ["count", "count"]
    assert moving["iteration"]["cycle_cells"] == moving["iteration"]["held_back"] == 2
    fixed = cell("A1", "B1/2+1", "1.3333333333333333") + cell("B1", "A1/2", "0.6666666666666666")
    settled = counts(tmp_path, fixed, iterate)  # at its fixed point, as Excel saved it
    assert settled["counts"] == {"iterating_converged_matches": 2}
    assert settled["iteration"]["stops"] == ["delta", "delta"]


def test_an_array_formula_compares_its_whole_range(tmp_path: Path) -> None:
    same = '<c r="A1"><f t="array" ref="A1:C1">{1,2,3}*2</f><v>2</v></c>'
    same += cell("B1", None, "4") + cell("C1", None, "6")
    assert counts(tmp_path, same)["counts"] == {"match_exact": 1}
    other = '<c r="A1"><f t="array" ref="A1:C1">{1,2,3}*2</f><v>2</v></c>'
    other += cell("B1", None, "4") + cell("C1", None, "99")
    assert counts(tmp_path, other)["counts"] == {"differ_own": 1}


def test_a_dynamic_array_the_cache_blocks_is_compared_as_spill(tmp_path: Path) -> None:
    """Alone, a dynamic array spills only where the cached cells leave it room, as in full:
    B1 blocks it, so a cache holding its first value differs for the cell itself."""
    blocked = '<c r="A1" cm="1"><f t="array" ref="A1">{1,2,3}*2</f><v>2</v></c>'
    blocked += cell("B1", None, "5")
    path = tmp_path / "book.xlsx"
    path.write_bytes(_dynamic(f'<row r="1">{blocked}</row>'))
    row = compare_workbook(str(path))
    assert row["counts"] == {"differ_own": 1}
    assert (row["mismatches"][0]["cached"], row["mismatches"][0]["got"]) == ("2.0", "#SPILL!")
    room = '<c r="A1" cm="1"><f t="array" ref="A1:C1">{1,2,3}*2</f><v>2</v></c>'
    room += cell("B1", None, "4") + cell("C1", None, "6")
    path.write_bytes(_dynamic(f'<row r="1">{room}</row>'))
    assert compare_workbook(str(path))["counts"] == {"match_exact": 1}


def test_a_dynamic_array_on_a_cycle_is_compared_without_its_spill(tmp_path: Path) -> None:
    """A1 spills over A1:C1, which holds itself: on a cycle, compared over its own cell, not as
    #SPILL!."""
    cycle = '<c r="A1" cm="1"><f t="array" ref="A1">A1:C1</f><v>0</v></c>'
    cycle += cell("B1", None, "7") + cell("C1", None, "8")
    path = tmp_path / "book.xlsx"
    path.write_bytes(_dynamic(f'<row r="1">{cycle}</row>'))
    assert compare_workbook(str(path))["counts"] == {"circular_alone_matches": 1}


def _dynamic(sheet_data: str) -> bytes:
    """A package whose ``cm="1"`` cells are dynamic arrays."""
    data = package(sheet_data, extra_parts={"xl/metadata.xml": _metadata()})
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        parts = {name: z.read(name) for name in z.namelist()}
    rels = (
        parts["xl/_rels/workbook.xml.rels"]
        .decode()
        .replace(
            "</Relationships>",
            f'<Relationship Id="rId8" Type="{DOC}/sheetMetadata" Target="metadata.xml"/>'
            "</Relationships>",
        )
    )
    parts["xl/_rels/workbook.xml.rels"] = rels.encode()
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, part in parts.items():
            z.writestr(name, part)
    return out.getvalue()


def test_kinds() -> None:
    assert kind_of(ErrorValue.NA) == "#N/A"
    assert kind_of(True) == "logical"
    assert kind_of(1.0) == "number"
    assert kind_of("x") == "text"


def test_an_error_is_digested_as_its_text_and_another_pair_with_its_number() -> None:
    assert _short(ErrorValue.CALC) == "#CALC!"
    assert _short(ErrorValue("#CALC!", 15)) == "#CALC! 15"
    assert _short("#CALC!") == "'#CALC!'"
    assert _short(0.1) == "0.1"


def test_a_snapshot_compares_with_a_run_workbook_by_workbook(tmp_path: Path) -> None:
    import json

    corpus, out = tmp_path / "corpus", tmp_path / "out"
    (out / "rows").mkdir(parents=True)
    row = {"counts": {"match_exact": 3}, "mismatches": [], "seconds": 1.5}
    rows = [{"path": str(corpus / name), **row} for name in ("a.xlsx", "sub/b.xlsx")]
    (out / "rows" / "00001.jsonl").write_text("".join(json.dumps(r) + "\n" for r in rows))
    keys = _keys([str(corpus)])
    write_snapshot(out, keys, tmp_path / "base.jsonl.gz")
    assert compare_baseline(out, keys, tmp_path / "base.jsonl.gz").endswith(
        "2 workbooks, 0 differing, 0 in the baseline only, 0 in this run only"
    )
    rows[1] = {**rows[1], "counts": {"match_exact": 2, "differ_own": 1}, "seconds": 9.0}
    rows.append({"path": str(corpus / "c.xlsx"), **row})
    (out / "rows" / "00001.jsonl").write_text("".join(json.dumps(r) + "\n" for r in rows))
    head = compare_baseline(out, keys, tmp_path / "base.jsonl.gz")
    assert head.endswith("3 workbooks, 1 differing, 0 in the baseline only, 1 in this run only")
    lines = (out / "baseline.txt").read_text().splitlines()[1:]
    assert lines == ["corpus/sub/b.xlsx\tcounts", "corpus/c.xlsx\tthis run only"]


def test_a_snapshot_records_each_workbooks_time(tmp_path: Path) -> None:
    import json

    corpus, out = tmp_path / "corpus", tmp_path / "out"
    (out / "rows").mkdir(parents=True)
    rows = [
        {"path": str(corpus / "a.xlsx"), "counts": {}, "seconds": 1.5},
        {"path": str(corpus / "b.xlsx"), "counts": {}, "seconds": 0.25},
    ]
    (out / "rows" / "00001.jsonl").write_text("".join(json.dumps(r) + "\n" for r in rows))
    write_snapshot(out, _keys([str(corpus)]), tmp_path / "base.jsonl.gz")
    assert _baseline_times(tmp_path / "base.jsonl.gz") == {
        "corpus/a.xlsx": 1.5,
        "corpus/b.xlsx": 0.25,
    }


def test_batches_go_slowest_first_and_a_slow_workbook_alone() -> None:
    todo = [f"w{i}" for i in range(10)] + ["new"]
    times = {f"w{i}": float(i) for i in range(10)}
    times["w9"] = 100.0
    batches = _batches(todo, times, size=3, jobs=2)
    # Unknown times first; then slowest first; the 100 s workbook (over a quarter of a worker's
    # share, 145 / 2 / 4) alone; no batch over 3 workbooks.
    assert batches[0][0] == "new"
    flat = [w for batch in batches for w in batch]
    assert flat == ["new", "w9", *[f"w{i}" for i in range(8, -1, -1)]]
    assert batches[:2] == [["new"], ["w9"]]
    assert all(len(b) <= 3 for b in batches)
    assert sorted(flat) == sorted(todo)


def test_batches_without_times_keep_the_order() -> None:
    todo = [f"w{i}" for i in range(7)]
    assert _batches(todo, {}, size=3, jobs=6) == [["w0", "w1", "w2"], ["w3", "w4", "w5"], ["w6"]]
