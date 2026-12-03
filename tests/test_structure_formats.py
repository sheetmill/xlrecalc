"""Conditional formats and validation under structural edits against capture ``structure_formats``.

The probe's base (``capture/structure_formats_probe.py``), in Excel's own forms (a rule or list
naming another sheet kept as an x14 half, as Excel saved it), is edited by ``xlrecalc._structure``
for each edit and compared with Excel's copy: every range and formula. ``REGROUPED`` lists the rows
where Excel merges two rules that became alike, which is not done; the list is strict.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest
from capture.structure_formats_probe import EDITS, build
from capture.structure_probe import record

from tests.test_mover import to_edit
from tests.test_structure import _sheet_parts, apply

pytest.importorskip("openpyxl")  # the probe builds its base with it

CAPTURE = Path(__file__).with_name("captures") / "structure_formats.tsv"
KINDS = ("cf", "dv", "cf_x14", "dv_x14")


def _captured() -> dict[str, dict[tuple[str, str, str], str]]:
    out: dict[str, dict[tuple[str, str, str], str]] = {}
    for line in CAPTURE.read_text(encoding="utf-8").splitlines():
        if line.startswith("#"):
            continue
        edit, kind, where, key, value = line.split("\t")
        if kind in KINDS:
            out.setdefault(edit, {})[kind, where, key] = value
        elif kind == "result":
            out.setdefault(edit, {})
    return out


CAPTURED = _captured()

# (edit, kind, sheet, ranges) where Excel regroups a rule's cells: not reproduced yet
REGROUPED = {
    # deleting C splits the two-range rule (C5:C10 kept; B5:B10, its C5 gone, becomes B5>#REF!), and
    # Excel merges that half with the rule over F5:F10 that now reads alike: not merged here
    ("del_col_c", "cf", "S", "B5:B10"),
    ("del_col_c", "cf", "S", "F5:F10"),
    ("del_col_c", "cf", "S", "F5:F10 B5:B10"),
}


def _x14(xml: str, kind: str) -> str:
    """Plain rules or lists naming another sheet, moved into x14 halves (the parts read here)."""
    tag = "conditionalFormatting" if kind == "cf" else "dataValidation"
    halves = []

    def take(m: re.Match[str]) -> str:
        body = m.group(2)
        formulas = re.findall(r"<formula\d?>(.*?)</formula\d?>", body)
        if not any("!" in f for f in formulas):
            return m.group(0)
        sqref = re.search(r'sqref="([^"]*)"', m.group(1))[1]  # type: ignore[index]
        fs = "".join(f"<xm:f>{f}</xm:f>" for f in formulas)
        halves.append(f"<x14:{tag}>{fs}<xm:sqref>{sqref}</xm:sqref></x14:{tag}>")
        return ""

    xml = re.sub(rf"<{tag}\b([^>]*)>(.*?)</{tag}>", take, xml, flags=re.S)
    if not halves:
        return xml
    ext = '<ext xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' + "".join(halves)
    return xml.replace("</worksheet>", f"<extLst>{ext}</ext></extLst></worksheet>")


@pytest.fixture(scope="module")
def base(tmp_path_factory) -> Path:
    path = tmp_path_factory.mktemp("formats") / "base.xlsx"
    build(path)
    sheets = _sheet_parts(path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    for part in sheets.values():
        xml = parts[part].decode()
        xml = _x14(_x14(xml, "cf"), "dv")
        xml = re.sub(r'<dataValidations count="\d+"\s*>\s*</dataValidations>', "", xml)
        parts[part] = xml.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def _ours(path: Path) -> dict[tuple[str, str, str], str]:
    return {(k, w, key): v for k, w, key, v in record(path) if k in KINDS}


def test_the_base_is_excels(base):
    assert _ours(base) == CAPTURED["none"]


@pytest.mark.parametrize("edit", [e for e in EDITS if e.id != "none"], ids=lambda e: e.id)
def test_rules_move_as_excels(edit, base, tmp_path):
    out = tmp_path / "edited.xlsx"
    apply(base, out, to_edit(edit.op, edit.sheet, edit.target), platform="mac")
    ours, excel = _ours(out), CAPTURED[edit.id]
    differ = {(edit.id, *k) for k in ours.keys() | excel.keys() if ours.get(k) != excel.get(k)}
    listed = {r for r in REGROUPED if r[0] == edit.id}
    assert differ == listed
