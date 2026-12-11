"""Rules a structural edit must step over: formats without cells, validations without a formula.

    uv run python -m capture.structure_rules_probe run          # Excel for Mac: every edit
    uv run python -m capture.structure_rules_probe base OUT     # write the base workbook only
    uv run python -m capture.structure_rules_probe job JOB OUT  # Windows: write the job
    uv run python -m capture.structure_rules_probe read JOB_DIR RESULT  # Windows: the capture

When the items a pivot table's conditional format applies to are gone, Excel keeps the rule and
writes it without cells: ``<conditionalFormatting pivot="1">`` with no ``sqref``, and a data bar's
``x14:conditionalFormatting`` with no ``xm:sqref``. The template
(``tests/captures/structure_rules_template.xlsx``) is a workbook Excel for Windows saved in xlio's
capture ``pivot_conditions`` (its case ``one_shrunk``), stripped: its sheet ``Pivot`` holds such
rules among others. The base (``build``) adds to the sheet ``Next``, as Excel writes them,
validations that allow any value and only show a message, an element without content each, before
and after others with formulas, and conditional formats whose formulas read the cell beside their
own. Each edit (``EDITS``) is made on a fresh open and saved, by
``capture/structure_paste_probe.py``'s means; ``items`` records every rule and validation in the
file's order.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

from capture.pipeline import CAPTURES
from capture.structure_paste_probe import Edit, Probe, _attrs, _rels, _unescape
from capture.structure_paste_probe import main as _main

NAME = "structure_rules"
TEMPLATE = CAPTURES / "structure_rules_template.xlsx"


def _edit(
    name: str, op: str, sheet: str, source: str, to: str, question: str, to_sheet: str = ""
) -> Edit:
    return Edit(name, op, sheet, source, to_sheet or sheet, to, question)


EDITS: tuple[Edit, ...] = (
    _edit("none", "none", "Pivot", "-", "-", "the base as Excel saves it, unedited"),
    # the pivot table's sheet, whose rules some have no cells
    _edit("p_row", "insert_down", "Pivot", "1:1", "-", "a row inserted above the table"),
    _edit("p_row_gone", "delete_up", "Pivot", "1:1", "-", "a row deleted above it"),
    _edit("p_column", "insert_right", "Pivot", "A:A", "-", "a column inserted before it"),
    _edit("p_cells", "insert_down", "Pivot", "H2:H3", "-", "cells inserted beside it"),
    _edit("p_copy", "copy", "Pivot", "F6:F7", "H6", "cells with a rule copied"),
    _edit("p_cut", "cut", "Pivot", "F6:F7", "H6", "cells with a rule moved"),
    _edit("p_copy_to", "copy", "Pivot", "F6:F7", "H6", "copied to the other sheet", "Next"),
    _edit("p_other_gone", "delete_sheet", "Next2", "-", "-", "another sheet deleted"),
    # the sheet with the validations
    _edit("v_row", "insert_down", "Next", "2:2", "-", "a row inserted above them"),
    _edit("v_row_inside", "insert_down", "Next", "5:5", "-", "a row inserted at some"),
    _edit("v_row_gone", "delete_up", "Next", "5:5", "-", "the row of one without a formula"),
    _edit("v_column", "insert_right", "Next", "I:I", "-", "a column inserted before them"),
    _edit("v_column_gone", "delete_left", "Next", "I:I", "-", "the column of one deleted"),
    _edit("v_cells", "insert_down", "Next", "I4:I5", "-", "cells inserted above one"),
    _edit("v_copy_message", "copy", "Next", "I5", "I12", "one without a formula copied"),
    _edit("v_cut_message", "cut", "Next", "I5", "I12", "one without a formula moved"),
    _edit("v_copy_formula", "copy", "Next", "J6", "J12", "one with a formula copied"),
    _edit("v_cut_formula", "cut", "Next", "J6", "J12", "one with a formula moved"),
    _edit("v_cut_part", "cut", "Next", "K4", "N4", "a cell of one without a formula moved"),
    _edit("v_over", "copy", "Next", "J6", "K4", "one with a formula copied onto one without"),
    # rules that read other cells than their own, and ones whose ranges are not in order
    _edit("r_cut_rule", "cut", "Next", "P4", "P12", "a cell with a format that reads its left"),
    _edit("r_cut_read", "cut", "Next", "O4", "O12", "the cell such a format reads"),
    _edit("r_cut_both", "cut", "Next", "O3:P6", "O12", "the format's cells and those it reads"),
    _edit("r_copy_rule", "copy", "Next", "P4", "W4", "a cell with such a format copied"),
    _edit("r_cut_area", "cut", "Next", "R6", "R12", "the first range of a format, below the next"),
    _edit("v_cut_area", "cut", "Next", "T6", "T12", "the same of a validation"),
    _edit("v_cut_read", "cut", "Next", "A6", "A30", "the cell a validation reads"),
    _edit("v_cut_both", "cut", "Next", "A6:J6", "A30", "the validation's cell and those it reads"),
    _edit("r_row_area", "delete_up", "Next", "4:4", "-", "the row of the second ranges deleted"),
    _edit("v_copy_to", "copy", "Next", "I5:L6", "I5", "copied to the other sheet", "Next2"),
)

_MESSAGE = 'allowBlank="1" showInputMessage="1" showErrorMessage="1"'
_VALIDATIONS = (
    f'<dataValidation {_MESSAGE} promptTitle="Name" prompt="Any text" sqref="I5"/>',
    f'<dataValidation type="whole" {_MESSAGE} sqref="J6"><formula1>A6</formula1>'
    "<formula2>B6</formula2></dataValidation>",
    f'<dataValidation {_MESSAGE} prompt="As you like" sqref="K3:K6"/>',
    f'<dataValidation {_MESSAGE} prompt="Here too" sqref="L3 L7"/>',
    f'<dataValidation type="list" {_MESSAGE} sqref="M3:M6"><formula1>$A$3:$A$6</formula1>'
    "</dataValidation>",
    f'<dataValidation type="whole" {_MESSAGE} sqref="T6 U4"><formula1>A4</formula1>'
    "<formula2>B4</formula2></dataValidation>",
)
_FORMATS = "".join(
    f'<conditionalFormatting sqref="{cells}"><cfRule type="expression" dxfId="0" priority="{k}">'
    f"<formula>{formula}&gt;5</formula></cfRule></conditionalFormatting>"
    for k, (cells, formula) in enumerate((("P3:P6", "O3"), ("R6 S4", "Q4")), 1)
)
"""Formats that read the cell to their left; the second's ranges are not in order, as Excel writes
them when a range is added: its formula is measured from the top left of them all."""


def build(path: Path) -> None:
    """The template with the validations on ``Next``."""
    with zipfile.ZipFile(TEMPLATE) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    name = "xl/worksheets/sheet2.xml"
    xml = parts[name].decode("utf-8")
    block = (
        f'<dataValidations count="{len(_VALIDATIONS)}">{"".join(_VALIDATIONS)}</dataValidations>'
    )
    assert xml.count("<pageMargins") == 1
    parts[name] = xml.replace("<pageMargins", _FORMATS + block + "<pageMargins").encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


def items(path: Path) -> list[tuple[str, str, str, str]]:
    """Each sheet's conditional formats and validations, in the file's order."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    rels = _rels(parts, "xl/workbook.xml")
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<sheet\b([^>]*)/>", parts["xl/workbook.xml"].decode()):
        sheet = _attrs(m[1])
        xml = parts[rels[sheet["id"]]].decode("utf-8")
        for kind, pattern in (
            ("format", r"<conditionalFormatting\b([^>]*?)(?:/>|>(.*?)</conditionalFormatting>)"),
            ("validation", r"<dataValidation\b([^>]*?)(?:/>|>(.*?)</dataValidation>)"),
            ("x14", r"<x14:conditionalFormatting\b([^>]*?)>(.*?)</x14:conditionalFormatting>"),
        ):
            for k, rule in enumerate(re.finditer(pattern, xml, re.S), 1):
                attrs, body = _attrs(rule[1]), rule[2] or ""
                found = re.findall(r"<xm:sqref>([^<]*)</xm:sqref>", body)
                cells = attrs.get("sqref", found[0] if found else "none")
                own = [_unescape(t) for t in re.findall(r"<formula\d?>(.*?)</formula\d?>", body)]
                rules = re.findall(r"<(?:x14:)?cfRule\b([^>]*)>", body)
                types = ",".join(f"{_attrs(r)['type']}" for r in rules)
                text = attrs.get("prompt", "") or types
                said = "|".join((cells, attrs.get("type", "-"), text, *own))
                out.append((kind, sheet["name"], str(k), said))
    return out


RULES = Probe(
    NAME,
    EDITS,
    build,
    items,
    "capture/structure_rules_probe.py",
    f"probe {NAME}: structural edits on sheets with conditional formats without cells and "
    "validations without formulas",
    [
        "# columns: edit, kind, sheet, key, value; kind result: saved, or refused with Excel's",
        "#   error number and message; format, validation, x14: each rule in the file's order,",
        "#   its cells (none: none written)|its type|its message or its rules' types|formulas",
    ],
)


def main(argv: list[str] | None = None) -> None:
    """``capture/structure_paste_probe.py``'s actions on this probe."""
    _main(argv, RULES, __doc__)


if __name__ == "__main__":
    main()
