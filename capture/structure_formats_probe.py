"""Conditional formats and validation under structural edits: capture ``structure_formats``.

    uv run python -m capture.structure_formats_probe run         # Excel for Mac: every edit
    uv run python -m capture.structure_formats_probe base OUT    # write the base workbook only

Non-interactive. The forms capture ``structure_edits`` leaves out, on sheet ``S`` (numbers in
B5:H10) and ``T``: a rule over two ranges (B5:B10 D5:D10, ``B5>C5``), a rule naming another sheet
on the edited sheet (E5:E10, ``E5>T!$A$1``, which Excel keeps in an x14 half), a custom validation
(F5:F10, ``F5>0``), a rule with a mixed reference (G5:G10, ``G5>$C5``), a list naming another sheet
(H5:H10, ``T!$A$1:$A$3``), and on ``T`` a rule reading ``S`` relatively (T!A1:A3, ``S!B5>0``). Each
edit is made by ``structure_edit.applescript`` on a fresh open of the base and the copy recorded
by ``capture/structure_probe.py``'s ``record``. Writes ``tests/captures/structure_formats.tsv``.
"""

from __future__ import annotations

import datetime as dt
from pathlib import Path

from capture import _cli
from capture.structure_probe import Edit, _cell_text, record

NAME = "structure_formats"
EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "the base as Excel saves it, unedited"),
    Edit("ins_row_first", "insert_down", "S", "5:5", "a row inserted at the ranges' first row"),
    Edit("ins_row_inside", "insert_down", "S", "7:7", "a row inserted inside the ranges"),
    Edit("ins_row_past", "insert_down", "S", "11:11", "a row inserted just past the ranges"),
    Edit("del_row_first", "delete_up", "S", "5:5", "the ranges' first row deleted"),
    Edit("del_row_inside", "delete_up", "S", "7:7", "a row deleted inside the ranges"),
    Edit("del_rows_all", "delete_up", "S", "5:10", "every row of the ranges deleted"),
    Edit("ins_col_c", "insert_right", "S", "C:C", "a column inserted between B and D"),
    Edit("del_col_b", "delete_left", "S", "B:B", "the first range of two deleted"),
    Edit("del_col_c", "delete_left", "S", "C:C", "a column a relative reference reads deleted"),
    Edit("ren_t", "rename", "T", "Other Sheet", "the sheet the rules name renamed"),
    Edit("del_sheet_t", "delete_sheet", "T", "-", "the sheet the rules name deleted"),
)


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import openpyxl
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t = wb.create_sheet("T")
    for r in range(5, 11):
        for c in range(2, 9):
            s.cell(r, c, float(r * 10 + c))
    for r in (1, 2, 3):
        t.cell(r, 1, float(r))
    fill = PatternFill("solid", fgColor="FFFF00")
    s.conditional_formatting.add("B5:B10 D5:D10", FormulaRule(formula=["B5>C5"], fill=fill))
    s.conditional_formatting.add("E5:E10", FormulaRule(formula=["E5>T!$A$1"], fill=fill))
    s.conditional_formatting.add("G5:G10", FormulaRule(formula=["G5>$C5"], fill=fill))
    t.conditional_formatting.add("A1:A3", FormulaRule(formula=["S!B5>0"], fill=fill))
    custom = DataValidation(type="custom", formula1="F5>0")
    custom.add("F5:F10")
    s.add_data_validation(custom)
    listed = DataValidation(type="list", formula1="T!$A$1:$A$3")
    listed.add("H5:H10")
    s.add_data_validation(listed)
    wb.save(path)


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    base = CONTAINER / f"xlrecalc_{NAME}_base.xlsx"
    base.unlink(missing_ok=True)
    build(base)
    version = excel_version()
    body: list[str] = []
    try:
        for edit in EDITS:
            copy = CONTAINER / f"xlrecalc_{NAME}_{edit.id}.xlsx"
            copy.unlink(missing_ok=True)
            out = osascript(
                "structure_edit.applescript", str(base), str(copy), edit.op, edit.sheet, edit.target
            )
            fields = out.split(chr(31))
            body.append("\t".join([edit.id, "result", "-", "-", " ".join(fields)]))
            print(edit.id, " ".join(fields), flush=True)
            if fields[0] == "saved":
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in record(copy)]
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structure_formats_probe.py (base: build; edits: EDITS; each made by",
        "#   capture/structure_edit.applescript on a fresh open of the base, then saved as a copy)",
        *(f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.target}\t{e.question}" for e in EDITS),
        "# columns: as tests/captures/structure_edits.tsv",
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structure_formats_probe", __doc__)
    _cli.action(actions, "run", "Excel for Mac's capture")
    based = _cli.action(actions, "base", "write the base workbook only")
    based.add_argument("out", type=Path, metavar="OUT")
    args = parser.parse_args(argv)
    if args.action == "run":
        _run()
    else:
        build(args.out)
        print(args.out)


if __name__ == "__main__":
    main()
