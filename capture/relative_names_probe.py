"""Defined names with relative references, used from cells of another sheet.

    uv run python -m capture.relative_names_probe run

Non-interactive. openpyxl writes the workbook: sheet ``S`` holds ``100 * row + column`` in A1:H12,
so that each value names its cell, and the names of ``NAMES`` refer to it with relative rows,
columns or both, as a file stores such a name (relative to A1); the formulas of ``FORMULAS``, on
sheet ``F``, use them. Excel opens it (``fullCalcOnLoad``), computes it and saves a copy, and each
formula's type and value are read from the copy. Writes ``tests/captures/relative_names.tsv``;
``capture/job.py`` writes and reads its Windows job.
"""

from __future__ import annotations

import datetime as dt
import re
import sys
import zipfile
from pathlib import Path

from capture import _cli

HERE = Path(__file__).resolve().parent
NAME = "relative_names"
HEADER = "# columns: kind, cell, formula, type, value (Python repr)"
NAMES = {
    "RowRel": "S!$B1",
    "BothRel": "S!B1",
    "ColRel": "S!A$1",
    "RangeRel": "S!$B1:$B3",
    "SumRel": "SUM(S!$B1:$B2)",
    "Twice": "RowRel*2",
    "Below": "S!$B2",
    "Tenth": "S!$B10",
}
FORMULAS = {
    "A1": "RowRel",
    "A5": "RowRel",
    "C5": "BothRel",
    "D7": "ColRel",
    "E3": "SUM(RangeRel)",
    "E4": "SumRel",
    "A3": "Twice",
    "B2": "ROW(RowRel)",
    "B3": "ISREF(RowRel)",
    "C1": "Tenth",
    "A6": "OFFSET(RowRel,0,1)",
    "G9": "BothRel+ColRel",
    "A1048576": "Below",
    "B1048576": "ROW(Below)",
}


def build(path: Path) -> None:
    """The workbook, before Excel computes and saves it."""
    import openpyxl
    from openpyxl.workbook.defined_name import DefinedName

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "S"
    for r in range(1, 13):
        for c in range(1, 9):
            data.cell(r, c, float(100 * r + c))
    sheet = wb.create_sheet("F")
    for ref, formula in FORMULAS.items():
        sheet[ref] = "=" + formula
    for name, text in NAMES.items():
        wb.defined_names[name] = DefinedName(name, attr_text=text)
    wb.save(path)


def rows(copy: Path) -> list[str]:
    """Each formula cell of sheet ``F`` in the copy: its formula, type and value."""
    with zipfile.ZipFile(copy) as z:
        xml = z.read("xl/worksheets/sheet2.xml").decode("utf-8")
    cells = {m[1]: (m[2], m[3]) for m in re.finditer(r'<c r="([A-Z]+\d+)"([^>]*)>(.*?)</c>', xml)}
    lines = []
    for ref, formula in FORMULAS.items():
        attrs, body = cells.get(ref, ("", ""))
        kind = re.search(r'\bt="([^"]*)"', attrs)
        t = kind[1] if kind else "n"
        v = re.search(r"<v>([^<]*)</v>", body)
        text = v[1] if v else ""
        value: object = float(text) if t == "n" and text else text == "1" if t == "b" else text
        lines.append("\t".join(["cell", ref, repr(formula), t, repr(value)]))
    return lines


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import osascript_or_exit
    from capture.pipeline import CAPTURES, CONTAINER, excel_version

    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / f"xlrecalc_{NAME}.xlsx"
    copy = CONTAINER / f"xlrecalc_{NAME}_saved.xlsx"
    for p in (src, copy):
        p.unlink(missing_ok=True)
    build(src)
    version = excel_version()
    result = osascript_or_exit(str(HERE / "save_copy.applescript"), str(src), str(copy), seconds=90)
    if result.returncode:
        sys.exit(f"Excel did not open the workbook: {result.stderr.strip()}")
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/relative_names_probe.py",
        "# method: Excel opens the workbook (fullCalcOnLoad), computes it and saves a copy; each",
        "#   formula's type and value from the copy's XML",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text(
        "\n".join([*header, *rows(copy)]) + "\n", encoding="utf-8"
    )
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line (``run`` drives Excel), then run."""
    _cli.run_only("capture.relative_names_probe", __doc__, argv, _run)


if __name__ == "__main__":
    main()
