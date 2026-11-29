"""SUBTOTAL and AGGREGATE over a row of zero custom height, a hidden row, both, and neither.

    uv run python -m capture.row_heights_probe run

Non-interactive. Sheet ``Data`` holds the powers of two in A2:A8, one row each: row 3 has a
custom height of 0 (``ht="0" customHeight="1"``), row 5 is hidden (``hidden="1"``), row 7 is
both, row 6 has a custom height of 15 and is neither, and rows 2, 4 and 8 are plain; A9 is
``#DIV/0!`` (from ``=1/0``) in a plain row. Sheet ``R`` holds ``SUBTOTAL`` of every function
number over A2:A8 and ``AGGREGATE`` of ``SUM`` with options 5 (hidden rows left out), 6 (errors
left out) and 7 (both) over A2:A8 and A2:A9. Each sum names the rows it took by their values.
Excel calculates and saves a copy, from which each value is read. Writes
``tests/captures/row_heights.tsv``; ``capture/job.py`` writes and reads its Windows job.
"""

from __future__ import annotations

import datetime as dt
import sys
import tempfile
import zipfile
from pathlib import Path

import openpyxl

from capture import _cli
from capture._file import Book
from capture.edition import edition_line
from capture.excel_watch import osascript_or_exit
from capture.pipeline import CAPTURES, CONTAINER, excel_version

HERE = Path(__file__).resolve().parent
NAME = "row_heights"
NUMBERS = [*range(1, 12), *range(101, 112)]
FORMULAS = [
    *(f"SUBTOTAL({n},Data!A2:A8)" for n in NUMBERS),
    *(f"_xlfn.AGGREGATE(9,{option},Data!{r})" for r in ("A2:A8", "A2:A9") for option in (5, 6, 7)),
    "SUM(Data!A2:A8)",
    "ROW(Data!A3)",
]
HEADER = "# columns: row, formula, type, value (Python repr)"


def build(path: Path) -> None:
    """The workbook: the data rows with their heights and hidden flags, and the formulas."""
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    data["A1"] = "v"
    for r in range(2, 9):
        data[f"A{r}"] = float(2 ** (r - 2))
    data["A9"] = "=1/0"
    data.row_dimensions[5].hidden = True  # hidden="1"
    data.row_dimensions[6].height = 15  # a custom height, not zero
    data.row_dimensions[7].hidden = True  # and a height of 0, below
    results = wb.create_sheet("R")
    for k, formula in enumerate(FORMULAS, 1):
        results.cell(k, 1, "=" + formula)
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.xlsx"
        wb.save(raw)
        _zero_height(raw, path)


ZERO = {'<row r="3">': '<row r="3" ht="0" customHeight="1">',
        '<row r="7" hidden="1">': '<row r="7" ht="0" hidden="1" customHeight="1">'}  # fmt: skip
"""openpyxl leaves out a height of 0, so the two rows get theirs in the sheet's XML."""


def _zero_height(raw: Path, path: Path) -> None:
    """``raw`` with rows 3 and 7 of ``Data`` given ``ht="0" customHeight="1"``, as ``path``."""
    with zipfile.ZipFile(raw) as source, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == "xl/worksheets/sheet1.xml":
                text = data.decode("utf-8")
                for old, new in ZERO.items():
                    assert text.count(old) == 1, old
                    text = text.replace(old, new)
                data = text.encode("utf-8")
            out.writestr(info, data)


def rows(copy: Path) -> list[str]:
    """One line per formula: its number, formula, type and value in the saved copy."""
    with Book(copy) as book:
        cells = {c.row: c for c in book.cells("R") if c.column == 1}
    lines = []
    for k, formula in enumerate(FORMULAS, 1):
        c = cells.get(k)
        value = c.value if c else None
        lines.append("\t".join([str(k), repr(formula), c.type if c else "none", repr(value)]))
    return lines


def _run() -> None:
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
        "# generator: capture/row_heights_probe.py",
        "# method: rows of zero custom height, hidden, both or neither; Excel calculates and",
        "#   saves a copy; value and type from the copy",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text(
        "\n".join([*header, *rows(copy)]) + "\n", encoding="utf-8"
    )
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line (``run`` drives Excel), then run."""
    _cli.run_only("capture.row_heights_probe", __doc__, argv, _run)


if __name__ == "__main__":
    main()
