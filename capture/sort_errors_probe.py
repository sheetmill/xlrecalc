"""The order ``SORT`` and ``SORTBY`` give errors: capture ``sort_errors``.

    uv run python -m capture.sort_errors_probe run

Non-interactive. Sheet ``Data``: column A holds every error a cell can hold, in a scrambled order,
with a number, a text and TRUE among them; column B numbers each row (its id). The seven legacy
codes are plain error cells; the newer errors, and the other pairs of ``#VALUE!``, ``#CALC!`` and
``#UNKNOWN!``, are rich values (``errorType`` and ``subType`` as xlio's capture ``error_kinds``
shows Excel opening them: 18 with ``subType`` 1 is ``#PYTHON!``; ``#GETTING_DATA`` is no value a
file can hold). Sheet ``R``: the ``ERROR.TYPE`` of each cell of A; then, for each position k, the
id at k of ``SORTBY`` of the ids by column A ascending and descending, and of ``SORT`` of A:B by its
first column: plain numbers, so each sorted order is read without its errors. Excel calculates and
saves a copy, from which each value is read. Writes ``tests/captures/sort_errors.tsv``;
``capture/job.py`` writes and reads its Windows job.
"""

from __future__ import annotations

import datetime as dt
import sys
import tempfile
from pathlib import Path
from typing import Any

import openpyxl

from capture import _cli
from capture.edition import edition_line
from capture.error_pairs_probe import rich_errors
from capture.error_pairs_probe import rows as _rows
from capture.excel_watch import osascript_or_exit
from capture.pipeline import CAPTURES, CONTAINER, excel_version

HERE = Path(__file__).resolve().parent
NAME = "sort_errors"
DATA: tuple[tuple[str, Any], ...] = (
    ("#CALC! 14", (13, 0)),
    ("#N/A", "#N/A"),
    ("#TIMEOUT!", (19, 0)),
    ("number 5", 5.0),
    ("#VALUE! 3", "#VALUE!"),
    ("#PYTHON!", (18, 1)),
    ("#NULL!", "#NULL!"),
    ("#SPILL!", (8, 0)),
    ("#UNKNOWN! 19", (18, 0)),
    ("#BUSY!", (15, 0)),
    ("#DIV/0!", "#DIV/0!"),
    ("TRUE", True),
    ("#CALC! 15", (14, 0)),
    ("#FIELD!", (12, 0)),
    ("#REF!", "#REF!"),
    ("#VALUE! 17", (16, 0)),
    ("#CONNECT!", (9, 0)),
    ("text x", "x"),
    ("#NUM!", "#NUM!"),
    ("#UNKNOWN! 12", (11, 0)),
    ("#BLOCKED!", (10, 0)),
    ("#VALUE! 1", (1, 0)),
    ("#NAME?", "#NAME?"),
)
"""Column A, top to bottom: a label and the value (a plain error's text, a rich value's
``(errorType, subType)``, or a number, text or logical)."""
N = len(DATA)
_A, _B = f"Data!$A$1:$A${N}", f"Data!$B$1:$B${N}"
FORMULAS = [
    *(f"ERROR.TYPE(Data!A{k})" for k in range(1, N + 1)),
    *(f"INDEX(_xlfn.SORTBY({_B},{_A}),{k})" for k in range(1, N + 1)),
    *(f"INDEX(_xlfn.SORTBY({_B},{_A},-1),{k})" for k in range(1, N + 1)),
    *(f"INDEX(_xlfn._xlws.SORT(Data!$A$1:$B${N},1),{k},2)" for k in range(1, N + 1)),
]
HEADER = "# columns: row, formula, type, value (Python repr)"
ERRORS = ("#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A")


def build(path: Path) -> None:
    """The workbook: column A's values (each rich one a placeholder first), ids, the formulas."""
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    rich: dict[str, int | tuple[int, int]] = {}
    for k, (_, value) in enumerate(DATA, 1):
        ref = f"A{k}"
        if isinstance(value, tuple):
            rich[ref] = value
            data[ref] = float(900 + len(rich))  # replaced by the rich error
        else:
            data[ref] = value
            if value in ERRORS:
                data[ref].data_type = "e"
        data[f"B{k}"] = float(k)
    results = wb.create_sheet("R")
    for k, formula in enumerate(FORMULAS, 1):
        results.cell(k, 1, "=" + formula)
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.xlsx"
        wb.save(raw)
        rich_errors(raw, path, rich)


def rows(copy: Path) -> list[str]:
    """One line per formula: its number, formula, type and value in the saved copy."""
    return _rows(copy, FORMULAS)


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
        "# generator: capture/sort_errors_probe.py",
        "# method: every error a cell holds (rich values for the newer ones) in column A, ids in",
        "#   B; ERROR.TYPE of each, then the ids in SORTBY's and SORT's orders; Excel calculates",
        "#   and saves a copy; value and type from the copy",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text(
        "\n".join([*header, *rows(copy)]) + "\n", encoding="utf-8"
    )
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line (``run`` drives Excel), then run."""
    _cli.run_only("capture.sort_errors_probe", __doc__, argv, _run)


if __name__ == "__main__":
    main()
