"""CELL's formatting kinds: capture ``cell_format``.

    uv run python -m capture.cell_format_probe run             # Excel for Mac
    uv run python -m capture.cell_format_probe job JOB OUT     # Windows: the job
    uv run python -m capture.cell_format_probe read JOB RESULT # Windows: the capture

Non-interactive. One workbook: sheet ``c`` holds, row by row (:data:`ROWS`), a cell in A under a
number format, a horizontal alignment or a protection setting, and in B to F
``CELL("format")``, ``CELL("color")``, ``CELL("parentheses")``, ``CELL("prefix")`` and
``CELL("protect")`` of it. Columns H to M of ``c`` have the widths :data:`WIDTHS`; sheet ``w``
holds ``CELL("width")`` of each, and the second element of its result. openpyxl writes the
formulas without cached values, so Excel computes them on opening; Excel opens the workbook and
saves a copy, and each formula's value is read from the copy's XML. Writes
``tests/captures/cell_format.tsv`` (Mac) and ``tests/captures/windows/cell_format.tsv``.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import shutil
import sys
import tempfile
from pathlib import Path

from capture import _cli

FORMATS = (
    "General",
    "0",
    "0.00",
    "#,##0",
    "#,##0.00",
    "0.0",
    "#,##0.000",
    "$#,##0_);($#,##0)",
    "$#,##0_);[Red]($#,##0)",
    "$#,##0.00_);($#,##0.00)",
    "$#,##0.00_);[Red]($#,##0.00)",
    "$#,##0",
    "$#,##0.00",
    "#,##0_);(#,##0)",
    "#,##0_);[Red](#,##0)",
    "0.00_);[Red](0.00)",
    "0;(0)",
    "0.00;[Red]0.00",
    "[Red]0.00",
    "[Blue]General",
    "0%",
    "0.00%",
    "0.00E+00",
    "##0.0E+0",
    "# ?/?",
    "# ??/??",
    "?/100",
    "m/d/yy",
    "m/d/yyyy",
    "d-mmm-yy",
    "dd-mmm-yy",
    "d-mmm",
    "mmm-yy",
    "mm/dd",
    "yyyy-mm-dd",
    "dddd",
    "m/d/yy h:mm",
    "h:mm AM/PM",
    "h:mm:ss AM/PM",
    "h:mm",
    "h:mm:ss",
    "mm:ss",
    "[h]:mm:ss",
    "mm:ss.0",
    "@",
    '"x"0',
    '0" units"',
    ";;;",
    "0;-0;;@",
    "€#,##0.00",
    "[$-409]mmmm d, yyyy",
    '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
    '_($* #,##0.00_);_($* (#,##0.00);_($* "-"??_);_(@_)',
)
"""Number formats on the number 1234.5."""
MORE_DATES = (
    "d-mmm-yyyy", "dd/mm/yyyy", "d/m/yy", "mmmm d, yyyy", "mmm d, yyyy", "dddd, mmmm d, yyyy",
    "mmmm-yy", "mmmm yyyy", "d mmmm yyyy", "yy-mm-dd", "m/d", "mmm d", "d", "m", "yyyy", "mmm",
    "dd-mm", "h AM/PM", "hh:mm", "h:mm:ss.0", "m/d/yy h:mm AM/PM", "[$-F800]dddd, mmmm dd, yyyy",
    "[$-F400]h:mm:ss AM/PM", "[h]:mm", "mm/dd/yy", "mm/dd/yyyy", "dd-mmm", "mmm-yyyy", "ddd",
    "s", "h", "yy", "mm-yy", "d/m",
)  # fmt: skip
"""More date and time formats, on 40000.5."""
MORE_NUMBERS = (
    "(0)", "(#,##0.00)", "0;(0);0", "[Red](0.00)", "\\(0\\)", '"("0")"', "0.00_)",
    "#,##0;-#,##0", "#,##0.00 ;(#,##0.00)", "0.00;[Red]-0.00", "0;[Blue]0", "0;0;[Red]0",
    "#", "#.##", "0.###", "#,", "#,##0,", "0.0%", "0E+0", "# ?/2", "[Red]General;[Blue]General",
    "$#,##0.00;($#,##0.00)", "General;General", "(General)", "0.00;(0.00);(0.00)",
)  # fmt: skip
"""More number formats, on 1234.5: parentheses and colors in each section."""
ALIGNMENTS = ("general", "left", "right", "center", "fill", "justify", "centerContinuous",
              "distributed")  # fmt: skip
"""Horizontal alignments, each on the text "x" and on the number 1."""
Row = tuple[object, str, str | None, bool]
ROWS: tuple[Row, ...] = (
    *((1234.5, f, None, True) for f in FORMATS),
    *(("x", "General", a, True) for a in ALIGNMENTS),
    *((1.0, "General", a, True) for a in ALIGNMENTS),
    ("x", "General", None, False),
    (1.0, "0.00", None, False),
    (None, "0.00", None, True),
    (None, "General", "right", False),
    (-5.0, "0.00;[Red]0.00", None, True),
    ("x", "@", "left", True),
    *((40000.5, f, None, True) for f in MORE_DATES),
    *((1234.5, f, None, True) for f in MORE_NUMBERS),
)
"""Column A, row by row: a value (``None`` for none), a number format, a horizontal alignment
(``None`` for none) and whether the cell is locked."""
KINDS = ("format", "color", "parentheses", "prefix", "protect")
WIDTHS: tuple[float | None, ...] = (None, 5.0, 12.7109375, 20.28515625, 0.5, 100.0)
"""Columns H to M of ``c``: a width, ``None`` for the default."""
FILE = "cell_format.xlsx"
HEADER = "# columns: sheet, cell, formula, type, value (Python repr)"


def build(
    path: Path, table: tuple[Row, ...] = ROWS, widths: tuple[float | None, ...] = WIDTHS
) -> None:
    """The workbook: ``table``'s rows on sheet ``c``, ``widths``' columns read on ``w``."""
    import openpyxl
    from openpyxl.styles import Alignment, Protection
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "c"
    for k, (value, fmt, align, locked) in enumerate(table, 1):
        a = ws.cell(k, 1, value)
        a.number_format = fmt
        if align is not None:
            a.alignment = Alignment(horizontal=align)
        if not locked:
            a.protection = Protection(locked=False)
        for j, kind in enumerate(KINDS, 2):
            ws.cell(k, j, f'=CELL("{kind}",A{k})')
    w = wb.create_sheet("w")
    for j, width in enumerate(widths):
        letter = get_column_letter(8 + j)
        if width is not None:
            ws.column_dimensions[letter].width = width
        w.cell(1, j + 1, f'=CELL("width",c!{letter}1)')
        w.cell(2, j + 1, f'=INDEX(CELL("width",c!{letter}1),2)')
    wb.save(path)


def formulas(
    table: tuple[Row, ...] = ROWS, widths: tuple[float | None, ...] = WIDTHS
) -> list[tuple[str, str, str]]:
    """Every formula cell of the workbook: sheet, cell and formula, in the capture's order."""
    from openpyxl.utils import get_column_letter

    out = []
    for k in range(1, len(table) + 1):
        for j, kind in enumerate(KINDS, 2):
            out.append(("c", f"{get_column_letter(j)}{k}", f'CELL("{kind}",A{k})'))
    for j in range(len(widths)):
        letter, col = get_column_letter(8 + j), get_column_letter(j + 1)
        out.append(("w", f"{col}1", f'CELL("width",c!{letter}1)'))
        out.append(("w", f"{col}2", f'INDEX(CELL("width",c!{letter}1),2)'))
    return out


def rows(
    copy: Path, table: tuple[Row, ...] = ROWS, widths: tuple[float | None, ...] = WIDTHS
) -> list[str]:
    """One line per formula cell of the copy: its type and stored value."""
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    from capture._file import Book

    with Book(copy) as b:
        found = {s: {(c.row, c.column): c for c in b.cells(s)} for s in ("c", "w")}
    out = []
    for sheet, ref, formula in formulas(table, widths):
        col, row = coordinate_from_string(ref)
        c = found[sheet].get((row, column_index_from_string(col)))
        kind, value = (c.type, c.value) if c is not None else ("none", None)
        out.append("\t".join([sheet, ref, formula, str(kind), repr(value)]))
    return out


def _run(
    name: str = "cell_format",
    table: tuple[Row, ...] = ROWS,
    widths: tuple[float | None, ...] = WIDTHS,
    generator: str = "capture/cell_format_probe.py",
    region: str | None = None,
) -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, check_region, excel_version
    from capture.writeback_probe import osascript

    locale = check_region(name, region)
    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / f"xlrecalc_{name}.xlsx"
    opened = CONTAINER / f"xlrecalc_{name}_open.xlsx"
    try:
        build(src, table, widths)
        osascript("save_copy.applescript", str(src), str(opened))
        lines = rows(opened, table, widths)
    finally:
        src.unlink(missing_ok=True)
        opened.unlink(missing_ok=True)
    header = [
        f"# suite: {name}",
        f"# excel: {excel_version()} for Mac, locale {locale}",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        f"# generator: {generator}",
        "# method: the workbook opened and a copy saved; every formula's value read from the copy",
        HEADER,
    ]
    (CAPTURES / f"{name}.tsv").write_text("\n".join([*header, *lines]) + "\n", encoding="utf-8")


# Excel for Windows ---------------------------------------------------------------------------


def job(
    job_id: str,
    out: Path,
    name: str = "cell_format",
    table: tuple[Row, ...] = ROWS,
    widths: tuple[float | None, ...] = WIDTHS,
    region: str | None = None,
) -> Path:
    """The workbook opened and saved as a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        file = f"{name}.xlsx"
        path = Path(tmp) / file
        build(path, table, widths)
        steps = [
            {"op": "open"},
            {"op": "save_as", "name": f"{name}_open.xlsx", "format": "xlsx"},
            {"op": "close", "save": False},
        ]
        manifest = _manifest(job_id, f"probe {name}: opened and saved",
                             [{"file": file, "steps": steps}], region)  # fmt: skip
        return _write_job(out / job_id, manifest, {file: path})


def read(
    job_dir: Path,
    result: Path,
    name: str = "cell_format",
    table: tuple[Row, ...] = ROWS,
    widths: tuple[float | None, ...] = WIDTHS,
    generator: str = "capture/cell_format_probe.py",
) -> Path:
    """``tests/captures/windows/{name}.tsv`` and its manifest."""
    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = rows(result / "artifacts" / f"{name}_open.xlsx", table, widths)
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        f"# suite: {name}",
        f"# generator: {generator}",
        f"# method: the job beside this file ({name}.job.json) opens the workbook and saves a",
        "#   copy; every formula's value read from the copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{name}.tsv"
    path.write_text("\n".join([*out, *lines]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{name}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.cell_format_probe", __doc__)
    _cli.action(actions, "run", "Excel for Mac's capture")
    jobbing = _cli.action(actions, "job", "write the Windows job")
    jobbing.add_argument("job", metavar="JOB")
    jobbing.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "read the Windows job's result into the capture")
    reading.add_argument("job", type=Path, metavar="JOB")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "run":
        _run()
    elif args.action == "job":
        print(job(args.job, args.out))
    else:
        print(read(args.job, args.result))


if __name__ == "__main__":
    main()
