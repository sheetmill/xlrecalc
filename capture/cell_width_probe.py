"""``CELL("width")`` under Normal fonts other than Calibri 11: capture ``cell_width``.

    uv run python -m capture.cell_width_probe run             # Excel for Mac
    uv run python -m capture.cell_width_probe job JOB OUT     # Windows: the job
    uv run python -m capture.cell_width_probe read JOB RESULT # Windows: the capture

Non-interactive. One workbook per Normal font (:data:`BOOKS`; Calibri 11 the control), each with
the same sheets. Sheet ``c``: column A at the default width, columns B onwards at the widths of
:data:`WIDTHS` (as ``<col width>``), then one column hidden. Sheet ``d`` has a
``defaultColWidth`` of 15 and sheet ``b`` a ``baseColWidth`` of 12, each with column A at the
default and column B at width 10. Sheet ``w`` holds, for each of those columns, ``CELL("width")``
of it in row 1 and the second element of its result (whether the width is the default) in row 2.
openpyxl writes the formulas without cached values, so Excel computes them on opening; Excel
opens each workbook and saves a copy, and each formula's value is read from the copy's XML. The
Normal font is the first ``<font>`` of the styles part, written with its name and size and
without a theme scheme, so that Excel takes the face named. Writes
``tests/captures/cell_width.tsv`` (Mac) and ``tests/captures/windows/cell_width.tsv``.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

from capture import _cli

NAME = "cell_width"
BOOKS: dict[str, tuple[str, float]] = {
    "calibri_11": ("Calibri", 11.0),
    "aptos_narrow_11": ("Aptos Narrow", 11.0),
    "arial_10": ("Arial", 10.0),
    "times_12": ("Times New Roman", 12.0),
    "courier_new_10": ("Courier New", 10.0),
    "verdana_11": ("Verdana", 11.0),
    "calibri_20": ("Calibri", 20.0),
    "aptos_12": ("Aptos", 12.0),
}
"""Each workbook's Normal font: face and size."""
WIDTHS: tuple[float, ...] = (
    *(round(0.25 + 0.37 * k, 2) for k in range(60)),
    5.0, 8.43, 12.7109375, 20.28515625, 100.0, 255.0,
)  # fmt: skip
"""Sheet ``c``'s widths, columns B onwards."""
HIDDEN_WIDTH = 10.0
"""The width of sheet ``c``'s hidden column, after the others."""
DEFAULT_COL_WIDTH = 15.0
BASE_COL_WIDTH = 12
HEADER = "# columns: book, cell of sheet w, formula, type, value (Python repr)"


def _letter(k: int) -> str:
    from openpyxl.utils import get_column_letter

    return get_column_letter(k)


def targets() -> list[str]:
    """The cells ``CELL("width")`` reads, in sheet ``w``'s column order."""
    count = 1 + len(WIDTHS) + 1
    return [f"c!{_letter(k)}1" for k in range(1, count + 1)] + ["d!A1", "d!B1", "b!A1", "b!B1"]


def formulas() -> list[tuple[str, str]]:
    """Every formula of sheet ``w``: its cell and formula, in the capture's order."""
    out = []
    for j, target in enumerate(targets(), 1):
        col = _letter(j)
        out.append((f"{col}1", f'CELL("width",{target})'))
        out.append((f"{col}2", f'INDEX(CELL("width",{target}),2)'))
    return out


def build(path: Path, book: str) -> None:
    """The workbook of ``book``: its sheets, then its Normal font set in the styles part."""
    import openpyxl

    wb = openpyxl.Workbook()
    c = wb.active
    c.title = "c"
    for k, width in enumerate(WIDTHS, 2):
        c.column_dimensions[_letter(k)].width = width
    hidden = _letter(len(WIDTHS) + 2)
    c.column_dimensions[hidden].width = HIDDEN_WIDTH
    c.column_dimensions[hidden].hidden = True
    d = wb.create_sheet("d")
    d.sheet_format.defaultColWidth = DEFAULT_COL_WIDTH
    d.column_dimensions["B"].width = 10.0
    b = wb.create_sheet("b")
    b.sheet_format.baseColWidth = BASE_COL_WIDTH
    b.column_dimensions["B"].width = 10.0
    for s in (c, d, b):
        s["A1"] = 1.0
    w = wb.create_sheet("w")
    for cell, formula in formulas():
        w[cell] = "=" + formula
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.xlsx"
        wb.save(raw)
        _set_normal_font(raw, path, *BOOKS[book])


def _set_normal_font(raw: Path, path: Path, face: str, size: float) -> None:
    """``raw`` copied to ``path`` with the styles part's first font replaced."""
    font = (
        f'<font><sz val="{size:g}"/><color theme="1"/><name val="{face}"/><family val="2"/></font>'
    )
    with zipfile.ZipFile(raw) as source, zipfile.ZipFile(path, "w") as out:
        for info in source.infolist():
            data = source.read(info.filename)
            if info.filename == "xl/styles.xml":
                text, n = re.subn(r"<font>.*?</font>", font, data.decode("utf-8"), count=1)
                if n != 1:
                    raise RuntimeError("the styles part has no font")
                data = text.encode("utf-8")
            out.writestr(info, data)


def rows(book: str, copy: Path) -> list[str]:
    """One line per formula of sheet ``w`` in the copy: its type and stored value."""
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    from capture._file import Book

    with Book(copy) as b:
        found = {(c.row, c.column): c for c in b.cells("w")}
    out = []
    for ref, formula in formulas():
        col, row = coordinate_from_string(ref)
        c = found.get((row, column_index_from_string(col)))
        kind, value = (c.type, c.value) if c is not None else ("none", None)
        out.append("\t".join([book, ref, formula, str(kind), repr(value)]))
    return out


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    made: list[Path] = []
    try:
        for book in BOOKS:
            src = CONTAINER / f"xlrecalc_{NAME}_{book}.xlsx"
            opened = CONTAINER / f"xlrecalc_{NAME}_{book}_open.xlsx"
            made += [src, opened]
            build(src, book)
            osascript("save_copy.applescript", str(src), str(opened))
            lines += rows(book, opened)
    finally:
        for p in made:
            p.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {excel_version()} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/cell_width_probe.py",
        "# method: each workbook opened and a copy saved; every formula's value read from the copy",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text("\n".join([*header, *lines]) + "\n", encoding="utf-8")


# Excel for Windows ---------------------------------------------------------------------------


def job(job_id: str, out: Path) -> Path:
    """Each workbook opened and saved as a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        files: dict[str, Path] = {}
        workbooks: list[dict[str, object]] = []
        for book in BOOKS:
            name = f"{NAME}_{book}.xlsx"
            files[name] = Path(tmp) / name
            build(files[name], book)
            steps = [
                {"op": "open"},
                {"op": "save_as", "name": f"{NAME}_{book}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            workbooks.append({"file": name, "steps": steps})
        manifest = _manifest(job_id, f"probe {NAME}: each workbook opened and saved", workbooks)
        return _write_job(out / job_id, manifest, files)


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/cell_width.tsv`` and its manifest."""
    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines: list[str] = []
    for book in BOOKS:
        lines += rows(book, result / "artifacts" / f"{NAME}_{book}.saved.xlsx")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        f"# suite: {NAME}",
        "# generator: capture/cell_width_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each workbook and saves a",
        "#   copy; every formula's value read from the copy",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        HEADER,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*out, *lines]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.cell_width_probe", __doc__)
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
