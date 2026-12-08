"""Data > Sort: the order Excel's sort gives and how it moves formulas: capture ``sort_order``.

    uv run python -m capture.sort_probe run             # Excel for Mac
    uv run python -m capture.sort_probe job JOB OUT     # Windows: the job
    uv run python -m capture.sort_probe read JOB RESULT # Windows: the capture

Non-interactive. One workbook, a sheet per case (:data:`CASES`). The order cases hold values in
column A beside their first position in column B, so the sorted column B is the order Excel
gives: every type, blanks, errors and texts that spell numbers or logicals, ascending and
descending (``types``, ``types_desc``); case variants with case matched, both ways (``case``,
``case_desc``); a built-in custom list, the months' short names, with items it lacks
(``custom``); two keys (``keys``); a header row (``header``); a sort left to right (``across``).
Sheet ``f`` holds formulas in the sorted range A1:H5 (the same row, the next row and one past
the range, absolute, mixed, a range, a cell beside the range) and outside it reading into it
(J1:J4), with numbers in K1:K5 the range reads. Excel sorts each sheet (on the Mac AppleScript's
``sort``, ``capture/sort_cases.applescript``; on Windows the job format's ``sort``,
``Worksheet.Sort``, a field of the format's version after the one ``capture/job.py`` cites) and
saves a copy; each cell's formula and value are read from the copy. Writes
``tests/captures/sort_order.tsv`` (Mac) and ``tests/captures/windows/sort_order.tsv``.
"""

from __future__ import annotations

import datetime as dt
import hashlib
import json
import shutil
import sys
import tempfile
from dataclasses import dataclass
from pathlib import Path

from capture import _cli

NAME = "sort_order"
FILE = f"{NAME}.xlsx"
SAVED = f"{NAME}.saved.xlsx"
MONTHS = "Jan,Feb,Mar,Apr,May,Jun,Jul,Aug,Sep,Oct,Nov,Dec"
CUSTOM_MONTHS = 4
"""Excel's built-in lists, counted from 2 (1 is no list): days short and long, then months."""

TYPES: tuple[object, ...] = (
    5.0, -1.0, 10.0, "10", "9", "a10", "a9", "apple", "Apple", "APPLE", "banana", "é", "e", "f",
    " a", "-b", "b", "a-b", "ab", True, False, "=NA()", "=1/0", None, '=""', 0.5, "TRUE", "#N/A",
    "=FALSE()", "_a", "1E1", "Z", "z",
)  # fmt: skip
CASED: tuple[object, ...] = (
    "b", "B", "a", "A", "ab", "Ab", "aB", "AB", "é", "É", "a", "b", "ß", "SS", "ss",
)  # fmt: skip
CUSTOM: tuple[object, ...] = (
    "Mar", "jan", "Feb", "Dec", "Foo", "Jan", "mar", 3.0, None, "January", "dec", "apple",
)  # fmt: skip


@dataclass(frozen=True)
class Case:
    """A sheet and its sort."""

    sheet: str
    values: tuple[object, ...]
    descending: bool = False
    match_case: bool = False
    custom: bool = False
    header: bool = False
    across: bool = False
    second: bool = False


CASES: tuple[Case, ...] = (
    Case("types", TYPES),
    Case("types_desc", TYPES, descending=True),
    Case("case", CASED, match_case=True),
    Case("case_desc", CASED, descending=True, match_case=True),
    Case("custom", CUSTOM, custom=True),
    Case("keys", ("x", "y", "x", "y", "x", "Y"), second=True),
    Case("header", ("Key", 3.0, 1.0, 2.0), header=True),
    Case("across", (3.0, "b", 1.0, "a", None, 2.0), across=True),
)
FORMULAS: dict[str, object] = {
    **{f"A{k}": v for k, v in enumerate((5.0, 3.0, 1.0, 4.0, 2.0), 1)},
    **{f"B{k}": f'=A{k}*10+N("r{k}")' for k in range(1, 6)},
    **{f"C{k}": f'=A{k + 1}+N("r{k}")' for k in range(1, 6)},
    **{f"D{k}": f'=$A$1+A{k}+N("r{k}")' for k in range(1, 6)},
    **{f"E{k}": f'=A$1+N("r{k}")' for k in range(1, 6)},
    **{f"F{k}": f'=$A{k}+N("r{k}")' for k in range(1, 6)},
    **{f"G{k}": f'=SUM(A{k}:A{k + 1})+N("r{k}")' for k in range(1, 6)},
    **{f"H{k}": f'=K{k}+N("r{k}")' for k in range(1, 6)},
    "J1": "=A1", "J2": "=SUM(A1:A5)", "J3": "=B3", "J4": "=$A$4",
    **{f"K{k}": 100.0 + k for k in range(1, 6)},
}  # fmt: skip
"""Sheet ``f``: the sorted range A1:H5, each formula marked with its row (``N("r3")``, 0), so the
copy shows where it went; formulas reading into it J1:J4; numbers beside it."""
HEADER = (
    "# columns: sheet, cell, formula as the copy stores it (text, shared index, shared range; '-' "
    "for none), type, value (Python repr)"
)


def _rows_of(case: Case) -> int:
    return len(case.values)


def _range(case: Case) -> str:
    n = _rows_of(case)
    if case.across:
        from openpyxl.utils import get_column_letter

        return f"A1:{get_column_letter(n)}2"
    return f"A1:{'C' if case.second else 'B'}{n}"


def cells() -> list[tuple[str, str]]:
    """Every cell the capture records: (sheet, cell), in order."""
    from openpyxl.utils import get_column_letter

    out: list[tuple[str, str]] = []
    for case in CASES:
        n = _rows_of(case)
        if case.across:
            out += [
                (case.sheet, f"{get_column_letter(j)}{r}") for r in (1, 2) for j in range(1, n + 1)
            ]
        else:
            cols = "ABC" if case.second else "AB"
            out += [(case.sheet, f"{c}{k}") for k in range(1, n + 1) for c in cols]
    out += [("f", f"{c}{k}") for k in range(1, 6) for c in "ABCDEFGHK"]
    out += [("f", f"J{k}") for k in range(1, 5)]
    return out


def build(path: Path) -> None:
    """The workbook: a sheet per case and sheet ``f``."""
    import openpyxl
    from openpyxl.utils import get_column_letter

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for case in CASES:
        ws = wb.create_sheet(case.sheet)
        for k, v in enumerate(case.values, 1):
            if case.across:
                where, ident = f"{get_column_letter(k)}1", f"{get_column_letter(k)}2"
            else:
                where, ident = f"A{k}", f"{'C' if case.second else 'B'}{k}"
            if v is not None:
                ws[where] = v
            ws[ident] = float(k)
            if case.second:
                ws[f"B{k}"] = float(10 * k)
    ws = wb.create_sheet("f")
    for ref, v in FORMULAS.items():
        ws[ref] = v
    wb.save(path)


def mac_sorts() -> list[str]:
    """Each sort as ``capture/sort_cases.applescript`` takes it."""
    out = []
    for case in CASES:
        second = ("B1", "descending") if case.second else ("-", "ascending")
        out.append("|".join((
            case.sheet, _range(case), "A1", "descending" if case.descending else "ascending",
            *second, "yes" if case.header else "no", "true" if case.match_case else "false",
            "columns" if case.across else "rows", str(CUSTOM_MONTHS if case.custom else 1),
        )))  # fmt: skip
    out.append("f|A1:H5|A1|ascending|-|ascending|no|false|rows|1")
    return out


def job_steps() -> list[dict[str, object]]:
    """Open, each sort through the job format's ``sort``, save a copy."""
    steps: list[dict[str, object]] = [{"op": "open"}]
    for case in CASES:
        key: dict[str, object] = {"key": "A1"}
        if case.descending:
            key["order"] = "descending"
        if case.custom:
            key["custom_order"] = MONTHS
        keys = [key] + ([{"key": "B1", "order": "descending"}] if case.second else [])
        steps.append({
            "op": "sort", "range": f"{case.sheet}!{_range(case)}", "keys": keys,
            "header": "yes" if case.header else "no", "match_case": case.match_case,
            "orientation": "columns" if case.across else "rows",
        })  # fmt: skip
    steps.append({"op": "sort", "range": "f!A1:H5", "keys": [{"key": "A1"}], "header": "no",
                  "match_case": False, "orientation": "rows"})  # fmt: skip
    steps += [
        {"op": "save_as", "name": SAVED, "format": "xlsx"},
        {"op": "close", "save": False},
    ]
    return steps


def rows(copy: Path) -> list[str]:
    """One line per recorded cell: its formula, type and value in the copy."""
    from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

    from capture._file import Book

    with Book(copy) as book:
        found = {s: {(c.row, c.column): c for c in book.cells(s)} for s in {s for s, _ in cells()}}
        rich = book.value_errors
    lines = []
    for sheet, ref in cells():
        col, row = coordinate_from_string(ref)
        c = found[sheet].get((row, column_index_from_string(col)))
        if c is None:
            lines.append("\t".join([sheet, ref, "'-'", "none", "None"]))
            continue
        value = c.value
        if c.type == "e" and c.vm is not None:
            value = rich.get(c.vm, value)
        f = c.formula
        formula = repr((f.text, f.si, f.ref)) if f is not None else "'-'"
        lines.append("\t".join([sheet, ref, formula, str(c.type), repr(value)]))
    return lines


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import osascript_or_exit, preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / f"xlrecalc_{NAME}.xlsx"
    sorted_copy = CONTAINER / f"xlrecalc_{NAME}_sorted.xlsx"
    try:
        build(src)
        here = Path(__file__).resolve().parent
        result = osascript_or_exit(
            str(here / "sort_cases.applescript"), str(src), str(sorted_copy), *mac_sorts(),
            seconds=180,
        )  # fmt: skip
        if result.returncode:
            sys.exit(f"Excel did not sort the workbook: {result.stderr.strip()}")
        lines = rows(sorted_copy)
    finally:
        src.unlink(missing_ok=True)
        sorted_copy.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {excel_version()} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/sort_probe.py, capture/sort_cases.applescript",
        "# method: each sheet sorted through AppleScript's sort and a copy saved; every recorded",
        "#   cell's formula, type and value read from the copy",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text("\n".join([*header, *lines]) + "\n", encoding="utf-8")


# Excel for Windows ---------------------------------------------------------------------------


def job(job_id: str, out: Path) -> Path:
    """The workbook opened, sorted sheet by sheet and saved as a copy."""
    from capture.errors_trusted_probe import _manifest, _write_job

    with tempfile.TemporaryDirectory() as tmp:
        path = Path(tmp) / FILE
        build(path)
        workbooks: list[dict[str, object]] = [{"file": FILE, "steps": job_steps()}]
        manifest = _manifest(job_id, f"probe {NAME}: each sheet sorted, a copy saved", workbooks)
        return _write_job(out / job_id, manifest, {FILE: path})


def read(job_dir: Path, result: Path) -> Path:
    """``tests/captures/windows/sort_order.tsv`` and its manifest."""
    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = rows(result / "artifacts" / SAVED)
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = [
        f"# suite: {NAME}",
        "# generator: capture/sort_probe.py",
        f"# method: the job beside this file ({NAME}.job.json) opens the workbook, sorts each",
        "#   sheet through the job format's sort and saves a copy; every recorded cell's formula,",
        "#   type and value read from the copy",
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
    parser, actions = _cli.command("capture.sort_probe", __doc__)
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
