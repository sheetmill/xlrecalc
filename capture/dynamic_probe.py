"""Functions that make arrays, as Excel spills them (ARCHITECTURE.md §7.7).

    uv run python -m capture.dynamic_probe SUITE [SUITE ...]

Non-interactive. Suites are in ``capture/dynamic_suites.py``. One sheet holds the suite's data
(columns AA on) and, for each case, a dynamic-array formula (``<c cm="1"><f t="array">`` with
the dynamic-array metadata, as Excel writes a formula entered in Excel 365) at the anchor of its
own block of rows in column B, with any cells the case puts in its way and any plain formulas
reading it (``{a}`` in their text is the anchor). Excel opens the workbook, calculates and saves
a copy (``save_copy.applescript``); every cell of the copy is recorded with its value, formula,
the formula's ``t`` and ``ref``, ``cm`` and ``vm``, and the copy's rich-value parts are kept.
Writes ``tests/captures/dyn_<suite>.tsv`` and ``tests/captures/dyn_<suite>_rd*.xml``.
"""

from __future__ import annotations

import ast
import datetime as dt
import re
import sys
import zipfile
from pathlib import Path

from capture import _cli
from capture._file import Book, number_text
from capture.array_probe import add_dynamic
from capture.dynamic_suites import BLOCK, SUITES, anchor_of, layout
from capture.edition import edition_line
from capture.excel_watch import osascript_or_exit
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from xlrecalc._values import ErrorValue

HERE = Path(__file__).resolve().parent


def _col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def build(path: Path, suite: str) -> list[tuple[str, str, str]]:
    """The workbook for a suite; returns its (kind, cell, text) inputs."""
    inputs = layout(suite)
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "probe"
    dynamic = []
    numbers: dict[str, float] = {}
    for kind, where, text in inputs:
        if kind == "name":
            from openpyxl.workbook.defined_name import DefinedName

            wb.defined_names[where] = DefinedName(where, attr_text=text)
        elif kind == "dynamic":
            ws[where] = "=0"  # a placeholder, replaced by the dynamic-array formula
            dynamic.append((kind, where, text))
        elif kind in ("legacy", "reader"):
            ws[where] = "=" + text
        elif kind == "cse":  # a legacy array formula over its range, as Ctrl+Shift+Enter enters it
            from openpyxl.worksheet.formula import ArrayFormula

            ws[where.partition(":")[0]] = ArrayFormula(where, "=" + text)
        else:  # a constant: data, or a cell in a result's way
            value = eval_constant(text)
            cell = ws[where]
            cell.value = str(value) if isinstance(value, ErrorValue) else value
            if type(value) is float:
                numbers[where] = value
            if isinstance(value, ErrorValue):
                cell.data_type = "e"
    wb.save(path)
    _exact_numbers(path, numbers)
    add_dynamic(path, dynamic)
    return inputs


def _exact_numbers(path: Path, numbers: dict[str, float]) -> None:
    """Write each number constant as its shortest exact text: openpyxl may round its digits."""
    with zipfile.ZipFile(path) as z:
        parts = {name: z.read(name) for name in z.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"].decode()

    def exact(m: re.Match[str]) -> str:
        value = numbers.get(m[2])
        return m[0] if value is None else f"{m[1]}{number_text(value)}{m[3]}"

    sheet = re.sub(r'(<c r="([A-Z]+[0-9]+)"[^>]*><v>)[^<]*(</v>)', exact, sheet)
    parts["xl/worksheets/sheet1.xml"] = sheet.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def eval_constant(text: str) -> object:
    """A constant from its repr: a float, a str, a bool or an ErrorValue (``ErrorValue.NA``, or
    ``ErrorValue('#N/A')`` as captures made before the constants' repr hold it)."""
    if text.startswith("ErrorValue."):
        value = getattr(ErrorValue, text[len("ErrorValue.") :])
        assert isinstance(value, ErrorValue), text
        return value
    if text.startswith("ErrorValue("):
        return ErrorValue(*ast.literal_eval("(" + text[len("ErrorValue(") : -1] + ",)"))
    return ast.literal_eval(text)


def records(inputs: list[tuple[str, str, str]], copy: Path) -> list[str]:
    """The capture's rows: its inputs, then every cell of Excel's saved copy."""
    body = ["\t".join(["input", kind, where, repr(text)]) for kind, where, text in inputs]
    with Book(copy) as book:
        for c in book.cells("probe"):
            f = c.formula
            value = number_text(c.value) if isinstance(c.value, float) else c.value
            body.append(
                "\t".join(
                    [
                        "cell",
                        f"{_col(c.column)}{c.row}",
                        c.type,
                        repr(value),
                        repr(f.text if f else None),
                        f.kind if f else "",
                        (f.ref or "") if f else "",
                        c.cm or "",
                        c.vm or "",
                    ]
                )
            )
    return body


def rich_parts(copy: Path, folder: Path, stem: str) -> None:
    """Keep the copy's rich-value parts, behind errors such as #SPILL! and #CALC!"""
    with zipfile.ZipFile(copy) as z:
        for name in z.namelist():
            if name.startswith("xl/richData/") and name.endswith(".xml"):
                (folder / f"{stem}_{Path(name).name}").write_bytes(z.read(name))


def run(suite: str) -> None:
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / f"xlrecalc_dyn_{suite}.xlsx"
    copy = CONTAINER / f"xlrecalc_dyn_{suite}_saved.xlsx"
    for p in (src, copy):
        p.unlink(missing_ok=True)
    inputs = build(src, suite)
    version = excel_version()
    result = osascript_or_exit(
        str(HERE / "save_copy.applescript"), str(src), str(copy), seconds=300.0
    )
    if result.returncode:
        src.unlink(missing_ok=True)
        sys.exit(f"Excel did not open the workbook: {result.stderr.strip()}")
    header = [
        f"# suite: dyn_{suite}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/dynamic_probe.py",
        "# method: dynamic-array formulas (cm=1 with the XLDAPR metadata), one per block of "
        f"{BLOCK} rows in column B, over data in columns AA on; Excel calculates and saves a copy;",
        "#   every cell of the copy is recorded",
        "# input rows: input, kind, cell, text (formula in file form, or a constant's repr)",
        "# cell rows: cell, address, type, value (repr), formula (repr), f_t, f_ref, cm, vm",
    ]
    body = records(inputs, copy)
    out = CAPTURES / f"dyn_{suite}.tsv"
    out.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    rich_parts(copy, CAPTURES, f"dyn_{suite}")
    print(f"dyn_{suite}: {len(inputs)} inputs, {len(body) - len(inputs)} cells -> {out.name}")
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line (the suites named), then capture each."""
    parser = _cli.plain("capture.dynamic_probe", __doc__)
    parser.add_argument("suites", nargs="+", choices=sorted(SUITES), metavar="SUITE")
    for name in parser.parse_args(argv).suites:
        run(name)


__all__ = ["anchor_of", "build", "main", "records", "rich_parts", "run"]

if __name__ == "__main__":
    main()
