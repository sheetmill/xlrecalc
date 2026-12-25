"""Which item of a pivot table ``GETPIVOTDATA`` finds for a text: spelled the same but for case, or
some letters or signs that other functions take as others.

    uv run python -m capture.job write pivot_same_items JOB_ID OUT_DIR   # Windows, then read
    uv run python -m capture.pivot_same_items_probe template RESULT_DIR  # its copy, stripped
    uv run python -m capture.pivot_same_items_probe mac                  # drives Excel for Mac

Each pair of ``PAIRS`` is two texts, ``fold_more``'s where a table can hold them. ``Data!A:B`` holds
the first of each as a record of the field ``Straße``, ``D:E`` the second, each record's ``Qty`` a
number of its own; Excel for Windows makes a pivot table of each (``Pivot!A3`` and ``D3``, Sum of
Qty by item), and ``Gets`` asks each table for its own text, for the pair's other, and names the
field and the data field in other ways. Excel for Mac opens the copy, its answers taken out, and
computes them again. The rows: the cell, the text it asks for, the type and value Excel gives.
"""

from __future__ import annotations

import datetime as dt
import re
import sys
import zipfile
from pathlib import Path

from capture import _cli
from capture.edition import edition_line
from capture.iterate_probe import osascript, saved_values
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from capture.strip import strip
from capture.suites import _MORE_PAIRS

NAME = "pivot_same_items"
TEMPLATE = CAPTURES / f"{NAME}.xlsx"
HEADER = "# columns: cell, asked (Python repr), type, value (as the file holds it)"
FIELD = "Straße"
FIELD_NAMES = ("Straße", "STRAßE", "STRASSE", "Strasse", "Qty", "QTY", "Sum of Qty", "sum of qty")


_CHOSEN = (
    0, 1, 4, 6, 9, 11, 14, 19, 21, 22, 23, 25, 26, 27, 28, 30, 31, 32, 33, 34, 35, 38, 39,
    40, 42, 44, 46, 47, 48, 49, 50, 51, 52, 53, 54, 55, 57, 58, 63, 71, 72, 74, 75, 77,
    78, 80, 81, 82, 84, 85, 87, 88, 89, 90,
)  # fmt: skip
"""The pairs of ``fold_more`` whose texts a table can hold beside the others of their side."""
PAIRS = [(str(_MORE_PAIRS[k][0]), str(_MORE_PAIRS[k][1])) for k in _CHOSEN]
LAST = len(PAIRS) + 1


def formulas() -> dict[str, str]:
    """``Gets``'s formulas by cell."""
    out = {}
    for k in range(2, LAST + 1):
        for col, table, asked in (
            ("C", "A", "A"),
            ("D", "A", "B"),
            ("E", "D", "B"),
            ("F", "D", "A"),
        ):
            get = f'GETPIVOTDATA("Qty",Pivot!${table}$3,"{FIELD}",{asked}{k})'
            out[f"{col}{k}"] = f"={get}"
    for k, _ in enumerate(FIELD_NAMES, 2):
        out[f"I{k}"] = f"=GETPIVOTDATA(H{k},Pivot!$A$3)"
        out[f"J{k}"] = f'=GETPIVOTDATA("Qty",Pivot!$A$3,H{k},$A$2)'
    return out


def asked() -> dict[str, str]:
    """The text each formula asks for."""
    out = {}
    for k, (a, b) in enumerate(PAIRS, 2):
        out |= {f"C{k}": a, f"D{k}": b, f"E{k}": b, f"F{k}": a}
    for k, name in enumerate(FIELD_NAMES, 2):
        out |= {f"I{k}": name, f"J{k}": name}
    return out


FORMULAS = [asked()[ref] for ref in formulas()]
"""The texts asked for, in the order of the rows."""


def build(path: Path) -> None:
    """The source workbook: the records on ``Data``, the texts asked on ``Gets``."""
    import openpyxl

    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    wb.create_sheet("Pivot")
    gets = wb.create_sheet("Gets")

    def put(sheet: object, ref: str, text: str) -> None:
        sheet[ref] = text  # type: ignore[index]
        sheet[ref].data_type = "s"  # type: ignore[index]

    for col in ("A", "D"):
        put(data, f"{col}1", FIELD)
    for col in ("B", "E"):
        put(data, f"{col}1", "Qty")
    for k, (a, b) in enumerate(PAIRS, 2):
        put(data, f"A{k}", a)
        put(data, f"D{k}", b)
        data[f"B{k}"] = data[f"E{k}"] = k
        put(gets, f"A{k}", a)
        put(gets, f"B{k}", b)
    for k, name in enumerate(FIELD_NAMES, 2):
        put(gets, f"H{k}", name)
    wb.save(path)


def job_steps() -> list[dict[str, object]]:
    """The Windows job's steps: the two pivot tables, the formulas, a copy."""
    steps: list[dict[str, object]] = [{"op": "open"}]
    for name, source, where in (("PT1", f"A1:B{LAST}", "A3"), ("PT2", f"D1:E{LAST}", "D3")):
        steps.append(
            {
                "op": "pivot_table",
                "source": f"Data!{source}",
                "destination": f"Pivot!{where}",
                "name": name,
                "rows": [FIELD],
                "values": [{"field": "Qty", "function": "sum"}],
            }
        )
    made = formulas()
    for columns, last in (("CDEF", LAST), ("IJ", len(FIELD_NAMES) + 1)):
        block = [[made[f"{c}{k}"] for c in columns] for k in range(2, last + 1)]
        where = f"Gets!{columns[0]}2:{columns[-1]}{last}"
        steps.append({"op": "write", "range": where, "formulas": block})
    return [*steps, {"op": "save_as", "name": f"{NAME}.saved.xlsx", "format": "xlsx"}]


def rows(copy: Path) -> list[str]:
    """Each formula's result, in the order of ``formulas``."""
    values, texts = saved_values(copy), asked()
    return ["\t".join([ref, ascii(texts[ref]), *values[f"Gets!{ref}"]]) for ref in formulas()]


def template(result: Path) -> None:
    """The Windows copy, stripped, the answers of ``Gets`` taken out: ``Excel for Mac``'s input."""
    strip(result / "artifacts" / f"{NAME}.saved.xlsx", TEMPLATE)
    with zipfile.ZipFile(TEMPLATE) as z:
        parts = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(TEMPLATE, "w", zipfile.ZIP_DEFLATED) as out:
        for item, data in parts:
            if item.filename == "xl/worksheets/sheet3.xml":
                data = re.sub(rb"(</f>)<v>[^<]*</v>", rb"\1", data)
            out.writestr(item, data)


def _mac() -> None:
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src, copy = CONTAINER / "xlrecalc_psi.xlsx", CONTAINER / "xlrecalc_psi_saved.xlsx"
    for p in (src, copy):
        p.unlink(missing_ok=True)
    src.write_bytes(TEMPLATE.read_bytes())
    osascript(str(Path(__file__).resolve().parent / "save_copy.applescript"), str(src), str(copy))
    lines = [
        f"# suite: {NAME}",
        f"# excel: {excel_version()} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/pivot_same_items_probe.py (mac), capture/save_copy.applescript",
        f"# method: {NAME}.xlsx (built by Excel for Windows, Gets' answers taken out) opened,",
        "#   computed, a copy saved",
        HEADER,
        *rows(copy),
    ]
    for p in (src, copy):
        p.unlink(missing_ok=True)
    (CAPTURES / f"{NAME}_mac.tsv").write_text("\n".join(lines) + "\n", encoding="utf-8")


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named (``mac`` drives Excel for Mac)."""
    parser, actions = _cli.command("capture.pivot_same_items_probe", __doc__)
    _cli.action(actions, "mac", "Excel for Mac's answers over the committed workbook")
    making = _cli.action(actions, "template", "the Windows job's copy, stripped, as that workbook")
    making.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "mac":
        _mac()
    elif args.action == "template":
        template(args.result)
    else:
        sys.exit(2)


if __name__ == "__main__":
    main()
