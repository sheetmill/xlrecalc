"""Which formulas make Excel refuse a file, each alone in its own workbook.

    uv run python -m capture.refusal_probe opens FORMULA [FORMULA ...]
    uv run python -m capture.refusal_probe suite NAME
    uv run python -m capture.refusal_probe reference_args

Non-interactive. Each formula (file form, no ``=``) is written as a dynamic-array formula at B1
of a workbook holding the data of ``capture/dynamic_suites.py``; Excel opens it and saves a copy
(``save_copy.applescript``). With alerts off, a file Excel would offer to repair fails to open
with error -50, so a formula that does is one Excel refuses. ``suite`` tries every case of a
suite one by one, to find the case that makes a suite's workbook fail. Prints one line per
formula, ``opens`` or ``refused``, and writes nothing else; both files are removed after each.

``reference_args`` opens each of ``REFERENCE_FORMS`` at each argument of ``REFERENCE_ARGS`` that
takes a reference (a criteria function's ranges, ``COUNTBLANK``'s, ``SUBTOTAL``'s), and writes
``tests/captures/reference_args.tsv``: each formula with ``opens`` or ``refused``.
"""

from __future__ import annotations

import sys
from pathlib import Path

import openpyxl

from capture import _cli
from capture.array_probe import add_dynamic
from capture.dynamic_probe import eval_constant
from capture.dynamic_suites import DATA, SUITES
from capture.edition import edition_line
from capture.excel_watch import osascript_or_exit
from capture.pipeline import CAPTURES, CONTAINER, excel_version
from xlrecalc._values import ErrorValue

HERE = Path(__file__).resolve().parent
REFERENCE_FORMS = (
    "1", '"a"', "TRUE", "{1}", "#N/A", "#DIV/0!", "#NULL!", "1/0", "NA()", "AA1+0", "(AA1)",
    "INDEX(AA1:AA3,1)", "IF(1,AA1)", "#REF!", "-AA1", 'AA1&""', "AA1%", "SUM(AA1)", "ABS(AA1)",
    "N(AA1)", "T(AA1)", "CHOOSE(1,AA1)", "OFFSET(AA1,0,0)", 'INDIRECT("AA1")', "IFERROR(AA1,AA1)",
    "_xlfn.IFS(TRUE,AA1)", "_xlfn.SWITCH(1,1,AA1)", "_xlfn.XLOOKUP(1,AA1:AA3,AA1:AA3)",
    "_xlfn.LET(_xlpm.x,AA1,_xlpm.x)", "_xlfn.SINGLE(AA1)", "_xlfn.ANCHORARRAY(AA1)", "AA1:AA2",
    "(AA1,AA2)", "AA1:AA3 AA2:AA3", "AA1:INDEX(AA1:AA3,2)",
)  # fmt: skip
"""What goes where a reference is taken: constants, error constants, expressions, calls."""
REFERENCE_ARGS = (
    "SUMIF({},1)", "SUMIF(AA1:AA3,1,{})", "SUMIFS({},AA1:AA3,1)", "SUMIFS(AA1:AA3,{},1)",
    "COUNTIF({},1)", "_xlfn.COUNTIFS({},1)", "_xlfn.COUNTIFS(AA1:AA3,1,{},1)", "AVERAGEIF({},1)",
    "AVERAGEIF(AA1:AA3,1,{})", "AVERAGEIFS({},AA1:AA3,1)", "AVERAGEIFS(AA1:AA3,{},1)",
    "_xlfn.MAXIFS({},AA1:AA3,1)", "_xlfn.MAXIFS(AA1:AA3,{},1)", "_xlfn.MINIFS(AA1:AA3,{},1)",
    "COUNTBLANK({})", "SUBTOTAL(9,{})", "SUBTOTAL(9,AA1,{})",
)  # fmt: skip
"""Each function at an argument that takes a reference, ``{}`` standing for it."""


def build(path: Path, formula: str) -> None:
    """A workbook with the suites' data and one dynamic-array formula at B1."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "probe"
    for letters, values in DATA.items():
        for r, v in enumerate(values, 1):
            if v is None:
                continue
            cell = ws[f"{letters}{r}"]
            if isinstance(v, str) and v.startswith("="):
                cell.value = v
                continue
            value = eval_constant(repr(v))
            cell.value = str(value) if isinstance(value, ErrorValue) else value
            if isinstance(value, ErrorValue):
                cell.data_type = "e"
    ws["B1"] = "=0"
    wb.save(path)
    add_dynamic(path, [("dynamic", "B1", formula)])


def opens(formula: str) -> bool:
    """Whether Excel opens a workbook holding the formula."""
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / "xlrecalc_refusal.xlsx"
    copy = CONTAINER / "xlrecalc_refusal_saved.xlsx"
    for p in (src, copy):
        p.unlink(missing_ok=True)
    build(src, formula)
    result = osascript_or_exit(
        str(HERE / "save_copy.applescript"), str(src), str(copy), seconds=120.0
    )
    for p in (src, copy):
        p.unlink(missing_ok=True)
    if result.returncode and "-50" not in result.stderr:
        sys.exit(f"Excel failed otherwise on {formula}: {result.stderr.strip()}")
    return result.returncode == 0


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.refusal_probe", __doc__)
    opening = _cli.action(actions, "opens", "open each formula alone in a workbook")
    opening.add_argument("formulas", nargs="+", metavar="FORMULA")
    one = _cli.action(actions, "suite", "open each case of a suite alone")
    one.add_argument("name", choices=sorted(SUITES), metavar="NAME")
    _cli.action(actions, "reference_args", "write tests/captures/reference_args.tsv")
    args = parser.parse_args(argv)
    if args.action == "reference_args":
        version = excel_version()
        rows = []
        for template in REFERENCE_ARGS:
            for form in REFERENCE_FORMS:
                formula = template.replace("{}", form)
                rows.append(f"{formula}\t{'opens' if opens(formula) else 'refused'}")
                print(rows[-1], flush=True)
        header = [
            "# formulas at an argument taking a reference (capture/refusal_probe.py)",
            f"# excel: {version} for Mac, locale en_US",
            edition_line(),
            "# columns: formula, opens or refused",
        ]
        (CAPTURES / "reference_args.tsv").write_text("\n".join([*header, *rows]) + "\n")
        return
    if args.action == "suite":
        formulas = [case.formula for case in SUITES[args.name]]
    else:
        formulas = args.formulas
    for formula in formulas:
        print(f"{'opens' if opens(formula) else 'refused'}\t{formula}", flush=True)


if __name__ == "__main__":
    main()
