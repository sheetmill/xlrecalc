"""Functions Excel does not know, in a file another program wrote (no ``<fileVersion>``).

    uv run python -m capture.unknown_names_probe run

Non-interactive. openpyxl writes the workbook (it writes no ``<fileVersion>``, so the file is not
one Excel saved): in column A of sheet ``probe``, the formulas of ``FORMULAS``, among them the form
another spreadsheet program writes for a function it cannot export,
``IFERROR(__xludf.DUMMYFUNCTION("..."),fallback)``, each cached with a value Excel would not
compute (``"cached"``), and a formula reading one of them. Excel opens it (``fullCalcOnLoad``),
computes it and saves a copy; each formula's text, type and value are read from the copy.
Writes ``tests/captures/unknown_names.tsv``; ``capture/job.py`` writes and reads its Windows job.
"""

from __future__ import annotations

import datetime as dt
import re
import sys
import tempfile
import zipfile
from pathlib import Path

from capture import _cli

HERE = Path(__file__).resolve().parent
NAME = "unknown_names"
HEADER = "# columns: kind, cell, formula written, formula saved, type, value (Python repr)"
FORMULAS = (
    'IFERROR(__xludf.DUMMYFUNCTION("TEXTJOIN("", "",TRUE,B1:B3)"),"a, b")',
    'IFERROR(__xludf.DUMMYFUNCTION("SUM(1,2)"),3)',
    'IFERROR(__xludf.DUMMYFUNCTION("SUM(1,2)"),1/0)',
    'IFERROR(__xludf.DUMMYFUNCTION("x"),B1)',
    '__xludf.DUMMYFUNCTION("x")',
    'ISERROR(__xludf.DUMMYFUNCTION("x"))',
    'ERROR.TYPE(__xludf.DUMMYFUNCTION("x"))',
    'ISNA(__xludf.DUMMYFUNCTION("x"))',
    "_xludf.UNKNOWNFN(1)",
    'IFERROR(_xludf.STDEV.S(1,2),"f")',
    "ERROR.TYPE(NONEXISTENT.FUNCTION(1))",
    "IFERROR(NONEXISTENT.FUNCTION(1),7)",
    'A1&"!"',
)


def build(path: Path) -> None:
    """The workbook, each formula cached as ``"cached"``, before Excel computes it."""
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "probe"
    for r, text in enumerate(("a", "b", "c"), 1):
        ws[f"B{r}"] = text
    for r, formula in enumerate(FORMULAS, 1):
        ws[f"A{r}"] = "=" + formula
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.xlsx"
        wb.save(raw)
        with zipfile.ZipFile(raw) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        xml = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
        xml, n = re.subn(
            r'(<c r="A\d+")([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?</c>',
            r'\1 t="str"><f>\3</f><v>cached</v></c>',
            xml,
        )
        assert n == len(FORMULAS), n
        parts["xl/worksheets/sheet1.xml"] = xml.encode("utf-8")
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in parts.items():
                z.writestr(name, data)


def rows(copy: Path) -> list[str]:
    """Each formula cell of the copy: the formula Excel saved, its type and value."""
    import html

    with zipfile.ZipFile(copy) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
    cells = {m[1]: (m[2], m[3]) for m in re.finditer(r'<c r="([A-Z]+\d+)"([^>]*)>(.*?)</c>', xml)}
    lines = []
    for r, formula in enumerate(FORMULAS, 1):
        attrs, body = cells.get(f"A{r}", ("", ""))
        kind = re.search(r'\bt="([^"]*)"', attrs)
        t = kind[1] if kind else "n"
        f = re.search(r"<f[^>]*>(.*?)</f>", body)
        v = re.search(r"<v>([^<]*)</v>", body)
        raw = html.unescape(v[1]) if v else ""
        value: object = float(raw) if t == "n" and raw else raw == "1" if t == "b" else raw
        saved = html.unescape(f[1]) if f else None
        lines.append("\t".join(["cell", f"A{r}", repr(formula), repr(saved), t, repr(value)]))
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
        "# generator: capture/unknown_names_probe.py",
        "# method: Excel opens the workbook (fullCalcOnLoad), computes it and saves a copy; each",
        "#   formula's saved text, type and value from the copy's XML",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text(
        "\n".join([*header, *rows(copy)]) + "\n", encoding="utf-8"
    )
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line (``run`` drives Excel), then run."""
    _cli.run_only("capture.unknown_names_probe", __doc__, argv, _run)


if __name__ == "__main__":
    main()
