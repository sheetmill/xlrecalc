"""Errors of one text and two ``ERROR.TYPE`` numbers: does Excel keep them apart?

    uv run python -m capture.error_pairs_probe run

Non-interactive. A file holds an error as ``#VALUE!`` with a rich value of type ``_error`` whose
``errorType`` names the error; some name a pair other than the usual one for the text (xlio's
captures ``errors`` and ``error_kinds``: ``errorType`` 14 is ``#CALC!`` with ``ERROR.TYPE`` 15,
13 the usual ``#CALC!`` 14; 18 is ``#UNKNOWN!`` 19, 11 the usual 12; 1 is ``#VALUE!`` 1, where
the usual ``#VALUE!`` is 3). Sheet ``Data``: A1 ``#CALC!`` 15, A2 ``FILTER(1,FALSE)`` (a
computed ``#CALC!`` 14), A3 ``#CALC!`` 14 as a value; B1 ``#UNKNOWN!`` 19, B2 ``#UNKNOWN!`` 12;
C1 ``#VALUE!`` 1, C2 a plain ``#VALUE!``. Sheet ``R``: each cell, its ``ERROR.TYPE``; ``UNIQUE``
of each pair (its rows, the ``ERROR.TYPE`` of each element, and its rows with
``exactly_once``); ``COUNTIF`` of each cell of a pair with the other as the criterion. Excel
calculates and saves a copy, from which each value is read (a rich error as its error). Writes
``tests/captures/error_pairs.tsv``; ``capture/job.py`` writes and reads its Windows job.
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
NAME = "error_pairs"
RICH = {"A1": 14, "A3": 13, "B1": 18, "B2": 11, "C1": 1}
"""The cells a rich value makes an error, with the ``errorType`` of each."""
CELLS = ("A1", "A2", "A3", "B1", "B2", "C1", "C2")
PAIRS = (("A1", "A2"), ("A2", "A3"), ("A1", "A3"), ("B1", "B2"), ("C1", "C2"))
RANGES = ("A1:A2", "A2:A3", "A1:A3", "B1:B2", "C1:C2")
FORMULAS = [
    *(f"ERROR.TYPE(Data!{c})" for c in CELLS),
    *(f"ISERROR(Data!{c})" for c in CELLS),
    *(
        f
        for r in RANGES
        for f in (
            f"ROWS(_xlfn.UNIQUE(Data!{r}))",
            f"ERROR.TYPE(INDEX(_xlfn.UNIQUE(Data!{r}),1))",
            f"ERROR.TYPE(INDEX(_xlfn.UNIQUE(Data!{r}),2))",
            f"ROWS(_xlfn.UNIQUE(Data!{r},,TRUE))",
        )
    ),
    *(f"COUNTIF(Data!{a},Data!{b})" for p in PAIRS for a, b in (p, p[::-1])),
    "COUNTIF(Data!A1:A3,Data!A1)",
    "COUNTIF(Data!A1:A3,Data!A2)",
]
HEADER = "# columns: row, formula, type, value (Python repr)"

RD = "http://schemas.microsoft.com/office/2017/06/relationships/"
METADATA = (
    '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    'xmlns:xlrd="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata">'
    '<metadataTypes count="1"><metadataType name="XLRICHVALUE" minSupportedVersion="120000" '
    'copy="1" pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" '
    'clearFormats="1" clearComments="1" assign="1" coerce="1"/></metadataTypes>'
    '<futureMetadata name="XLRICHVALUE" count="{n}">{bks}</futureMetadata>'
    '<valueMetadata count="{n}">{rcs}</valueMetadata></metadata>'
)
FUTURE = (
    '<bk><extLst><ext uri="{{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}}"><xlrd:rvb i="{i}"/></ext>'
    "</extLst></bk>"
)
VALUES = (
    '<rvData xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" '
    'count="{n}">{rvs}</rvData>'
)
STRUCTURES = (
    '<rvStructures xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata" '
    'count="1"><s t="_error"><k n="errorType" t="i"/><k n="subType" t="i"/></s></rvStructures>'
)
RELS = (
    '<Relationship Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/'
    'sheetMetadata" Target="metadata.xml" Id="rId90" />'
    f'<Relationship Type="{RD}rdRichValue" Target="richData/rdrichvalue.xml" Id="rId91" />'
    f'<Relationship Type="{RD}rdRichValueStructure" Target="richData/rdrichvaluestructure.xml" '
    'Id="rId92" /></Relationships>'
)
TYPES = (
    '<Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-'
    'officedocument.spreadsheetml.sheetMetadata+xml" />'
    '<Override PartName="/xl/richData/rdrichvalue.xml" '
    'ContentType="application/vnd.ms-excel.rdrichvalue+xml" />'
    '<Override PartName="/xl/richData/rdrichvaluestructure.xml" '
    'ContentType="application/vnd.ms-excel.rdrichvaluestructure+xml" /></Types>'
)


def build(path: Path) -> None:
    """The workbook: the error cells, each rich one a placeholder number first, and the formulas."""
    wb = openpyxl.Workbook()
    data = wb.active
    data.title = "Data"
    for k, ref in enumerate(RICH, 1):
        data[ref] = float(900 + k)  # replaced by the rich error below
    data["A2"] = "=_xlfn._xlws.FILTER(1,FALSE)"
    data["C2"] = "#VALUE!"
    data["C2"].data_type = "e"
    results = wb.create_sheet("R")
    for k, formula in enumerate(FORMULAS, 1):
        results.cell(k, 1, "=" + formula)
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.xlsx"
        wb.save(raw)
        _rich(raw, path)


def _rich(raw: Path, path: Path) -> None:
    """``raw`` with each placeholder made ``#VALUE!`` with its rich value, as ``path``."""
    rich_errors(raw, path, RICH)


def rich_errors(raw: Path, path: Path, cells: dict[str, int | tuple[int, int]]) -> None:
    """``raw`` as ``path``, each of ``cells`` an error rich value.

    ``cells`` maps a ref to its ``errorType``, or to ``(errorType, subType)`` (``subType`` 0
    otherwise). ``raw``'s first sheet holds the placeholder ``900 + k`` at the ``k``-th cell
    (from 1), which becomes ``#VALUE!`` with ``vm="k"``, the ``k``-th ``_error`` record.
    """
    kinds = [t if isinstance(t, tuple) else (t, 0) for t in cells.values()]
    n = len(cells)
    parts = {
        "xl/metadata.xml": METADATA.format(
            n=n,
            bks="".join(FUTURE.format(i=i) for i in range(n)),
            rcs="".join(f'<bk><rc t="1" v="{i}"/></bk>' for i in range(n)),
        ),
        "xl/richData/rdrichvalue.xml": VALUES.format(
            n=n, rvs="".join(f'<rv s="0"><v>{t}</v><v>{sub}</v></rv>' for t, sub in kinds)
        ),
        "xl/richData/rdrichvaluestructure.xml": STRUCTURES,
    }
    with zipfile.ZipFile(raw) as source, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as out:
        for info in source.infolist():
            text = source.read(info.filename).decode("utf-8")
            if info.filename == "xl/worksheets/sheet1.xml":
                for k, ref in enumerate(cells, 1):
                    old = f'<c r="{ref}" t="n"><v>{900 + k}</v></c>'
                    assert text.count(old) == 1, old
                    text = text.replace(old, f'<c r="{ref}" t="e" vm="{k}"><v>#VALUE!</v></c>')
            elif info.filename == "xl/_rels/workbook.xml.rels":
                assert text.count("</Relationships>") == 1
                text = text.replace("</Relationships>", RELS)
            elif info.filename == "[Content_Types].xml":
                assert text.count("</Types>") == 1
                text = text.replace("</Types>", TYPES)
            out.writestr(info, text.encode("utf-8"))
        for name, text in parts.items():
            out.writestr(name, text.encode("utf-8"))


def rows(copy: Path, formulas: list[str] | None = None) -> list[str]:
    """One line per formula (``FORMULAS`` by default): its number, formula, type and value in
    the saved copy."""
    formulas = FORMULAS if formulas is None else formulas
    with Book(copy) as book:
        cells = {c.row: c for c in book.cells("R") if c.column == 1}
        rich = book.value_errors
    lines = []
    for k, formula in enumerate(formulas, 1):
        c = cells.get(k)
        value = c.value if c else None
        if c is not None and c.type == "e" and c.vm is not None:
            value = rich.get(c.vm, value)  # Excel saves a newer error as #VALUE! with a rich value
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
        "# generator: capture/error_pairs_probe.py",
        "# method: errors of one text and two ERROR.TYPE numbers, made from rich values; Excel",
        "#   calculates and saves a copy; value and type from the copy",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text(
        "\n".join([*header, *rows(copy)]) + "\n", encoding="utf-8"
    )
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line (``run`` drives Excel), then run."""
    _cli.run_only("capture.error_pairs_probe", __doc__, argv, _run)


if __name__ == "__main__":
    main()
