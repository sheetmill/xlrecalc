"""Which cells Excel marks ``ca``/``aca`` around dynamic arrays; whether ``NOW()`` is one moment.

    uv run python -m capture.clock_marks_probe run

Non-interactive. openpyxl writes the workbook: on sheet ``probe``, B1 ``SEQUENCE(3)`` as a dynamic
array (it spills), C1 ``SEQUENCE(3)`` blocked by the number 5 in C3 (``#SPILL!``), G1
``FILTER(1,FALSE)`` as a dynamic array (``#CALC!``), D1 ``=B1``, E1 ``=C1``, H1 ``=G1`` and the
control F1 ``=1+1``; and ``NOW()`` in A1:A200 and in A1:A50 of sheet ``other``. Excel opens it
(``fullCalcOnLoad``, so every formula is computed), and saves a copy. From the copy: each cell's
``t``, ``vm`` and its formula's ``ca``/``aca`` marks, and how many distinct moments the 250
``NOW()`` cells hold, with their spread in seconds. Writes ``tests/captures/clock_marks.tsv``;
``capture/job.py`` writes and reads its Windows job.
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
NAME = "clock_marks"
MARKED = ("B1", "C1", "D1", "E1", "F1", "G1", "H1")
HEADER = "# columns: kind, cells, what the saved copy holds"


def build(path: Path) -> None:
    """The workbook, before Excel computes and saves it."""
    import openpyxl

    from capture.array_probe import add_dynamic

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "probe"
    for ref in ("B1", "C1", "G1"):
        ws[ref] = "=0"  # placeholders, replaced by the dynamic-array formulas
    ws["C3"] = 5.0
    ws["D1"], ws["E1"], ws["H1"], ws["F1"] = "=B1", "=C1", "=G1", "=1+1"
    for r in range(1, 201):
        ws[f"A{r}"] = "=NOW()"
    other = wb.create_sheet("other")
    for r in range(1, 51):
        other[f"A{r}"] = "=NOW()"
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.xlsx"
        wb.save(raw)
        add_dynamic(
            raw,
            [
                ("dynamic", "B1", "_xlfn.SEQUENCE(3)"),
                ("dynamic", "C1", "_xlfn.SEQUENCE(3)"),
                ("dynamic", "G1", "_xlfn._xlws.FILTER(1,FALSE)"),
            ],
        )
        path.write_bytes(raw.read_bytes())


def _cells(xml: str) -> dict[str, tuple[str, str]]:
    """Each cell's opening attributes and its body."""
    return {m[1]: (m[2], m[3]) for m in re.finditer(r'<c r="([A-Z]+\d+)"([^>]*)>(.*?)</c>', xml)}


def rows(copy: Path) -> list[str]:
    """The marks of each cell around the arrays, then the moments of the NOW() cells."""
    with zipfile.ZipFile(copy) as z:
        probe = _cells(z.read("xl/worksheets/sheet1.xml").decode("utf-8"))
        other = _cells(z.read("xl/worksheets/sheet2.xml").decode("utf-8"))
    lines = []
    for ref in MARKED:
        attrs, body = probe.get(ref, ("", ""))
        f = re.search(r"<f([^>]*)>", body)
        marks = [
            f"t={_attr(attrs, 't') or '-'}",
            f"vm={'yes' if _attr(attrs, 'vm') else 'no'}",
            f"ca={(_attr(f[1], 'ca') if f else None) or '-'}",
            f"aca={(_attr(f[1], 'aca') if f else None) or '-'}",
        ]
        lines.append("\t".join(["marks", ref, " ".join(marks)]))
    moments = []
    for cells, count in ((probe, 200), (other, 50)):
        for r in range(1, count + 1):
            v = re.search(r"<v>([^<]*)</v>", cells.get(f"A{r}", ("", ""))[1])
            moments.append(float(v[1]) if v else None)
    found = [m for m in moments if m is not None]
    spread = (max(found) - min(found)) * 86400 if found else 0.0
    lines.append(
        "\t".join(
            [
                "now",
                "probe!A1:A200 other!A1:A50",
                f"{len(found)} values, {len(set(found))} distinct, spread {spread:.6f} s",
            ]
        )
    )
    return lines


def _attr(attrs: str, name: str) -> str | None:
    m = re.search(rf'\b{name}="([^"]*)"', attrs)
    return m[1] if m else None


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
        "# generator: capture/clock_marks_probe.py",
        "# method: Excel opens the workbook (fullCalcOnLoad), computes it and saves a copy; the",
        "#   marks and the NOW() values from the copy's XML",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text(
        "\n".join([*header, *rows(copy)]) + "\n", encoding="utf-8"
    )
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line (``run`` drives Excel), then run."""
    _cli.run_only("capture.clock_marks_probe", __doc__, argv, _run)


if __name__ == "__main__":
    main()
