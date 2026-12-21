"""What Excel reads from a cell a file stores as an ISO 8601 date (``t="d"``).

    uv run python -m capture.iso_dates_probe run
    uv run python -m capture.iso_dates_probe opens

Non-interactive. openpyxl writes the workbook, and each A cell of rows 1 to ``len(ACCEPTED)``
is rewritten in the sheet's XML as ``<c t="d"><v>TEXT</v></c>`` with a text of ``TEXTS``: dates
and times around Excel's first days (before 1900, its February 29, 1900), times alone, a zone or
offset, the grid's last day. Excel writes no such cell itself. Beside each, B is ``=A*1``, C
``=ISNUMBER(A)`` and D ``=ISTEXT(A)``. Excel opens it (``fullCalcOnLoad``), computes it and saves a
copy; from the copy, each A cell's type and value as Excel saved it, and B to D. A text that
makes Excel refuse the file (error -50 on the Mac), found by opening each alone (``opens``), is
listed in ``REFUSED``, left out of the workbook and recorded as refused. Writes
``tests/captures/iso_dates.tsv``; ``capture/job.py`` writes and reads its Windows job.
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
NAME = "iso_dates"
HEADER = "# columns: kind, cell, the text written or the formula, type, value (Python repr)"
TEXTS = (
    "2024-01-15",
    "2024-01-15T12:00:00",
    "2024-01-15T06:30:15.5",
    "2024-02-29",
    "1900-01-01",
    "1900-02-28",
    "1900-02-29",
    "1900-03-01",
    "1899-12-31",
    "1899-12-30",
    "1899-12-30T12:00:00",
    "1800-06-15",
    "0001-01-01",
    "9999-12-31",
    "9999-12-31T23:59:59",
    "1904-01-01",
    "12:00:00",
    "00:00:00",
    "2024-01-15T12:00:00Z",
    "2024-01-15T12:00:00+02:00",
)

REFUSED: tuple[str, ...] = ("2024-01-15T12:00:00+02:00",)
"""The texts of ``TEXTS`` that make Excel refuse the file, each opened alone (``opens``)."""
ACCEPTED = tuple(t for t in TEXTS if t not in REFUSED)


def build(path: Path, texts: tuple[str, ...] | None = None) -> None:
    """The workbook, before Excel computes and saves it (``texts``: ``ACCEPTED``'s by default)."""
    texts = ACCEPTED if texts is None else texts
    import openpyxl

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "probe"
    for r in range(1, len(texts) + 1):
        ws[f"A{r}"] = 0.0
        ws[f"B{r}"] = f"=A{r}*1"
        ws[f"C{r}"] = f"=ISNUMBER(A{r})"
        ws[f"D{r}"] = f"=ISTEXT(A{r})"
    with tempfile.TemporaryDirectory() as tmp:
        raw = Path(tmp) / "raw.xlsx"
        wb.save(raw)
        with zipfile.ZipFile(raw) as z:
            parts = {n: z.read(n) for n in z.namelist()}
        xml = parts["xl/worksheets/sheet1.xml"].decode("utf-8")
        for r, text in enumerate(texts, 1):
            xml, n = re.subn(
                rf'<c r="A{r}"[^>]*>(?:<v>[^<]*</v>)?</c>',
                f'<c r="A{r}" t="d"><v>{text}</v></c>',
                xml,
            )
            assert n == 1, r
        parts["xl/worksheets/sheet1.xml"] = xml.encode("utf-8")
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for name, data in parts.items():
                z.writestr(name, data)


def rows(copy: Path) -> list[str]:
    """Each A cell's type and value in the copy, then B, C and D of its row."""
    with zipfile.ZipFile(copy) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
        shared = _shared(z)
    cells = {
        m[1]: (m[2], m[3]) for m in re.finditer(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', xml)
    }
    lines = [f"refused\t{text!r}" for text in TEXTS if text not in ACCEPTED]
    for r, text in enumerate(ACCEPTED, 1):
        for col, shown in (
            ("A", text),
            ("B", f"A{r}*1"),
            ("C", f"ISNUMBER(A{r})"),
            ("D", f"ISTEXT(A{r})"),
        ):
            attrs, body = cells.get(f"{col}{r}", ("", ""))
            kind = re.search(r'\bt="([^"]*)"', attrs)
            t = kind[1] if kind else "n"
            v = re.search(r"<v>([^<]*)</v>", body or "")
            raw = v[1] if v else ""
            value: object = (
                float(raw)
                if t == "n" and raw
                else raw == "1"
                if t == "b"
                else shared[int(raw)]
                if t == "s"
                else raw
            )
            lines.append("\t".join(["cell", f"{col}{r}", repr(shown), t, repr(value)]))
    return lines


def _shared(z: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    xml = z.read("xl/sharedStrings.xml").decode("utf-8")
    return [
        "".join(re.findall(r"<t[^>]*>([^<]*)</t>", si)) for si in re.findall(r"<si>(.*?)</si>", xml)
    ]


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
        "# generator: capture/iso_dates_probe.py",
        "# method: Excel opens the workbook (fullCalcOnLoad), computes it and saves a copy; each",
        "#   cell's type and value from the copy's XML (a shared string as its text)",
        HEADER,
    ]
    (CAPTURES / f"{NAME}.tsv").write_text(
        "\n".join([*header, *rows(copy)]) + "\n", encoding="utf-8"
    )
    for p in (src, copy):
        p.unlink(missing_ok=True)


def _opens() -> None:
    """Open each text of ``TEXTS`` alone and print ``opens`` or ``refused``."""
    from capture.excel_watch import osascript_or_exit
    from capture.pipeline import CONTAINER

    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / f"xlrecalc_{NAME}_one.xlsx"
    copy = CONTAINER / f"xlrecalc_{NAME}_one_saved.xlsx"
    for text in TEXTS:
        for p in (src, copy):
            p.unlink(missing_ok=True)
        build(src, (text,))
        result = osascript_or_exit(
            str(HERE / "save_copy.applescript"), str(src), str(copy), seconds=90
        )
        if result.returncode and "-50" not in result.stderr:
            sys.exit(f"Excel failed otherwise on {text}: {result.stderr.strip()}")
        print(f"{'refused' if result.returncode else 'opens'}\t{text}", flush=True)
    for p in (src, copy):
        p.unlink(missing_ok=True)


def main(argv: list[str] | None = None) -> None:
    """Parse the command line (``run`` drives Excel, ``opens`` opens each text alone)."""
    parser, actions = _cli.command("capture.iso_dates_probe", __doc__)
    _cli.action(actions, "run", "capture with Excel")
    _cli.action(actions, "opens", "open each text alone")
    args = parser.parse_args(argv)
    (_opens if args.action == "opens" else _run)()


if __name__ == "__main__":
    main()
