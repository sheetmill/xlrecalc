"""Copies, moves and structural edits whose saved form Excel decides: capture ``structure_paste``.

    uv run python -m capture.structure_paste_probe run          # Excel for Mac: every edit
    uv run python -m capture.structure_paste_probe base OUT     # write the base workbook only
    uv run python -m capture.structure_paste_probe job JOB OUT  # Windows: write the job
    uv run python -m capture.structure_paste_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. The base (``build``): on sheet ``S``, numbers in A1:A30, a legacy array formula
at E1:E3, merges H1:I2 (text and a fill), M5:N6 (empty, a fill) and P5:Q6 (a number and a fill);
runs of formulas the same in R1C1 form, written one by one: B21:B26 down a column, C30:H30 along
a row, J21:K23 as a block, M21:M22 as a pair, O21:O25 with a different one at O23 and Q21:Q23
with absolute references, and R21 alone; numbers stored as text ignored over ``A12:A14
C16:D18``; a chart with two series (titles F20 and G20, categories E21:E25); X60:Y60 alone on
their row. On ``T``, a chart with one series reading ``U`` and one reading ``S``; ``U`` holds
the data that series reads.

Each edit (``EDITS``) is made on a fresh open of the base: copies, moves and the sheet's copy by
``capture/structure_copy.applescript``, the other edits by ``capture/structure_edit.applescript``;
on Windows by the job format's ``copy_range``, ``cut_range``, ``copy_sheet``, ``insert``,
``delete`` and ``delete_sheet``. Each saved copy is recorded by ``items``: every cell record
(style, type, value, formula with its attributes), row record, dimension, merge and ignored
error range in the order the file lists them, and each chart series' parts as written. The
unedited save is kept, stripped (``capture/strip.py``), as
``tests/captures/structure_paste_base.xlsx`` (Windows: ``tests/captures/windows/``), the base the
tests edit. Writes ``tests/captures/structure_paste.tsv``.
"""

from __future__ import annotations

import datetime as dt
import re
import shutil
import sys
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import NamedTuple

from capture import _cli
from capture.structure_probe import _attrs, _cell_text, _rels, _unescape

NAME = "structure_paste"


class Edit(NamedTuple):
    id: str
    op: str  # copy, cut, copy_sheet, or an edit structure_edit.applescript knows
    sheet: str
    source: str  # the range copied or moved, or the structural edit's target
    to_sheet: str
    to: str
    question: str


EDITS: tuple[Edit, ...] = (
    Edit("none", "none", "S", "-", "S", "-", "the base as Excel saves it, unedited"),
    # copies of part of a legacy array and of a merge
    Edit("c_array_part", "copy", "S", "E2", "S", "G40", "a legacy array's second cell copied"),
    Edit("c_array_first", "copy", "S", "E1", "S", "G41", "a legacy array's first cell copied"),
    Edit("c_array_two", "copy", "S", "E2:E3", "S", "G43", "two cells of a legacy array copied"),
    Edit("c_covered", "copy", "S", "I2", "S", "G45", "a cell a merge covers, onto an empty cell"),
    Edit("c_covered_over", "copy", "S", "I2", "S", "A10", "the same onto a number"),
    Edit("c_merge_half", "copy", "S", "H1:H2", "S", "G47", "half of a merge copied"),
    # moves into and out of merges, and rows a move empties
    Edit("m_into_merge", "cut", "S", "A1:A2", "S", "N5", "moved onto part of an empty merge"),
    Edit("m_into_value", "cut", "S", "A3", "S", "Q6", "moved onto part of a merge with a value"),
    Edit("m_merge_half", "cut", "S", "H1:H2", "S", "G50", "half of a merge moved"),
    Edit("m_row", "cut", "S", "4:4", "S", "A70", "a whole row moved"),
    Edit("m_cells_row", "cut", "S", "X60:Y60", "S", "X62", "a row's only cells moved"),
    # formulas the same in R1C1 form
    Edit("c_run", "copy", "S", "B21:B26", "S", "D90", "a column of like formulas copied"),
    Edit("s_copy", "copy_sheet", "S", "-", "S", "after", "the sheet copied after itself"),
    # chart series
    Edit("del_col_f", "delete_left", "S", "F:F", "S", "-", "the column of a series' title deleted"),
    Edit("del_sheet_u", "delete_sheet", "U", "-", "U", "-", "the sheet a series reads deleted"),
    # ignored errors' ranges split by an edit
    Edit("ign_right", "insert_right", "S", "A12:A13", "S", "-", "a range's first cells right"),
    Edit("ign_right_mid", "insert_right", "S", "A13:A13", "S", "-", "a range's middle cell right"),
    Edit("ign_down_2d", "insert_down", "S", "17:17", "S", "-", "a row inserted inside a block"),
    Edit("ign_right_2d", "insert_right", "S", "D:D", "S", "-", "a column inserted in a block"),
    Edit("ign_up_mid", "delete_up", "S", "A13:A13", "S", "-", "a range's middle cell deleted up"),
    Edit("ign_up_rows", "delete_up", "S", "17:17", "S", "-", "a block's middle row deleted"),
    Edit("ign_left_mid", "delete_left", "S", "C17:C17", "S", "-", "a block's cell deleted left"),
)
SHEETS = ("S", "T", "U")


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import openpyxl
    from openpyxl.chart import BarChart, Reference, Series
    from openpyxl.chart.data_source import StrRef
    from openpyxl.chart.series import SeriesLabel
    from openpyxl.styles import PatternFill
    from openpyxl.worksheet.formula import ArrayFormula

    wb = openpyxl.Workbook()
    s = wb.active
    s.title = "S"
    t, u = wb.create_sheet("T"), wb.create_sheet("U")
    fill = PatternFill("solid", fgColor="FFFFCC00")
    for r in range(1, 31):
        s.cell(r, 1, float(r))
    s["E1"] = ArrayFormula("E1:E3", "=A1:A3*10")
    s["H1"] = "m"
    s["P5"] = 55.0
    for area in ("H1:I2", "M5:N6", "P5:Q6"):
        s.merge_cells(area)
        for row in s[area]:
            for c in row:
                c.fill = fill
    for r in range(21, 27):
        s.cell(r, 2, f"=A{r}*2")
    for c in range(3, 9):
        s.cell(29, c, float(c))
        letter = s.cell(29, c).column_letter
        s.cell(30, c, f"={letter}29+1")
    s["J20"], s["K20"] = 100.0, 200.0
    for r in range(21, 24):
        for letter in ("J", "K"):
            s[f"{letter}{r}"] = f"=$A{r}+{letter}$20"
    s["M21"], s["M22"] = "=A21+100", "=A22+100"
    for r in range(21, 26):
        s[f"O{r}"] = f"=A{r}+2" if r == 23 else f"=A{r}+1"
    for r in range(21, 24):
        s[f"Q{r}"] = "=$A$1*2"
    s["R21"] = "=A21*5"
    s["F20"], s["G20"] = "first", "second"
    for k, r in enumerate(range(21, 26)):
        s[f"E{r}"] = f"item {k + 1}"
        s[f"F{r}"] = float(10 * (k + 1))
        s[f"G{r}"] = float(7 * (k + 1))
    s["X60"], s["Y60"] = 1.0, 2.0
    u["A1"], u["B1"] = "u", "from u"
    for r in range(2, 5):
        u[f"A{r}"] = f"u{r}"
        u[f"B{r}"] = float(r * 3)

    def series(values: str, title: str, categories: str) -> Series:
        sheet = s if values.startswith("S!") else u
        ref = Reference(sheet, range_string=values)
        made = Series(ref)
        made.tx = SeriesLabel(strRef=StrRef(title))
        made.cat = None
        from openpyxl.chart.data_source import AxDataSource

        made.cat = AxDataSource(strRef=StrRef(categories))
        return made

    chart = BarChart()
    chart.series.append(series("S!$F$21:$F$25", "S!$F$20", "S!$E$21:$E$25"))
    chart.series.append(series("S!$G$21:$G$25", "S!$G$20", "S!$E$21:$E$25"))
    s.add_chart(chart, "T40")
    other = BarChart()
    other.series.append(series("U!$B$2:$B$4", "U!$B$1", "U!$A$2:$A$4"))
    other.series.append(series("S!$G$21:$G$25", "S!$G$20", "S!$E$21:$E$25"))
    t.add_chart(other, "B2")
    wb.save(path)
    _ignored(path)


def _ignored(path: Path) -> None:
    """The ignored errors written into S's XML (openpyxl writes none)."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    name = "xl/worksheets/sheet1.xml"
    xml = parts[name].decode("utf-8")
    piece = (
        '<ignoredErrors><ignoredError sqref="A12:A14 C16:D18" numberStoredAsText="1"/>'
        "</ignoredErrors>"
    )
    m = re.search(r"<drawing\b", xml)
    assert m is not None
    parts[name] = (xml[: m.start()] + piece + xml[m.start() :]).encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


_CELL = re.compile(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
_PLACE = re.compile(r"[A-Z]+\d+")


def items(path: Path) -> list[tuple[str, str, str, str]]:
    """What a saved copy holds that the edits decide: (kind, sheet, key, value) in file order."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    strings: list[str] = []
    if "xl/sharedStrings.xml" in parts:
        for si in re.findall(r"<si>(.*?)</si>", parts["xl/sharedStrings.xml"].decode(), re.S):
            strings.append(_unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))))
    formats = _formats(parts.get("xl/styles.xml", b"").decode("utf-8"))
    out: list[tuple[str, str, str, str]] = []
    sheets = [_attrs(m.group(1)) for m in re.finditer(r"<sheet\b([^>]*)/>", book)]
    out.append(("sheets", "-", "order", ",".join(a["name"] for a in sheets)))
    for a in sheets:
        name, part = a["name"], rels[a["id"]]
        xml = parts[part].decode()
        dim = re.search(r'<dimension ref="([^"]*)"', xml)
        out.append(("dimension", name, "-", dim.group(1) if dim else ""))
        for r in re.finditer(r"<row\b([^>]*?)(/?)>", xml):
            ra = _attrs(r.group(1))
            rest = ",".join(f"{k}={v}" for k, v in ra.items() if k not in ("r", "spans"))
            out.append(("row", name, ra.get("r", "?"), rest))
        for c in _CELL.finditer(xml):
            ca = _attrs(c.group(2))
            body = c.group(3) or ""
            v = re.search(r"<v>(.*?)</v>", body, re.S)
            inline = re.search(r"<is>.*?<t[^>]*>(.*?)</t>", body, re.S)
            value = _unescape(v.group(1)) if v else (_unescape(inline.group(1)) if inline else "")
            if ca.get("t") == "s" and value:
                value = strings[int(value)]
            f = re.search(r"<f\b([^>]*?)(?:/>|>(.*?)</f>)", body, re.S)
            formula = ""
            if f is not None:
                fa = _attrs(f.group(1))
                key = ",".join(f"{k}={fa[k]}" for k in ("t", "ref", "si") if k in fa)
                formula = f"{key}|{_unescape(f.group(2) or '')}"
            extra = ",".join(f"{k}={ca[k]}" for k in ("cm", "vm") if k in ca)
            out.append(
                ("cell", name, c.group(1),
                 f"{formats[int(ca.get('s', '0'))]}|t={ca.get('t', 'n')}|{value}|{formula}|{extra}")
            )  # fmt: skip
        merges = re.findall(r'<mergeCell ref="([^"]*)"', xml)
        out.append(("merges", name, "-", " ".join(merges)))
        for k, m in enumerate(re.finditer(r"<ignoredError\b([^>]*?)/>", xml), 1):
            ia = _attrs(m.group(1))
            kinds = ",".join(sorted(x for x in ia if x != "sqref"))
            out.append(("ignored", name, str(k), f"{ia.get('sqref', '')}|{kinds}"))
        sheet_rels = _rels(parts, part)
        for d in re.finditer(r'<(?:\w+:)?drawing\b[^>]*\br:id="([^"]*)"', xml):
            drawing_part = sheet_rels[d.group(1)]
            drels = _rels(parts, drawing_part)
            charts = re.findall(
                r'<(?:\w+:)?chart\b[^>]*r:id="([^"]*)"', parts[drawing_part].decode()
            )
            for k, rid in enumerate(charts, 1):
                chart = parts[drels[rid]].decode()
                for j, ser in enumerate(
                    re.findall(r"<(?:c:)?ser>(.*?)</(?:c:)?ser>", chart, re.S), 1
                ):
                    out.append(("series", name, f"{k}.{j}", _series(ser)))
    return out


def _formats(styles: str) -> list[str]:
    """Each cell format as what it applies, not its index (which differs between saves): its
    number format, font, fill, border and alignment where they differ from the first format's,
    as the styles part writes them, or ``-`` for none."""

    def listed(tag: str, inner: str) -> list[str]:
        block = re.search(rf"<{tag}\b[^>]*>(.*?)</{tag}>", styles, re.S)
        found = re.findall(
            rf"<{inner}\b[^>]*?(?:/>|>.*?</{inner}>)", block.group(1) if block else "", re.S
        )
        return [re.sub(r"\s+", " ", x) for x in found]

    fonts, fills = listed("fonts", "font"), listed("fills", "fill")
    borders = listed("borders", "border")
    parts = []
    for xf in listed("cellXfs", "xf"):
        a = _attrs(xf)
        align = re.search(r"<alignment\b[^>]*/>", xf)
        parts.append(
            {
                "fmt": a.get("numFmtId", "0"),
                "font": fonts[int(a.get("fontId", "0"))],
                "fill": fills[int(a.get("fillId", "0"))],
                "border": borders[int(a.get("borderId", "0"))],
                "align": align.group(0) if align else "",
            }
        )
    first = parts[0] if parts else {}
    return [";".join(f"{k}={v}" for k, v in p.items() if v != first.get(k)) or "-" for p in parts]


def _series(ser: str) -> str:
    """A series' title, categories and values as written: each part's form, formula and cache."""
    pieces = []
    for part in ("tx", "cat", "val"):
        m = re.search(rf"<(?:c:)?{part}>(.*?)</(?:c:)?{part}>", ser, re.S)
        if m is None:
            pieces.append(f"{part}:-")
            continue
        body = m.group(1)
        form = re.match(r"\s*<(?:c:)?(\w+)", body)
        f = re.search(r"<(?:c:)?f>(.*?)</(?:c:)?f>", body, re.S)
        cached = [_unescape(x) for x in re.findall(r"<(?:c:)?v>(.*?)</(?:c:)?v>", body, re.S)]
        text = f"{part}:{form.group(1) if form else '?'}"
        text += f"={_unescape(f.group(1))}" if f else ""
        pieces.append(f"{text}[{','.join(cached)}]")
    return " ".join(pieces)


def _source(edit: Edit) -> str:
    """The source as the job format takes it: whole rows as their cells."""
    if re.fullmatch(r"\d+:\d+", edit.source):
        first, last = edit.source.split(":")
        return f"A{first}:XFD{last}"
    return edit.source


_SHIFTS = {"insert_down": "down", "insert_right": "right", "delete_up": "up", "delete_left": "left"}


def _step(edit: Edit) -> dict[str, object] | None:
    """The job step making ``edit``."""
    if edit.op == "none":
        return None
    if edit.op in ("copy", "cut"):
        return {
            "op": f"{edit.op}_range",
            "range": f"{edit.sheet}!{_source(edit)}",
            "destination": f"{edit.to_sheet}!{edit.to}",
        }
    if edit.op == "copy_sheet":
        return {"op": "copy_sheet", "sheet": edit.sheet, edit.to: edit.to_sheet}
    if edit.op == "delete_sheet":
        return {"op": "delete_sheet", "sheet": edit.sheet}
    if edit.op == "rename":
        return {"op": "rename_sheet", "sheet": edit.sheet, "name": edit.source}
    op = "insert" if edit.op.startswith("insert") else "delete"
    return {"op": op, "range": f"{edit.sheet}!{edit.source}", "shift": _SHIFTS[edit.op]}


def _header_edits(edits: tuple[Edit, ...]) -> list[str]:
    return [
        f"# edit: {e.id}\t{e.op}\t{e.sheet}\t{e.source}\t{e.to_sheet}\t{e.to}\t{e.question}"
        for e in edits
    ]


COLUMNS = [
    "# columns: edit, kind, sheet, key, value; kind result: saved and the sheets in order, or",
    "#   refused with Excel's error number and message; the other kinds in the order the file",
    "#   lists them: sheets, dimension, row (its attributes but r and spans), cell",
    "#   (format|t=type|value|formula's t,ref,si|its text|cm,vm; the format as what it applies",
    "#   beyond the first format, - for nothing), merges, ignored (sqref|kinds),",
    "#   series (chart.series: tx, cat and val, each form=formula[cached values])",
]


class Probe(NamedTuple):
    """A capture made as this module makes its own: its name, edits, base and recorder."""

    name: str
    edits: tuple[Edit, ...]
    build: Callable[[Path], None]
    items: Callable[[Path], list[tuple[str, str, str, str]]]
    generator: str
    purpose: str
    columns: list[str]


def _run(probe: Probe) -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.strip import strip
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    base = CONTAINER / f"xlrecalc_{probe.name}_base.xlsx"
    base.unlink(missing_ok=True)
    probe.build(base)
    version = excel_version()
    body: list[str] = []
    try:
        for edit in probe.edits:
            copy = CONTAINER / f"xlrecalc_{probe.name}_{edit.id}.xlsx"
            copy.unlink(missing_ok=True)
            if edit.op in ("copy", "cut", "copy_sheet"):
                args = (edit.op, edit.sheet, edit.source, edit.to_sheet, edit.to)
                out = osascript("structure_copy.applescript", str(base), str(copy), *args)
            else:
                args = (edit.op, edit.sheet, edit.source)
                out = osascript("structure_edit.applescript", str(base), str(copy), *args)
            fields = out.split(chr(31))
            text = " ".join(fields) if fields[0] != "saved" else "saved"
            body.append("\t".join([edit.id, "result", "-", "-", text]))
            print(edit.id, " ".join(fields), flush=True)
            if fields[0] == "saved":
                body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in probe.items(copy)]
                if edit.id == "none":
                    strip(copy, CAPTURES / f"{probe.name}_base.xlsx")
            copy.unlink(missing_ok=True)
    finally:
        base.unlink(missing_ok=True)
    header = [
        f"# suite: {probe.name}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        f"# generator: {probe.generator} (base: build; edits: EDITS; each made on a",
        "#   fresh open of the base by capture/structure_copy.applescript or",
        "#   capture/structure_edit.applescript, then saved as a copy)",
        *_header_edits(probe.edits),
        *probe.columns,
    ]
    path = CAPTURES / f"{probe.name}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def job(probe: Probe, job_id: str, out: Path) -> Path:
    """Windows: each edit on its own copy of the base, then saved as a copy."""
    import json
    import tempfile

    from capture.job import REQUIRES

    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / "base.xlsx"
        probe.build(base)
        for edit in probe.edits:
            file = f"{probe.name}_{edit.id}.xlsx"
            shutil.copyfile(base, folder / "files" / file)
            step = _step(edit)
            steps: list[dict[str, object]] = [{"op": "open"}, *([step] if step else [])]
            steps += [
                {"op": "save_as", "name": f"{edit.id}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            books.append({"file": file, "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlrecalc",
        "purpose": probe.purpose,
        "requires": REQUIRES,
        "limits": {"job_seconds": 3600, "step_seconds": 600},
        "audit": False,
        "workbooks": books,
    }
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def read(probe: Probe, job_dir: Path, result: Path) -> Path:
    """Windows: ``tests/captures/windows/structure_paste.tsv``, its base and the job beside it."""
    import hashlib
    import json

    from capture.pipeline import CAPTURES
    from capture.strip import strip

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    body: list[str] = []
    for edit, wb in zip(probe.edits, outcome["workbooks"], strict=True):
        steps = wb["steps"]
        made = steps[1] if _step(edit) is not None else {"status": "ok"}
        if made["status"] == "refused":
            error = made.get("error", {})
            text = f"refused {error.get('number')} {error.get('description')}"
            body.append("\t".join([edit.id, "result", "-", "-", text]))
            continue
        if any(s["status"] != "ok" for s in steps[:-1]):
            sys.exit(f"{edit.id}: {[s['status'] for s in steps]}")
        saved = result / "artifacts" / f"{edit.id}.saved.xlsx"
        body.append("\t".join([edit.id, "result", "-", "-", "saved"]))
        body += ["\t".join([edit.id, *map(_cell_text, r)]) for r in probe.items(saved)]
        if edit.id == "none":
            strip(saved, CAPTURES / "windows" / f"{probe.name}_base.xlsx")
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {probe.name}",
        f"# generator: {probe.generator} (job: each edit on a copy of the base)",
        f"# method: the job beside this file ({probe.name}.job.json)",
        *_header_edits(probe.edits),
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        *probe.columns,
    ]
    path = CAPTURES / "windows" / f"{probe.name}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{probe.name}.job.json")
    return path


PASTE = Probe(
    NAME,
    EDITS,
    build,
    items,
    "capture/structure_paste_probe.py",
    f"probe {NAME}: each copy, move or structural edit made on a copy of one base",
    COLUMNS,
)


def main(argv: list[str] | None = None, probe: Probe = PASTE, doc: str | None = __doc__) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command(f"capture.{Path(probe.generator).stem}", doc)
    _cli.action(actions, "run", "Excel for Mac's capture")
    based = _cli.action(actions, "base", "write the base workbook only")
    based.add_argument("out", type=Path, metavar="OUT")
    jobs = _cli.action(actions, "job", "Windows: write the job")
    jobs.add_argument("job_id", metavar="JOB")
    jobs.add_argument("out", type=Path, metavar="OUT")
    reading = _cli.action(actions, "read", "Windows: the capture from the job's result")
    reading.add_argument("job_dir", type=Path, metavar="JOB_DIR")
    reading.add_argument("result", type=Path, metavar="RESULT")
    args = parser.parse_args(argv)
    if args.action == "run":
        _run(probe)
    elif args.action == "job":
        print(job(probe, args.job_id, args.out))
    elif args.action == "read":
        print(read(probe, args.job_dir, args.result))
    else:
        probe.build(args.out)


if __name__ == "__main__":
    main()
