"""Structured references as Excel computes and stores them: capture ``structured_refs``.

    uv run python -m capture.structured_refs_probe run          # Excel for Mac: the base's values
    uv run python -m capture.structured_refs_probe base OUT     # write the base workbook only
    uv run python -m capture.structured_refs_probe job JOB OUT  # Windows: write the job
    uv run python -m capture.structured_refs_probe read JOB_DIR RESULT  # Windows: the capture

Non-interactive. The base (``build``): on sheet ``Data``, the table ``Sales`` at B2:F8 (headers
Region, Amount, Qty, ``Unit Price`` and ``Odd'[#]``, five data rows, a total row whose cells hold
``SUBTOTAL`` formulas, ``Unit Price`` a calculated column), ``NoHead`` at H3:I6 without a header
row and ``One`` at K2:K3; on sheet ``Calc``, one formula a row (``FORMULAS``) reading the tables
in every form a file stores, and a defined name ``TotalAmt`` reading a column. This-row forms sit
beside the table's rows on both sheets, inside and outside them. Every formula is written in the
file form, without the dynamic-array mark, so Excel reads it as a legacy formula.

Excel for Mac opens the base and saves a copy (``capture/structure_edit.applescript``, edit
``none``); on Windows the job does so, and in two more copies enters ``TYPED`` formulas, once as a
person types them (``type_keys``: ``=`` typed, the rest pasted into the edit box, Enter) and once
through the object model (``set_text``, ``Range.Formula2``). Each saved copy is recorded by
``items``: every formula cell's stored formula with its attributes, type and value, and every
table's range, header and total rows and columns. Writes ``tests/captures/structured_refs.tsv``.
"""

from __future__ import annotations

import datetime as dt
import json
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path

from capture import _cli
from capture.structure_probe import _attrs, _cell_text, _rels, _unescape

NAME = "structured_refs"

# (id, formula as the file stores it), one a row on Calc from row 2
FORMULAS: tuple[tuple[str, str], ...] = (
    ("col_sum", "SUM(Sales[Amount])"),
    ("data_sum", "SUM(Sales[[#Data],[Amount]])"),
    ("all_counta", "COUNTA(Sales[[#All],[Amount]])"),
    ("header_cell", "Sales[[#Headers],[Amount]]"),
    ("totals_cell", "Sales[[#Totals],[Amount]]"),
    ("rows_all", "ROWS(Sales[#All])"),
    ("rows_data", "ROWS(Sales[#Data])"),
    ("rows_headers", "ROWS(Sales[#Headers])"),
    ("rows_totals", "ROWS(Sales[#Totals])"),
    ("cols_all", "COLUMNS(Sales[#All])"),
    ("rows_empty", "ROWS(Sales[])"),
    ("bare_sum", "SUM(Sales)"),
    ("bare_cols", "COLUMNS(Sales)"),
    ("range_sum", "SUM(Sales[[Amount]:[Qty]])"),
    ("range_all_cols", "COLUMNS(Sales[[#All],[Amount]:[Qty]])"),
    ("data_totals", "SUM(Sales[[#Data],[#Totals],[Amount]])"),
    ("headers_data", "COUNTA(Sales[[#Headers],[#Data],[Amount]])"),
    ("escaped", "SUM(Sales[Odd'''['#']])"),
    ("case", "SUM(sales[AMOUNT])"),
    ("nohead_headers", "NoHead[#Headers]"),
    ("nohead_rows", "ROWS(NoHead[#All])"),
    ("nohead_col", "SUM(NoHead[Column2])"),
    ("one_totals", "One[#Totals]"),
    ("one_col", "One[Only]"),
    ("name", "SUM(TotalAmt)"),
    ("indirect", 'SUM(INDIRECT("Sales[Amount]"))'),
    ("row_headers", "ROW(Sales[#Headers])"),
    ("index_headers", "INDEX(Sales[#Headers],1,2)"),
    ("legacy_column", "Sales[Amount]"),
    ("totals_range", "SUM(Sales[[#Totals],[Amount]:[Qty]])"),
    ("legacy_spaced", "Sales[Unit Price]"),
    ("spaced_sum", "SUM(Sales[Unit Price])"),
    ("counta_totals", "COUNTA(Sales[#Totals])"),
    ("calc_column", "SUM(Sales[[#Data],[Unit Price]])"),
)
# rows 2..10 beside the table on Data (N, O) and on Calc (D): header, data, totals, below
THIS_ROW = (
    ("N", "Sales[[#This Row],[Amount]]"),
    ("O", "SUM(Sales[[#This Row],[Amount]:[Qty]])"),
)
CALC_THIS_ROW = "Sales[[#This Row],[Amount]]"
# typed on Windows: (cell, the text typed after "=")
TYPED: tuple[tuple[str, str], ...] = (
    ("Calc!F2", "SUM(Sales[Amount])"),
    ("Calc!F3", "Sales[@Amount]"),
    ("Calc!F4", "Sales[[#Headers],[Amount]]"),
    ("Calc!F5", "SUM(sales[amount])"),
    ("Calc!F6", "SUM(Sales[[Amount]:[Qty]])"),
    ("Calc!F7", "SUM(Sales[Odd'''['#']])"),
    ("Calc!F8", "Sales[@[Unit Price]]"),
    ("Calc!F9", "ROWS(Sales[#Data])"),
    ("Calc!F10", "SUM(Sales)"),
    ("Calc!F11", "Sales[Amount]"),
    ("Data!E4", "[@Amount]*2"),
    ("Data!C8", "SUBTOTAL(109,[Amount])"),
)


def build(path: Path) -> None:
    """The base workbook (see the module docstring)."""
    import openpyxl
    from openpyxl.workbook.defined_name import DefinedName
    from openpyxl.worksheet.table import Table, TableColumn, TableFormula

    wb = openpyxl.Workbook()
    d = wb.active
    d.title = "Data"
    c = wb.create_sheet("Calc")
    heads = ("Region", "Amount", "Qty", "Unit Price", "Odd'[#]")
    for k, h in enumerate(heads):
        d.cell(2, 2 + k, h)
    unit = "Sales[[#This Row],[Amount]]/Sales[[#This Row],[Qty]]"
    for k in range(5):
        r = 3 + k
        d.cell(r, 2, f"r{k + 1}")
        d.cell(r, 3, float(10 * (k + 1)))
        d.cell(r, 4, float(k + 1))
        d.cell(r, 5, f"={unit}")
        d.cell(r, 6, float(100 + k))
    d["B8"] = "Total"
    d["C8"] = "=SUBTOTAL(109,Sales[Amount])"
    d["D8"] = "=SUBTOTAL(101,Sales[Qty])"
    d["F8"] = "=SUBTOTAL(109,Sales[Odd'''['#']])"
    sales = Table(displayName="Sales", name="Sales", ref="B2:F8", totalsRowCount=1)
    sales.tableColumns = [
        TableColumn(id=1, name="Region", totalsRowLabel="Total"),
        TableColumn(id=2, name="Amount", totalsRowFunction="sum"),
        TableColumn(id=3, name="Qty", totalsRowFunction="average"),
        TableColumn(id=4, name="Unit Price"),
        TableColumn(id=5, name="Odd'[#]", totalsRowFunction="sum"),
    ]
    sales.tableColumns[3].calculatedColumnFormula = TableFormula(attr_text=unit)
    d.add_table(sales)
    for r in range(3, 7):
        d.cell(r, 8, float(r))
        d.cell(r, 9, float(r * 10))
    nohead = Table(displayName="NoHead", name="NoHead", ref="H3:I6", headerRowCount=0)
    nohead.tableColumns = [TableColumn(id=1, name="Column1"), TableColumn(id=2, name="Column2")]
    d.add_table(nohead)
    d["K2"], d["K3"] = "Only", 7.0
    d.add_table(Table(displayName="One", name="One", ref="K2:K3"))
    for r in range(2, 11):
        for column, text in THIS_ROW:
            d[f"{column}{r}"] = f"={text}"
        c[f"D{r}"] = f"={CALC_THIS_ROW}"
    for k, (label, text) in enumerate(FORMULAS):
        c.cell(2 + k, 1, label)
        c.cell(2 + k, 2, f"={text}")
    wb.defined_names["TotalAmt"] = DefinedName("TotalAmt", attr_text="Sales[Amount]")
    wb.save(path)


_CELL = re.compile(r'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)


def items(path: Path) -> list[tuple[str, str, str, str]]:
    """Every formula cell and table of a saved copy: (kind, sheet, key, value)."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    book = parts["xl/workbook.xml"].decode()
    rels = _rels(parts, "xl/workbook.xml")
    strings: list[str] = []
    if "xl/sharedStrings.xml" in parts:
        for si in re.findall(r"<si>(.*?)</si>", parts["xl/sharedStrings.xml"].decode(), re.S):
            strings.append(_unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S))))
    out: list[tuple[str, str, str, str]] = []
    for m in re.finditer(r"<definedName\b([^>]*)>(.*?)</definedName>", book, re.S):
        out.append(("name", "-", _attrs(m.group(1)).get("name", ""), _unescape(m.group(2))))
    for a in [_attrs(m.group(1)) for m in re.finditer(r"<sheet\b([^>]*)/>", book)]:
        name, part = a["name"], rels[a["id"]]
        xml = parts[part].decode()
        for cell in _CELL.finditer(xml):
            body = cell.group(3) or ""
            f = re.search(r"<f\b([^>]*?)(?:/>|>(.*?)</f>)", body, re.S)
            if f is None:
                continue
            ca, fa = _attrs(cell.group(2)), _attrs(f.group(1))
            v = re.search(r"<v>(.*?)</v>", body, re.S)
            value = _unescape(v.group(1)) if v else ""
            if ca.get("t") == "s" and value:
                value = strings[int(value)]
            key = ",".join(f"{k}={fa[k]}" for k in ("t", "ref", "si", "aca") if k in fa)
            extra = ",".join(f"{k}={ca[k]}" for k in ("cm", "vm") if k in ca)
            text = _unescape(f.group(2) or "")
            out.append(
                (
                    "formula",
                    name,
                    cell.group(1),
                    f"{key}|{text}|t={ca.get('t', 'n')}|{value}|{extra}",
                )
            )
        for t in re.findall(r'<tablePart\b[^>]*\br:id="([^"]*)"', xml):
            table = parts[_rels(parts, part)[t]].decode()
            ta = _attrs(re.search(r"<table\b([^>]*)>", table).group(1))  # type: ignore[union-attr]
            columns = []
            for col in re.finditer(
                r"<tableColumn\b([^>]*?)(?:/>|>(.*?)</tableColumn>)", table, re.S
            ):
                cola = _attrs(col.group(1))
                calc = re.search(r"<calculatedColumnFormula>(.*?)</", col.group(2) or "", re.S)
                total = re.search(r"<totalsRowFormula>(.*?)</", col.group(2) or "", re.S)
                calc_text = _unescape(calc.group(1)) if calc else ""
                total_text = _unescape(total.group(1)) if total else ""
                columns.append(
                    f"{cola.get('name', '')}~{cola.get('totalsRowFunction', '')}"
                    f"~{calc_text}~{total_text}"
                )
            head = (
                f"ref={ta.get('ref', '')};header={ta.get('headerRowCount', '1')}"
                f";totals={ta.get('totalsRowCount', '0')}"
            )
            out.append(("table", name, ta.get("displayName", ""), head + ";" + "|".join(columns)))
    return out


_COLUMNS = [
    "# columns: copy, kind, sheet, key, value; kind result: saved, or the step's outcome; name",
    "#   (a defined name and its text); formula (cell; t,ref,si,aca|stored text|t=type|cached",
    "#   value|cm,vm); table (display name; ref, header and totals counts; each column name~totals",
    "#   function~calculated column formula~totals formula); formula2 (Windows, set_text: the",
    "#   cell's Range.Formula2 after the assignment, as the formula bar shows it)",
]


def _run() -> None:
    from capture.edition import edition_line
    from capture.excel_watch import preflight
    from capture.pipeline import CAPTURES, CONTAINER, excel_version
    from capture.writeback_probe import osascript

    preflight()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    base = CONTAINER / f"xlrecalc_{NAME}_base.xlsx"
    copy = CONTAINER / f"xlrecalc_{NAME}_values.xlsx"
    base.unlink(missing_ok=True)
    copy.unlink(missing_ok=True)
    build(base)
    version = excel_version()
    body: list[str] = []
    try:
        out = osascript("structure_edit.applescript", str(base), str(copy), "none", "Data", "-")
        fields = out.split(chr(31))
        body.append("\t".join(["values", "result", "-", "-", " ".join(fields)]))
        if fields[0] == "saved":
            body += ["\t".join(["values", *map(_cell_text, r)]) for r in items(copy)]
    finally:
        base.unlink(missing_ok=True)
        copy.unlink(missing_ok=True)
    header = [
        f"# suite: {NAME}",
        f"# excel: {version} for Mac, locale en_US",
        edition_line(),
        f"# captured: {dt.date.today().isoformat()}",
        "# generator: capture/structured_refs_probe.py (base: build; Excel opens it and saves a",
        "#   copy: capture/structure_edit.applescript, edit none)",
        *_COLUMNS,
    ]
    path = CAPTURES / f"{NAME}.tsv"
    path.write_text("\n".join([*header, *body]) + "\n", encoding="utf-8")
    print(f"{len(body)} rows -> {path}")


def _entered(how: str) -> list[dict[str, object]]:
    steps: list[dict[str, object]] = []
    for k, (cell, text) in enumerate(TYPED):
        if how == "typed":
            items_: list[object] = ["=", {"paste": text}, {"key": "enter"}]
            steps.append({"op": "type_keys", "id": f"t{k}", "range": cell, "text": items_})
        else:
            steps.append({"op": "set_text", "id": f"s{k}", "range": cell, "text": [[f"={text}"]]})
    return steps


COPIES = ("values", "typed", "set_text")


def job(job_id: str, out: Path) -> Path:
    """Windows: the base saved, and the typed and assigned copies."""
    from capture.job import REQUIRES

    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    books = []
    with tempfile.TemporaryDirectory() as tmp:
        base = Path(tmp) / "base.xlsx"
        build(base)
        for copy in COPIES:
            file = f"{NAME}_{copy}.xlsx"
            shutil.copyfile(base, folder / "files" / file)
            steps: list[dict[str, object]] = [{"op": "open"}]
            if copy != "values":
                steps += _entered(copy)
            steps += [
                {"op": "save_as", "name": f"{copy}.saved.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ]
            books.append({"file": file, "steps": steps})
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlrecalc",
        "purpose": f"probe {NAME}: tables read by formulas, saved; formulas typed and assigned",
        "requires": REQUIRES,
        "limits": {"job_seconds": 1800, "step_seconds": 300},
        "audit": False,
        "workbooks": books,
    }
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def read(job_dir: Path, result: Path) -> Path:
    """Windows: ``tests/captures/windows/structured_refs.tsv`` and the job beside it."""
    import hashlib

    from capture.pipeline import CAPTURES

    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    digest = hashlib.sha256((job_dir / "job.json").read_bytes()).hexdigest()
    if header["manifest_sha256"] != digest:
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    body: list[str] = []
    for copy, wb in zip(COPIES, outcome["workbooks"], strict=True):
        steps = wb["steps"]
        statuses = " ".join(f"{s.get('id', s['op'])}={s['status']}" for s in steps)
        body.append("\t".join([copy, "result", "-", "-", statuses]))
        for step in steps:  # the formula bar's text of each formula assigned (Range.Formula2)
            sid = str(step.get("id", ""))
            if copy == "set_text" and sid.startswith("s") and step["status"] == "ok":
                sheet, _, ref = TYPED[int(sid[1:])][0].partition("!")
                shown = step["result"]["cells"][0][0]["formula2"]
                body.append("\t".join([copy, "formula2", sheet, ref, _cell_text(shown)]))
        saved = result / "artifacts" / f"{copy}.saved.xlsx"
        if saved.exists():
            body += ["\t".join([copy, *map(_cell_text, r)]) for r in items(saved)]
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {NAME}",
        "# generator: capture/structured_refs_probe.py (job: the base saved; TYPED typed and",
        "#   assigned in two more copies)",
        f"# method: the job beside this file ({NAME}.job.json)",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        *_COLUMNS,
    ]
    path = CAPTURES / "windows" / f"{NAME}.tsv"
    path.write_text("\n".join([*lines, *body]) + "\n", encoding="utf-8")
    shutil.copyfile(job_dir / "job.json", CAPTURES / "windows" / f"{NAME}.job.json")
    return path


def main(argv: list[str] | None = None) -> None:
    """Parse the command line, then run the action named."""
    parser, actions = _cli.command("capture.structured_refs_probe", __doc__)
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
        _run()
    elif args.action == "job":
        print(job(args.job_id, args.out))
    elif args.action == "read":
        print(read(args.job_dir, args.result))
    else:
        build(args.out)


if __name__ == "__main__":
    main()
